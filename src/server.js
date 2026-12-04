import crypto from 'node:crypto'
import fs from 'node:fs/promises'
import path from 'node:path'
import { ZipArchive } from 'archiver'
import cors from 'cors'
import express from 'express'
import mongoose from 'mongoose'
import multer from 'multer'
import { auth, HttpError, requireUser } from './auth.js'
import { config } from './config.js'
import connectDB from './config/db.js'
import { parseWorkbook, buildInputsXlsx } from './excel.js'
import { checkEngine, createJob, failStale, listFiles, RUN_ID_RE, submit } from './jobs.js'
import { Job, ProjectInput, Upload, User } from './models.js'
import { spileLogin, testToken } from './spile.js'

const app = express()
// '*' (the default) allows any origin; otherwise CORS_ORIGINS is a comma-separated allow-list.
app.use(cors({ origin: config.corsOrigins.includes('*') ? true : config.corsOrigins }))
app.use(express.json({ limit: '2mb' }))

const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: config.maxUploadMb * 1024 * 1024, files: 5 } })

const YN = ['Yes', 'No']
const pick = (v, allowed, d) => (v === undefined ? d : allowed.includes(v) ? v : (() => { throw new HttpError(400, `Bad option: ${v}`) })())
function options(o = {}) {
  return {
    image_save: pick(o.image_save, YN, 'Yes'), table_config: pick(o.table_config, ['Max', 'All'], 'Max'),
    disp_table: pick(o.disp_table, ['Frame', 'All'], 'Frame'), print_full: pick(o.print_full, YN, 'Yes'),
    trace_save: pick(o.trace_save, YN, 'No'), trace_scope: pick(o.trace_scope, ['Governing', 'Full'], 'Governing'),
    risa_export: pick(o.risa_export, YN, 'No'),
  }
}

// Serverless: connect lazily per request (connectDB caches the connection across warm invocations).
if (process.env.VERCEL) {
  app.use(async (_req, _res, next) => {
    try { await connectDB(); next() } catch (e) { console.error('MongoDB:', e.message); next(new HttpError(503, 'Database unavailable.')) }
  })
}

app.get('/api/health',(_req, res) => res.json({ ok: true, db: mongoose.connection.readyState === 1 }))
app.use('/api/auth', auth)
app.use('/api', requireUser) // everything below needs a signed-in user

app.get('/api/engine', async (_req, res) => res.json(await checkEngine()))

// ------------------------------------------------------------ workbook
async function excelFile(id, user) {
  if (id === 'default') {
    try { await fs.access(config.defaultExcel) } catch { throw new HttpError(404, `Default workbook not found: ${config.defaultExcel}`) }
    return { file: config.defaultExcel, name: path.basename(config.defaultExcel) }
  }
  if (!/^[0-9a-f]{32}$/.test(id)) throw new HttpError(400, 'Bad workbook id.')
  const up = await Upload.findOne({ _id: id, owner: user })
  if (!up) throw new HttpError(404, 'Workbook not found. Upload it again.')
  return { file: up.path, name: up.filename }
}
async function parsed(id, user) {
  const { file, name } = await excelFile(id, user)
  try { return { excel_id: id, ...(await parseWorkbook(file, name)) } }
  catch (e) { throw new HttpError(422, `Could not read the workbook: ${e.message}`) }
}

// Export the key values shown in the UI (with the user's edits) as a NEW one-sheet workbook. Nothing is stored or modified.
app.post('/api/excel/:id/export', async (req, res) => {
  const edits = req.body?.edits ?? []
  if (!Array.isArray(edits) || edits.length > 5000) throw new HttpError(400, 'Bad edits.')
  for (const e of edits) {
    if (!Number.isInteger(e?.r) || !Number.isInteger(e?.c) || !(e.value === null || ['string', 'number'].includes(typeof e.value)))
      throw new HttpError(400, 'Bad edit.')
  }
  const data = await parsed(req.params.id, req.user)
  const buf = await buildInputsXlsx(data, edits)
  const base = path.basename(data.file, path.extname(data.file))
  res.attachment(`${base}_inputs.xlsx`).type('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet').send(buf)
})
app.get('/api/excel/default', async (req, res) => res.json(await parsed('default', req.user)))
app.get('/api/excel/:id', async (req, res) => res.json(await parsed(req.params.id, req.user)))

app.post('/api/excel/upload', upload.single('file'), async (req, res) => {
  const f = req.file
  if (!f || !f.originalname.toLowerCase().endsWith('.xlsx')) throw new HttpError(400, 'Upload an .xlsx workbook.')
  if (f.buffer.subarray(0, 2).toString() !== 'PK') throw new HttpError(400, 'That is not a valid .xlsx file.')
  const id = crypto.randomBytes(16).toString('hex')
  const file = path.join(config.workspace, 'uploads', `${id}.xlsx`)
  await fs.writeFile(file, f.buffer)
  try {
    const data = await parseWorkbook(file, f.originalname)
    await Upload.create({ _id: id, owner: req.user, filename: f.originalname, path: file })
    res.json({ excel_id: id, ...data })
  } catch (e) {
    await fs.rm(file, { force: true })
    throw new HttpError(422, `Could not read the workbook: ${e.message}`)
  }
})

// ------------------------------------------------------------ project inputs (saved to MongoDB)
function projectBody(b) {
  const data = b?.data
  if (!data || typeof data !== 'object' || Array.isArray(data)) throw new HttpError(400, 'data must be an object.')
  const name = String(b.name ?? data.report?.projectName ?? '').trim().slice(0, 200)
  return { name, data }
}
const projectId = (id) => { if (!mongoose.isValidObjectId(id)) throw new HttpError(400, 'Bad id.'); return id }
const projectOut = (p) => ({ id: p._id, name: p.name, owner: p.owner, data: p.data, created: p.createdAt, updated: p.updatedAt })

// Projects are personal: a user only sees their own. manager / admin / owner (or ADMIN_EMAILS) see all.
const SEE_ALL = ['manager', 'admin', 'owner']
async function seesAll(email) {
  if (config.adminEmails.includes(email)) return true
  const u = await User.findOne({ email }, 'role').lean()
  return SEE_ALL.includes(u?.role)
}
// Mongo filter limiting a query to what this user may access.
const scope = async (req, extra = {}) => ((await seesAll(req.user)) ? extra : { ...extra, owner: req.user })

app.get('/api/project-inputs', async (req, res) => {
  const rows = await ProjectInput.find(await scope(req), 'name owner updatedAt').sort({ updatedAt: -1 }).limit(500).lean()
  res.json(rows.map((p) => ({ id: p._id, name: p.name, owner: p.owner, mine: p.owner === req.user, updated: p.updatedAt })))
})
app.post('/api/project-inputs', async (req, res) => {
  const p = await ProjectInput.create({ owner: req.user, ...projectBody(req.body) })
  res.status(201).json(projectOut(p))
})
app.get('/api/project-inputs/:id', async (req, res) => {
  const p = await ProjectInput.findOne(await scope(req, { _id: projectId(req.params.id) })).lean()
  if (!p) throw new HttpError(404, 'Not found.')
  res.json(projectOut(p))
})
app.put('/api/project-inputs/:id', async (req, res) => {
  const p = await ProjectInput.findOneAndUpdate(await scope(req, { _id: projectId(req.params.id) }), projectBody(req.body), { new: true }).lean()
  if (!p) throw new HttpError(404, 'Not found.')
  res.json(projectOut(p))
})
app.delete('/api/project-inputs/:id', async (req, res) => {
  const r = await ProjectInput.deleteOne(await scope(req, { _id: projectId(req.params.id) }))
  if (!r.deletedCount) throw new HttpError(404, 'Not found.')
  res.json({ ok: true })
})

// ------------------------------------------------------------ spile+ token
// Dev only: a placeholder so the Run form can be exercised. Spile+ itself will reject it.
app.get('/api/spile-token/test', (_req, res) => {
  if (!config.devTestToken) throw new HttpError(404, 'Test token is disabled.')
  res.json({ token: testToken(), test: true })
})
app.post('/api/spile-token', async (req, res) => {
  const { email, password } = req.body ?? {}
  if (!email || !password) throw new HttpError(400, 'Email and password are required.')
  res.json({ token: await spileLogin(email, password) })
})

// ------------------------------------------------------------ jobs
app.post('/api/jobs/analysis', async (req, res) => {
  const { excel_id = 'default', authorization } = req.body ?? {}
  if (!String(authorization ?? '').trim()) throw new HttpError(400, 'Authorization token is required.')
  const opts = options(req.body.options)
  const { file } = await excelFile(excel_id, req.user)
  const { id, folder } = await createJob('analysis', req.user)
  await fs.copyFile(file, path.join(folder, 'input.xlsx'))
  submit(id, folder, 'analysis', { options: opts }, { SPILE_AUTH: String(authorization).trim() })
  res.json({ id })
})

app.post('/api/jobs/fetch', async (req, res) => {
  const runId = String(req.body?.run_id ?? '').trim()
  if (!RUN_ID_RE.test(runId) || runId.split('_').length !== 4)
    throw new HttpError(400, 'Run ID must look like a_b_c_xxxxxxxx (3 underscores, last part 8 characters).')
  const opts = options(req.body.options)
  const { id, folder } = await createJob('fetch', req.user)
  submit(id, folder, 'fetch', { run_id: runId, options: opts })
  res.json({ id })
})

app.post('/api/jobs/report', upload.array('files', 5), async (req, res) => {
  let opts
  try { opts = options(JSON.parse(req.body?.options || '{}')) } catch { throw new HttpError(400, 'Bad options.') }
  if (!req.files?.length) throw new HttpError(400, 'Choose an output .json file.')
  const { id, folder } = await createJob('report', req.user)
  for (const f of req.files) {
    const name = path.basename(f.originalname).replace(/[^A-Za-z0-9._ -]/g, '_')
    if (!name.toLowerCase().endsWith('.json')) throw new HttpError(400, 'Only .json output files are accepted.')
    await fs.writeFile(path.join(folder, name), f.buffer)
  }
  submit(id, folder, 'report', { options: opts })
  res.json({ id })
})

app.get('/api/jobs', async (req, res) => {
  const jobs = await Job.find({ owner: req.user }, 'kind status createdAt finished').sort({ createdAt: -1 }).limit(30).lean()
  res.json(jobs.map((j) => ({ id: j._id, kind: j.kind, status: j.status, created: j.createdAt, finished: j.finished })))
})

async function ownJob(req) {
  const j = await Job.findOne({ _id: req.params.id, owner: req.user }).lean()
  if (!j) throw new HttpError(404, 'Job not found.')
  return j
}

app.get('/api/jobs/:id', async (req, res) => {
  const j = await ownJob(req)
  const since = Math.max(parseInt(req.query.since) || 0, 0)
  const finished = j.status === 'done' || j.status === 'failed'
  res.json({
    id: j._id, kind: j.kind, status: j.status, error: j.error ?? null,
    created: j.createdAt, finished: j.finished ?? null,
    log_offset: since, logs: j.logs.slice(since), log_total: j.logs.length,
    files: finished ? await listFiles(j.folder) : [],
  })
})

app.get('/api/jobs/:id/zip', async (req, res) => {
  const j = await ownJob(req)
  res.attachment(`aframe_${j.kind}_${j._id}.zip`)
  const zip = new ZipArchive({ zlib: { level: 6 } })
  zip.on('error', (e) => res.destroy(e))
  zip.pipe(res)
  zip.directory(j.folder, false)
  await zip.finalize()
})

app.get('/api/jobs/:id/file', async (req, res) => {
  const j = await ownJob(req)
  const target = path.resolve(j.folder, String(req.query.path ?? ''))
  if (!target.startsWith(path.resolve(j.folder) + path.sep)) throw new HttpError(404, 'File not found.')
  res.download(target, path.basename(target), (err) => { if (err && !res.headersSent) res.status(404).json({ detail: 'File not found.' }) })
})

// ------------------------------------------------------------ errors
app.use('/api', (_req, _res, next) => next(new HttpError(404, 'Not found.')))
app.use((err, _req, res, _next) => {
  if (err instanceof multer.MulterError) return res.status(err.code === 'LIMIT_FILE_SIZE' ? 413 : 400).json({ detail: err.code === 'LIMIT_FILE_SIZE' ? `File is larger than ${config.maxUploadMb} MB.` : err.message })
  const status = err.status ?? 500
  if (status === 500) console.error(err)
  res.status(status).json({ detail: status === 500 ? 'Server error.' : err.message }) // same {detail} shape the frontend reads
})

export default app

if (!process.env.VERCEL) {
  await connectDB().catch((e) => {
    console.error(`\nCould not connect to MongoDB\n${e.message}\nStart MongoDB or fix MONGO_URI in backend/.env\n`)
    process.exit(1)
  })
  await failStale()
  app.listen(config.port, () => console.log(`API on http://127.0.0.1:${config.port}  (MongoDB: ${mongoose.connection.name})`))
}
