import { spawn } from 'node:child_process'
import crypto from 'node:crypto'
import fs from 'node:fs/promises'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import readline from 'node:readline'
import { config } from './config.js'
import { Job } from './models.js'

const BRIDGE = path.join(path.dirname(fileURLToPath(import.meta.url)), '..', 'python', 'engine_bridge.py')

// The engine keeps module-level state, so jobs run one at a time.
const queue = []
let running = false
async function pump() {
  if (running) return
  running = true
  while (queue.length) await queue.shift()().catch((e) => console.error('[jobs]', e))
  running = false
}

export const RUN_ID_RE = /^[A-Za-z0-9-]+_[A-Za-z0-9-]+_[A-Za-z0-9-]+_[A-Za-z0-9]{8}$/

export async function createJob(kind, owner) {
  const _id = crypto.randomBytes(6).toString('hex')
  const folder = path.join(config.workspace, _id)
  await fs.mkdir(folder, { recursive: true })
  await Job.create({ _id, kind, owner, folder })
  return { id: _id, folder }
}

/** Queue a bridge run for a job; streams the engine's output into the job's log. */
export function submit(jobId, folder, mode, args, env = {}) {
  queue.push(async () => {
    const started = Date.now()
    await Job.updateOne({ _id: jobId }, { status: 'running' })

    let buffer = []
    let lastError = ''
    const flush = async () => {
      if (!buffer.length) return
      const lines = buffer; buffer = []
      await Job.updateOne({ _id: jobId }, { $push: { logs: { $each: lines } } })
    }
    const timer = setInterval(flush, 400)

    const argsFile = path.join(folder, '.job.json')
    await fs.writeFile(argsFile, JSON.stringify({ folder, ...args }))

    const code = await new Promise((resolve) => {
      const child = spawn(config.pythonBin, [BRIDGE, mode, argsFile], {
        env: { ...process.env, ...env, ENGINE_PATH: config.enginePath, PYTHONUNBUFFERED: '1', PYTHONIOENCODING: 'utf-8' },
        cwd: path.dirname(config.enginePath),
      })
      readline.createInterface({ input: child.stdout }).on('line', (l) => l.trim() && buffer.push(l))
      readline.createInterface({ input: child.stderr }).on('line', (l) => {
        if (!l.trim()) return
        if (l.startsWith('ERROR: ')) lastError = l.slice(7)
        else buffer.push(l)
      })
      child.on('error', (e) => { lastError = `Could not start Python (${config.pythonBin}): ${e.message}`; resolve(-1) })
      child.on('close', resolve)
    })

    clearInterval(timer)
    await fs.rm(argsFile, { force: true })
    const ok = code === 0
    if (!ok && !lastError) lastError = `Engine exited with code ${code}`
    buffer.push(ok ? `Process completed in ${Math.round((Date.now() - started) / 1000)} seconds` : `Failed: ${lastError}`)
    await flush()
    await Job.updateOne({ _id: jobId }, { status: ok ? 'done' : 'failed', error: ok ? undefined : lastError, finished: new Date() })
  })
  pump()
}

const EXCEL_TO_JSON = path.join(path.dirname(BRIDGE), 'excel_to_json.py')

/** Excel -> API input JSON (generateJSON only: no GUI, no API call). Returns { name, json }. */
export async function excelToJson(xlsx) {
  const folder = await fs.mkdtemp(path.join(config.workspace, 'json-'))
  try {
    const { err, code } = await new Promise((resolve) => {
      let err = ''
      const child = spawn(config.pythonBin, [EXCEL_TO_JSON, xlsx, folder], { env: { ...process.env, PYTHONIOENCODING: 'utf-8' } })
      child.stderr.on('data', (d) => (err += d))
      child.on('error', (e) => resolve({ err: `Could not start Python (${config.pythonBin}): ${e.message}`, code: -1 }))
      child.on('close', (code) => resolve({ err, code }))
    })
    if (code !== 0) throw new Error(err.trim().split(/\r?\n/).pop() || `exit code ${code}`)
    const name = (await fs.readdir(folder)).find((f) => f.startsWith('sfatInput_dummy_'))
    if (!name) throw new Error('No JSON was produced.')
    return { name, json: await fs.readFile(path.join(folder, name), 'utf-8') }
  } finally {
    await fs.rm(folder, { recursive: true, force: true })
  }
}

export async function checkEngine() {
  const folder = await fs.mkdtemp(path.join(config.workspace, 'check-'))
  const argsFile = path.join(folder, 'a.json')
  await fs.writeFile(argsFile, '{}')
  return new Promise((resolve) => {
    let out = '', err = ''
    const child = spawn(config.pythonBin, [BRIDGE, 'check', argsFile], { env: { ...process.env, ENGINE_PATH: config.enginePath, PYTHONIOENCODING: 'utf-8' } })
    child.stdout.on('data', (d) => (out += d))
    child.stderr.on('data', (d) => (err += d))
    child.on('error', (e) => resolve({ available: false, detail: `Could not start Python (${config.pythonBin}): ${e.message}` }))
    child.on('close', async (code) => {
      await fs.rm(folder, { recursive: true, force: true })
      resolve(code === 0 ? { available: true, detail: out.trim() } : { available: false, detail: err.replace(/^ERROR: /, '').trim() })
    })
  })
}

export async function listFiles(folder) {
  const out = []
  async function walk(dir) {
    for (const e of await fs.readdir(dir, { withFileTypes: true })) {
      const p = path.join(dir, e.name)
      if (e.isDirectory()) await walk(p)
      else if (!e.name.startsWith('.')) out.push({ path: path.relative(folder, p).split(path.sep).join('/'), size: (await fs.stat(p)).size })
    }
  }
  await walk(folder).catch(() => {})
  return out.sort((a, b) => a.path.localeCompare(b.path))
}

/** Jobs that were mid-flight when the server stopped can never finish. */
export const failStale = () =>
  Job.updateMany({ status: { $in: ['queued', 'running'] } }, { status: 'failed', error: 'Server restarted', finished: new Date() })
