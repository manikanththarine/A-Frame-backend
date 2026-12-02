import crypto from 'node:crypto'
import { Router } from 'express'
import jwt from 'jsonwebtoken'
import { config } from './config.js'
import { getTransporter } from './config/mailer.js'
import { Otp, User } from './models.js'
import { tokenForLogin } from './spile.js'

export const HttpError = class extends Error {
  constructor(status, message) { super(message); this.status = status }
}

const EMAIL_RE = /^[^@\s]+@[^@\s]+\.[^@\s]+$/
const hash = (salt, code) => crypto.createHash('sha256').update(`${salt}:${code}`).digest('hex')
const same = (a, b) => a.length === b.length && crypto.timingSafeEqual(Buffer.from(a), Buffer.from(b))

function normEmail(v) {
  const e = String(v ?? '').trim().toLowerCase()
  if (!EMAIL_RE.test(e) || e.length > 254) throw new HttpError(400, 'Enter a valid email address.')
  return e
}

const allowed = (email) =>
  (!config.allowedEmails.length && !config.allowedDomains.length) ||
  config.allowedEmails.includes(email) || config.allowedDomains.includes(email.split('@')[1])

// Sent through Microsoft Graph (config/mailer.js -> config/graphAuth.js) as the MS_MAIL_USER mailbox.
async function sendMail(to, code) {
  const transporter = await getTransporter()
  await transporter.sendMail({
    to, subject: 'Your Spile+ A-Frame sign-in code',
    html: `<p>Your sign-in code is <b style="font-size:1.4em;letter-spacing:2px">${code}</b>.</p><p>It expires in ${Math.round(config.otpTtlSec / 60)} minutes. If you did not request it, ignore this email.</p>`,
  })
}

export const auth = Router()

auth.post('/request-otp', async (req, res) => {
  const email = normEmail(req.body?.email)
  const now = Date.now()
  const reply = { sent: true, expires_in: config.otpTtlSec, resend_in: config.otpResendSec }

  const doc = (await Otp.findOne({ email })) ?? new Otp({ email, requests: [] })
  const recent = doc.requests.filter((t) => now - t < 3_600_000)
  const last = recent.at(-1)
  if (last && now - last < config.otpResendSec * 1000)
    throw new HttpError(429, `Please wait ${Math.ceil(config.otpResendSec - (now - last) / 1000)}s before requesting another code.`)
  if (recent.length >= config.otpMaxPerHour) throw new HttpError(429, 'Too many codes requested. Try again later.')
  recent.push(now)
  doc.requests = recent
  doc.expiresAt = new Date(now + 3_600_000)

  if (!allowed(email)) { await doc.save(); return res.json(reply) } // same reply: do not reveal who is authorised

  const code = String(crypto.randomInt(0, 1_000_000)).padStart(6, '0')
  doc.salt = crypto.randomBytes(8).toString('hex')
  doc.hash = hash(doc.salt, code)
  doc.codeExpires = now + config.otpTtlSec * 1000
  doc.attempts = 0
  await doc.save()

  if (config.mailConfigured) {
    try { await sendMail(email, code) } catch (e) {
      console.error('[auth] email send failed:', e.message)
      throw new HttpError(502, 'Could not send the email. Try again shortly.')
    }
  } else console.log(`[auth] OTP for ${email}: ${code}   (Microsoft Graph mail not configured - dev mode)`)

  if (config.devShowOtp) reply.dev_otp = code
  res.json(reply)
})

auth.post('/verify-otp', async (req, res) => {
  const email = normEmail(req.body?.email)
  const code = String(req.body?.code ?? '').trim()
  const doc = await Otp.findOne({ email })
  if (!doc?.hash || Date.now() > doc.codeExpires) {
    if (doc) { doc.hash = undefined; await doc.save() }
    throw new HttpError(400, 'Code expired or not requested. Request a new one.')
  }
  doc.attempts += 1
  if (doc.attempts > config.otpMaxAttempts) {
    doc.hash = undefined; await doc.save()
    throw new HttpError(429, 'Too many wrong attempts. Request a new code.')
  }
  if (!same(doc.hash, hash(doc.salt, code))) {
    await doc.save()
    throw new HttpError(400, `Incorrect code. ${config.otpMaxAttempts - doc.attempts} attempt(s) left.`)
  }
  doc.hash = undefined // single use
  await doc.save()
  await User.updateOne({ email }, { $set: { lastLoginAt: new Date() } }, { upsert: true })

  const token = jwt.sign({ sub: email }, config.jwtSecret, { expiresIn: `${config.jwtTtlHours}h` })
  const spile = await tokenForLogin()
  res.json({
    token, email, expires_at: new Date(Date.now() + config.jwtTtlHours * 3_600_000).toISOString(),
    spile_token: spile.token, spile_token_test: spile.test, spile_error: spile.error,
  })
})

export function requireUser(req, _res, next) {
  const [scheme, token] = (req.headers.authorization ?? '').split(' ')
  if (scheme?.toLowerCase() !== 'bearer' || !token) throw new HttpError(401, 'Not signed in.')
  try { req.user = jwt.verify(token, config.jwtSecret).sub } catch { throw new HttpError(401, 'Session expired. Sign in again.') }
  next()
}

auth.get('/me', requireUser, (req, res) => res.json({ email: req.user }))
