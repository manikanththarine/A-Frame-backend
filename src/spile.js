import crypto from 'node:crypto'
import { config } from './config.js'

const fail = (status, message) => Object.assign(new Error(message), { status })

/** Same call as the desktop app's AuthToken tab. Credentials are never logged. */
export async function spileLogin(email, password) {
  let r
  try {
    r = await fetch('https://saanviapi.spileplus.com/api/auth/login', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ email, password }), signal: AbortSignal.timeout(30_000),
    })
  } catch (e) { throw fail(502, `Could not reach the Spile+ server: ${e.message}`) }
  if (!r.ok) throw fail(502, `Spile+ login failed (HTTP ${r.status}).`)
  const d = await r.json()
  if (!d.success) throw fail(400, d.message ?? 'Login failed.')
  return d.data.token
}

export const testToken = () => `TEST-${crypto.randomBytes(24).toString('hex')}`

/**
 * Token handed to the browser at sign-in. Uses the service account from .env; if that is not
 * configured or fails, falls back to a clearly flagged test token while DEV_TEST_TOKEN=true.
 * Never throws: a Spile+ problem must not block sign-in.
 */
export async function tokenForLogin() {
  const { email, password } = config.spile
  let error = null
  if (email && password) {
    try { return { token: await spileLogin(email, password), test: false, error: null } }
    catch (e) { error = e.message; console.error('[spile] token request failed:', e.message) }
  } else error = 'SPILE_EMAIL / SPILE_PASSWORD are not set in backend/.env.'
  if (config.devTestToken) return { token: testToken(), test: true, error }
  return { token: null, test: false, error }
}
