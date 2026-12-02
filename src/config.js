import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
// Connection settings (port, Mongo, JWT, Microsoft Graph mail) live in ./config/env.js;
// this file holds only app-level settings and re-exports them under one `config` object.
import * as appEnv from './config/env.js'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..') // backend/
const env = (k, d = '') => (process.env[k] ?? d)
const list = (k) => env(k).split(',').map((s) => s.trim().toLowerCase()).filter(Boolean)
const mailConfigured = Boolean(appEnv.msGraph.tenantId && appEnv.msGraph.clientId && appEnv.msGraph.clientSecret && appEnv.msGraph.mailUser)

export const config = {
  root,
  port: appEnv.port, 
  mongoUri: appEnv.mongoUri,
  jwtSecret: appEnv.jwt.accessSecret,
  mailConfigured,
  jwtTtlHours: Number(env('JWT_TTL_HOURS', '12')),
  otpTtlSec: Number(env('OTP_TTL_SECONDS', '300')),
  otpResendSec: Number(env('OTP_RESEND_SECONDS', '30')),
  otpMaxAttempts: Number(env('OTP_MAX_ATTEMPTS', '5')),
  otpMaxPerHour: Number(env('OTP_MAX_PER_HOUR', '6')),
  allowedEmails: list('ALLOWED_EMAILS'),
  allowedDomains: list('ALLOWED_DOMAINS'),
  devShowOtp: env('DEV_SHOW_OTP', mailConfigured ? 'false' : 'true').toLowerCase() === 'true' && !mailConfigured,
  spile: { email: env('SPILE_EMAIL'), password: env('SPILE_PASSWORD') },
  devTestToken: env('DEV_TEST_TOKEN', 'true').toLowerCase() === 'true',
  // The production frontend and local Vite dev server are always allowed; CORS_ORIGINS adds more ('*' = any).
  corsOrigins: [...new Set(['https://spileplus-frame.vercel.app', 'http://localhost:5173', 'http://127.0.0.1:5173', ...env('CORS_ORIGINS').split(',').map((s) => s.trim().replace(/\/$/, '')).filter(Boolean)])],
  pythonBin: env('PYTHON_BIN', 'python'),
  enginePath: path.resolve(env('ENGINE_PATH', path.join(root, '..', 'AframePrePostEngine 7.py'))),
  defaultExcel: path.resolve(env('DEFAULT_EXCEL', path.join(root, '..', 'HAP_1.3.5_US&CANADA 1.xlsx'))),
  // Vercel's filesystem is read-only except /tmp (which is ephemeral).
  workspace: path.resolve(env('WORKSPACE', process.env.VERCEL ? path.join(os.tmpdir(), 'aframe-workspace') : path.join(root, 'workspace'))),
  maxUploadMb: Number(env('MAX_UPLOAD_MB', '25')),
}

try { fs.mkdirSync(path.join(config.workspace, 'uploads'), { recursive: true }) } catch (e) { console.error('Could not create workspace:', e.message) }
