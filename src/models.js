import mongoose from 'mongoose'
const { Schema, model } = mongoose

// One doc per email: the live code plus the request history used for rate limiting.
// Mongo deletes it automatically when expiresAt passes.
const otp = new Schema({
  email: { type: String, unique: true, required: true },
  hash: String,
  salt: String,
  codeExpires: Number,
  attempts: { type: Number, default: 0 },
  requests: [Number],
  expiresAt: { type: Date, index: { expires: 0 } },
})

// role: 'user' sees only their own projects; 'manager', 'admin' and 'owner' see every project.
// Set it in MongoDB (users collection) or bootstrap with ADMIN_EMAILS in .env.
export const ROLES = ['user', 'manager', 'admin', 'owner']
const user = new Schema({
  email: { type: String, unique: true, required: true }, lastLoginAt: Date,
  role: { type: String, enum: ROLES, default: 'user' },
}, { timestamps: true })

const upload = new Schema({ _id: String, owner: String, filename: String, path: String }, { timestamps: true })

const job = new Schema({
  _id: String,
  kind: { type: String, enum: ['analysis', 'fetch', 'report'] },
  owner: { type: String, index: true },
  folder: String,
  status: { type: String, enum: ['queued', 'running', 'done', 'failed'], default: 'queued' },
  error: String,
  logs: [String],
  finished: Date,
}, { timestamps: true })

// Project input sheet (soil profile, frame, pile, settings...). `data` holds the key/value sections and tables from the UI.
const projectInput = new Schema({
  owner: { type: String, index: true, required: true },
  name: { type: String, default: '' },
  data: { type: Schema.Types.Mixed, default: {} },
}, { timestamps: true, minimize: false })

export const ProjectInput = model('ProjectInput', projectInput)
export const Otp = model('Otp', otp)
export const User = model('User', user)
export const Upload = model('Upload', upload)
export const Job = model('Job', job)
