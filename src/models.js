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

const user = new Schema({ email: { type: String, unique: true, required: true }, lastLoginAt: Date }, { timestamps: true })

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

export const Otp = model('Otp', otp)
export const User = model('User', user)
export const Upload = model('Upload', upload)
export const Job = model('Job', job)
