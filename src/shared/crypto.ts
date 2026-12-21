import { createCipheriv, createDecipheriv, randomBytes, scryptSync, timingSafeEqual } from 'node:crypto'

const KEY_LEN = 32
const IV_LEN = 12
const SCRYPT_N = 16384
const SCRYPT_R = 8
const SCRYPT_P = 1

export interface EncryptedPayload {
  v: 1
  alg: 'aes-256-gcm'
  iv: string
  tag: string
  data: string
}

export function deriveRoomKey(passphrase: string, roomId: string): Buffer {
  if (!passphrase) {
    throw new Error('Пароль комнаты не задан')
  }
  const salt = Buffer.from(`excelsync-pro:${roomId}`, 'utf8')
  return scryptSync(passphrase, salt, KEY_LEN, { N: SCRYPT_N, r: SCRYPT_R, p: SCRYPT_P })
}

export function deriveRoomAuth(passphrase: string, roomId: string): string {
  const key = deriveRoomKey(passphrase, roomId)
  return key.subarray(0, 16).toString('hex')
}

export function encryptJson(payload: unknown, key: Buffer): EncryptedPayload {
  const iv = randomBytes(IV_LEN)
  const cipher = createCipheriv('aes-256-gcm', key, iv)
  const plaintext = Buffer.from(JSON.stringify(payload), 'utf8')
  const encrypted = Buffer.concat([cipher.update(plaintext), cipher.final()])
  const tag = cipher.getAuthTag()
  return {
    v: 1,
    alg: 'aes-256-gcm',
    iv: iv.toString('base64'),
    tag: tag.toString('base64'),
    data: encrypted.toString('base64')
  }
}

export function decryptJson<T>(payload: EncryptedPayload, key: Buffer): T {
  if (!payload || payload.alg !== 'aes-256-gcm' || payload.v !== 1) {
    throw new Error('Некорректный зашифрованный пакет')
  }
  const iv = Buffer.from(payload.iv, 'base64')
  const tag = Buffer.from(payload.tag, 'base64')
  const data = Buffer.from(payload.data, 'base64')
  const decipher = createDecipheriv('aes-256-gcm', key, iv)
  decipher.setAuthTag(tag)
  const decrypted = Buffer.concat([decipher.update(data), decipher.final()])
  return JSON.parse(decrypted.toString('utf8')) as T
}

export function safeEqualHex(a: string, b: string): boolean {
  const ba = Buffer.from(a, 'utf8')
  const bb = Buffer.from(b, 'utf8')
  if (ba.length !== bb.length) return false
  return timingSafeEqual(ba, bb)
}

export function randomRoomId(): string {
  return randomBytes(5).toString('hex').toUpperCase()
}

export function randomPassphrase(): string {
  return randomBytes(9).toString('base64url')
}
