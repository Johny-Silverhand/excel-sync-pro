import { describe, expect, it } from 'vitest'
import { decryptJson, deriveRoomKey, encryptJson } from '../src/shared/crypto'

describe('AES-256-GCM room encryption', () => {
  it('roundtrips payloads and rejects a wrong passphrase', () => {
    const key = deriveRoomKey('secret', 'ROOM1')
    const packed = encryptJson({ cells: [{ address: 'A1', value: 10 }] }, key)
    expect(packed.alg).toBe('aes-256-gcm')
    expect(decryptJson(packed, key)).toEqual({ cells: [{ address: 'A1', value: 10 }] })
    const other = deriveRoomKey('other', 'ROOM1')
    expect(() => decryptJson(packed, other)).toThrow()
  })
})
