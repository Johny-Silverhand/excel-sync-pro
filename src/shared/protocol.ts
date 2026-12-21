import type { DeviceRole, PlannedWrite } from './types'
import type { EncryptedPayload } from './crypto'

export interface JoinMessage {
  type: 'join'
  roomId: string
  roomAuth: string
  role: DeviceRole
  deviceName: string
}

export interface RelayMessage {
  type: 'relay'
  payload: EncryptedPayload
}

export interface PingMessage {
  type: 'ping'
}

export type ClientMessage = JoinMessage | RelayMessage | PingMessage

export interface JoinedEvent {
  type: 'joined'
  roomId: string
  peers: number
  role: DeviceRole
}

export interface PresenceEvent {
  type: 'presence'
  peers: number
  devices: Array<{ deviceName: string; role: DeviceRole }>
}

export interface RelayedEvent {
  type: 'relay'
  from: string
  payload: EncryptedPayload
}

export interface ErrorEvent {
  type: 'error'
  message: string
}

export interface PongEvent {
  type: 'pong'
}

export type ServerMessage = JoinedEvent | PresenceEvent | RelayedEvent | ErrorEvent | PongEvent

export interface SyncDeltaPayload {
  kind: 'delta'
  sentAt: string
  sourceDevice: string
  writes: Array<{
    alias: string
    sheet: string
    address: string
    newValue: string | number | boolean | null
    valueKind?: 'date' | 'number' | 'boolean' | 'string' | 'empty'
  }>
}

export function writesToDelta(
  writes: PlannedWrite[],
  aliasByTargetId: Record<string, string>,
  sourceDevice: string
): SyncDeltaPayload {
  return {
    kind: 'delta',
    sentAt: new Date().toISOString(),
    sourceDevice,
    writes: writes
      .filter((w) => aliasByTargetId[w.targetId])
      .map((w) => ({
        alias: aliasByTargetId[w.targetId],
        sheet: w.sheet,
        address: w.address,
        newValue: w.newValue,
        valueKind: w.valueKind
      }))
  }
}
