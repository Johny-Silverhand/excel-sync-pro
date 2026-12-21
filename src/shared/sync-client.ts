import WebSocket from 'ws'
import type { DeviceRole } from './types'
import { decryptJson, deriveRoomAuth, deriveRoomKey, encryptJson, type EncryptedPayload } from './crypto'
import type { ClientMessage, ServerMessage, SyncDeltaPayload } from './protocol'

export interface SyncClientOptions {
  serverUrl: string
  roomId: string
  passphrase: string
  role: DeviceRole
  deviceName: string
  onStatus?: (status: 'connecting' | 'connected' | 'disconnected' | 'error', message: string, peers?: number) => void
  onDelta?: (delta: SyncDeltaPayload, from: string) => void | Promise<void>
}

export class InternetSyncClient {
  private ws: WebSocket | null = null
  private closed = false
  private attempt = 0
  private reconnectTimer: NodeJS.Timeout | null = null
  private pingTimer: NodeJS.Timeout | null = null
  private key: Buffer
  private roomAuth: string

  constructor(private readonly options: SyncClientOptions) {
    this.key = deriveRoomKey(options.passphrase, options.roomId)
    this.roomAuth = deriveRoomAuth(options.passphrase, options.roomId)
  }

  connect(): void {
    this.closed = false
    this.open()
  }

  disconnect(): void {
    this.closed = true
    this.clearTimers()
    this.ws?.close()
    this.ws = null
    this.options.onStatus?.('disconnected', 'Отключено')
  }

  isConnected(): boolean {
    return this.ws?.readyState === WebSocket.OPEN
  }

  async sendDelta(delta: SyncDeltaPayload): Promise<void> {
    if (!this.ws || this.ws.readyState !== WebSocket.OPEN) {
      throw new Error('Нет соединения с сервером синхронизации')
    }
    const payload = encryptJson(delta, this.key)
    const message: ClientMessage = { type: 'relay', payload }
    this.ws.send(JSON.stringify(message))
  }

  async testConnection(timeoutMs = 5000): Promise<{ ok: boolean; message: string }> {
    return new Promise((resolve) => {
      let settled = false
      const client = new InternetSyncClient({
        ...this.options,
        onStatus: (status, message) => {
          if (settled) return
          if (status === 'connected') {
            settled = true
            client.disconnect()
            resolve({ ok: true, message: message || 'Соединение установлено' })
          } else if (status === 'error') {
            settled = true
            client.disconnect()
            resolve({ ok: false, message })
          }
        }
      })
      client.connect()
      setTimeout(() => {
        if (settled) return
        settled = true
        client.disconnect()
        resolve({ ok: false, message: 'Сервер не ответил вовремя' })
      }, timeoutMs)
    })
  }

  private open(): void {
    this.clearTimers()
    this.options.onStatus?.('connecting', 'Подключение…')
    try {
      this.ws = new WebSocket(this.options.serverUrl)
    } catch (err) {
      this.options.onStatus?.('error', err instanceof Error ? err.message : 'Ошибка подключения')
      this.scheduleReconnect()
      return
    }

    this.ws.on('open', () => {
      this.attempt = 0
      const join: ClientMessage = {
        type: 'join',
        roomId: this.options.roomId,
        roomAuth: this.roomAuth,
        role: this.options.role,
        deviceName: this.options.deviceName || 'Устройство'
      }
      this.ws?.send(JSON.stringify(join))
      this.pingTimer = setInterval(() => {
        if (this.ws?.readyState === WebSocket.OPEN) {
          this.ws.send(JSON.stringify({ type: 'ping' } satisfies ClientMessage))
        }
      }, 20000)
    })

    this.ws.on('message', (raw) => {
      void this.handleMessage(String(raw))
    })

    this.ws.on('close', () => {
      this.clearPing()
      if (!this.closed) {
        this.options.onStatus?.('disconnected', 'Соединение потеряно, повторная попытка…')
        this.scheduleReconnect()
      }
    })

    this.ws.on('error', (err) => {
      this.options.onStatus?.('error', err.message || 'Ошибка WebSocket')
    })
  }

  private async handleMessage(raw: string): Promise<void> {
    let msg: ServerMessage
    try {
      msg = JSON.parse(raw) as ServerMessage
    } catch {
      return
    }
    if (msg.type === 'joined') {
      this.options.onStatus?.('connected', `В комнате ${msg.roomId}`, msg.peers)
      return
    }
    if (msg.type === 'presence') {
      this.options.onStatus?.('connected', `Устройств в комнате: ${msg.peers}`, msg.peers)
      return
    }
    if (msg.type === 'error') {
      this.options.onStatus?.('error', msg.message)
      return
    }
    if (msg.type === 'relay') {
      try {
        const delta = decryptJson<SyncDeltaPayload>(msg.payload as EncryptedPayload, this.key)
        if (delta?.kind === 'delta') {
          await this.options.onDelta?.(delta, msg.from)
        }
      } catch {
        this.options.onStatus?.('error', 'Не удалось расшифровать входящий пакет. Проверьте пароль комнаты.')
      }
    }
  }

  private scheduleReconnect(): void {
    if (this.closed) return
    const delay = Math.min(30000, 1000 * 2 ** this.attempt)
    this.attempt++
    this.reconnectTimer = setTimeout(() => this.open(), delay)
  }

  private clearPing(): void {
    if (this.pingTimer) clearInterval(this.pingTimer)
    this.pingTimer = null
  }

  private clearTimers(): void {
    this.clearPing()
    if (this.reconnectTimer) clearTimeout(this.reconnectTimer)
    this.reconnectTimer = null
  }
}
