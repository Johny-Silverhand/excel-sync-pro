import http from 'node:http'
import { WebSocketServer } from 'ws'
import { pathToFileURL } from 'node:url'

const DEFAULT_PORT = Number(process.env.PORT || 8787)
const MAX_MESSAGE_BYTES = 2 * 1024 * 1024

export function startSyncServer(options = {}) {
  const port = options.port ?? DEFAULT_PORT
  const host = options.host ?? '0.0.0.0'
  const rooms = new Map()

  const server = http.createServer((req, res) => {
    if (req.url === '/health' || req.url === '/healthz') {
      res.writeHead(200, { 'content-type': 'application/json; charset=utf-8' })
      res.end(JSON.stringify({ ok: true, service: 'excel-sync-pro', rooms: rooms.size }))
      return
    }
    res.writeHead(404, { 'content-type': 'application/json; charset=utf-8' })
    res.end(JSON.stringify({ ok: false }))
  })

  const wss = new WebSocketServer({ server, maxPayload: MAX_MESSAGE_BYTES })

  wss.on('connection', (socket) => {
    socket.isAlive = true
    socket.meta = null

    socket.on('pong', () => {
      socket.isAlive = true
    })

    socket.on('message', (raw) => {
      let msg
      try {
        msg = JSON.parse(String(raw))
      } catch {
        send(socket, { type: 'error', message: 'Некорректный JSON' })
        return
      }

      if (msg.type === 'ping') {
        send(socket, { type: 'pong' })
        return
      }

      if (msg.type === 'join') {
        joinRoom(socket, msg)
        return
      }

      if (msg.type === 'relay') {
        relay(socket, msg)
        return
      }

      send(socket, { type: 'error', message: 'Неизвестный тип сообщения' })
    })

    socket.on('close', () => leaveRoom(socket))
  })

  const heartbeat = setInterval(() => {
    for (const client of wss.clients) {
      if (!client.isAlive) {
        client.terminate()
        continue
      }
      client.isAlive = false
      client.ping()
    }
  }, 30000)

  function joinRoom(socket, msg) {
    const roomId = String(msg.roomId || '').trim()
    const roomAuth = String(msg.roomAuth || '').trim()
    const role = msg.role === 'receiver' ? 'receiver' : 'master'
    const deviceName = String(msg.deviceName || 'Устройство').slice(0, 80)
    if (!roomId || !roomAuth) {
      send(socket, { type: 'error', message: 'Нужны код комнаты и ключ доступа' })
      return
    }

    leaveRoom(socket)

    let room = rooms.get(roomId)
    if (!room) {
      room = { auth: roomAuth, peers: new Set() }
      rooms.set(roomId, room)
    } else if (room.auth !== roomAuth) {
      send(socket, { type: 'error', message: 'Неверный пароль комнаты' })
      socket.close()
      return
    }

    socket.meta = { roomId, role, deviceName }
    room.peers.add(socket)
    send(socket, { type: 'joined', roomId, peers: room.peers.size, role })
    broadcastPresence(room)
  }

  function relay(socket, msg) {
    const meta = socket.meta
    if (!meta) {
      send(socket, { type: 'error', message: 'Сначала войдите в комнату' })
      return
    }
    const room = rooms.get(meta.roomId)
    if (!room) return
    if (!msg.payload || typeof msg.payload !== 'object') {
      send(socket, { type: 'error', message: 'Пустой пакет' })
      return
    }
    for (const peer of room.peers) {
      if (peer !== socket && peer.readyState === 1) {
        send(peer, { type: 'relay', from: meta.deviceName, payload: msg.payload })
      }
    }
  }

  function leaveRoom(socket) {
    const meta = socket.meta
    if (!meta) return
    const room = rooms.get(meta.roomId)
    socket.meta = null
    if (!room) return
    room.peers.delete(socket)
    if (room.peers.size === 0) rooms.delete(meta.roomId)
    else broadcastPresence(room)
  }

  function broadcastPresence(room) {
    const devices = [...room.peers].map((peer) => ({
      deviceName: peer.meta?.deviceName ?? 'Устройство',
      role: peer.meta?.role ?? 'master'
    }))
    for (const peer of room.peers) {
      send(peer, { type: 'presence', peers: room.peers.size, devices })
    }
  }

  function send(socket, payload) {
    if (socket.readyState === 1) socket.send(JSON.stringify(payload))
  }

  return new Promise((resolve) => {
    server.listen(port, host, () => {
      const address = server.address()
      resolve({
        port: typeof address === 'object' && address ? address.port : port,
        close: () =>
          new Promise((done) => {
            clearInterval(heartbeat)
            wss.close()
            server.close(() => done())
          })
      })
    })
  })
}

const isDirectRun = process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href
if (isDirectRun) {
  const started = await startSyncServer()
  console.log(`ExcelSync Pro relay listening on ${started.port}`)
}
