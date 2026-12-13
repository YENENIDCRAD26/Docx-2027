import { WebSocketServer, WebSocket } from 'ws';
import { Server } from 'http';

const rooms = new Map<string, Set<WebSocket>>();

export function setupCollaborationServer(server: Server) {
  const wss = new WebSocketServer({ noServer: true });

  server.on('upgrade', (request, socket, head) => {
    const pathname = request.url ? new URL(request.url, `http://${request.headers.host}`).pathname : '';
    if (pathname.startsWith('/ws/collaboration') || pathname.includes('collaboration')) {
      wss.handleUpgrade(request, socket, head, (ws) => {
        wss.emit('connection', ws, request);
      });
    }
  });

  wss.on('connection', (ws: WebSocket, request) => {
    const url = request.url ? new URL(request.url, `http://${request.headers.host}`) : null;
    let docId = url?.searchParams.get('doc') || 'default-doc';
    if (url && url.pathname) {
      const parts = url.pathname.split('/').filter(Boolean);
      if (parts.length > 1) {
        docId = parts[parts.length - 1];
      }
    }

    if (!rooms.has(docId)) {
      rooms.set(docId, new Set());
    }
    const room = rooms.get(docId)!;
    room.add(ws);

    ws.on('message', (message: Buffer | Uint8Array, isBinary: boolean) => {
      // Broadcast Yjs state sync & awareness messages to all connected clients in room
      for (const client of room) {
        if (client !== ws && client.readyState === WebSocket.OPEN) {
          client.send(message, { binary: isBinary });
        }
      }
    });

    const cleanup = () => {
      room.delete(ws);
      if (room.size === 0) {
        rooms.delete(docId);
      }
    };

    ws.on('close', cleanup);
    ws.on('error', cleanup);
  });
}
