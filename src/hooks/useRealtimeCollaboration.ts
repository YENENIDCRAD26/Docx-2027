import { useEffect, useState, useMemo } from 'react';
import { Capacitor } from '@capacitor/core';
import * as Y from 'yjs';
import { WebsocketProvider } from 'y-websocket';
import { isOfflineModeActive, subscribeOfflineMode } from '../services/offlineModeManager';

export interface Collaborator {
  id: string;
  name: string;
  color: string;
  cursor?: { index: number };
}

export const useRealtimeCollaboration = (documentId: string = 'default-doc') => {
  const [activeUsers, setActiveUsers] = useState<Collaborator[]>([]);
  const [isConnected, setIsConnected] = useState<boolean>(false);
  const [isOffline, setIsOffline] = useState<boolean>(() => isOfflineModeActive());

  useEffect(() => {
    return subscribeOfflineMode((status) => {
      setIsOffline(status.isOffline);
    });
  }, []);

  // Generate consistent user identity for presence tracking
  const localUser = useMemo(() => {
    const savedName = localStorage.getItem('office_user_name') || 'مستخدم محترف';
    const colors = ['#2563eb', '#dc2626', '#16a34a', '#d97706', '#9333ea', '#0891b2', '#e11d48'];
    const randomColor = colors[Math.floor(Math.random() * colors.length)];
    return {
      id: 'user-' + Math.random().toString(36).substring(2, 9),
      name: savedName,
      color: randomColor,
    };
  }, []);

  useEffect(() => {
    // Do not attempt localhost/preview WebSocket loops on native Android APK or when offline
    if (Capacitor.isNativePlatform() || isOffline) {
      setIsConnected(false);
      setActiveUsers([localUser]);
      return;
    }

    // 1. Create Yjs document
    const ydoc = new Y.Doc();
    
    // Determine WebSocket server URL
    const protocol = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
    const host = window.location.host || 'localhost:3000';
    const wsUrl = `${protocol}//${host}/ws/collaboration`;

    let provider: WebsocketProvider | null = null;
    try {
      // 2. Connect to WebSocket Provider
      provider = new WebsocketProvider(wsUrl, documentId, ydoc, {
        connect: true,
      });

      provider.on('status', (event: { status: 'connecting' | 'connected' | 'disconnected' }) => {
        setIsConnected(event.status === 'connected');
      });

      // 3. Track users and cursor indices (Awareness)
      const awareness = provider.awareness;
      awareness.setLocalStateField('user', {
        id: localUser.id,
        name: localUser.name,
        color: localUser.color,
      });

      const updateUsersList = () => {
        const states = Array.from(awareness.getStates().values())
          .map((st: any) => st?.user)
          .filter((u): u is Collaborator => Boolean(u && u.id));
        setActiveUsers(states);
      };

      awareness.on('change', updateUsersList);
    } catch (err) {
      console.warn('Realtime Yjs WebSocket connection error:', err);
    }

    return () => {
      if (provider) {
        provider.destroy();
      }
      ydoc.destroy();
    };
  }, [documentId, localUser, isOffline]);

  return { activeUsers, isConnected, localUser };
};
