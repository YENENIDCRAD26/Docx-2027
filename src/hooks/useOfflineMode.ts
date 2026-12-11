import { useState, useEffect, useCallback } from 'react';
import {
  isOfflineModeActive,
  isForcedOffline,
  setForcedOffline,
  toggleOfflineMode,
  subscribeOfflineMode,
} from '../services/offlineModeManager';

export function useOfflineMode() {
  const [offlineState, setOfflineState] = useState(() => ({
    isOffline: isOfflineModeActive(),
    isForced: isForcedOffline(),
    isOnline: typeof navigator !== 'undefined' ? navigator.onLine : true,
  }));

  useEffect(() => {
    return subscribeOfflineMode((state) => {
      setOfflineState(state);
    });
  }, []);

  const toggleOffline = useCallback(() => {
    return toggleOfflineMode();
  }, []);

  const setOffline = useCallback((enabled: boolean) => {
    setForcedOffline(enabled);
  }, []);

  return {
    isOffline: offlineState.isOffline,
    isForced: offlineState.isForced,
    isOnline: offlineState.isOnline,
    toggleOffline,
    setOffline,
  };
}
