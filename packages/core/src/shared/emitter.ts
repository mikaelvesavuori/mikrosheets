export function createEmitter() {
  const handlers = new Map();

  return {
    on(eventName, handler) {
      const listeners = handlers.get(eventName) ?? new Set();
      listeners.add(handler);
      handlers.set(eventName, listeners);
      return () => listeners.delete(handler);
    },
    emit(eventName, payload) {
      const listeners = handlers.get(eventName);
      if (!listeners) {
        return;
      }
      for (const handler of listeners) {
        handler(payload);
      }
    },
  };
}
