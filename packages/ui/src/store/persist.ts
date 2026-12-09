// Small localStorage helpers used by the stores. Never stores secrets.
//
// `loadPersisted` validates array/object shapes so a corrupted or adversarial
// localStorage entry (e.g. `conversations: [{messages: "not-an-array"}]`)
// falls back to the default instead of crashing the pane. Without this guard,
// a malformed entry would throw inside a `.map` call deep in a component,
// surface only via the ErrorBoundary, and lose the user's session.

const PREFIX = 'openofficellm:'

/** The shell's localStorage, or null when there is no window (SSR, a worker)
 *  or the browser has disabled storage entirely.
 *
 *  Deliberately reads `window.localStorage` rather than the bare global: under
 *  Node ≥22 a global `localStorage` getter can shadow jsdom's, leaving a store
 *  that silently drops every write in tests. The window property is the one
 *  the page actually uses. */
function storage(): Storage | null {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return null
    return window.localStorage
  } catch {
    // Access itself can throw when storage is blocked by policy.
    return null
  }
}

export function loadPersisted<T>(key: string, fallback: T, validate?: (v: unknown) => v is T): T {
  const store = storage()
  if (!store) return fallback
  try {
    const raw = store.getItem(PREFIX + key)
    if (!raw) return fallback
    const parsed = JSON.parse(raw) as unknown
    if (validate) {
      return validate(parsed) ? parsed : fallback
    }
    return parsed as T
  } catch {
    return fallback
  }
}

/** Persist a value. Returns false when the write failed — most importantly a
 *  quota error — so callers that care (chat history) can tell the user instead
 *  of silently losing their transcript. A missing storage area is not a failure
 *  the user can act on, so it returns true. */
export function savePersisted<T>(key: string, value: T): boolean {
  const store = storage()
  if (!store) return true
  try {
    store.setItem(PREFIX + key, JSON.stringify(value))
    return true
  } catch {
    return false
  }
}

export function removePersisted(key: string): void {
  const store = storage()
  if (!store) return
  try {
    store.removeItem(PREFIX + key)
  } catch {
    // ignore
  }
}

/** Type guard for arrays — used by stores loading conversation/message lists. */
export function isArray(v: unknown): v is unknown[] {
  return Array.isArray(v)
}
