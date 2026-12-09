import '@testing-library/jest-dom/vitest'
import { afterEach, vi } from 'vitest'
import { cleanup } from '@testing-library/react'

afterEach(() => {
  cleanup()
  vi.clearAllMocks()
})

// Node >= 22 defines an experimental `globalThis.localStorage` getter that
// throws unless `--localstorage-file` was passed. In the jsdom environment that
// getter shadowed jsdom's implementation before the environment was installed,
// so `window.localStorage` is `undefined` in every UI test. jsdom still keeps
// the real Storage objects under its internal `_localStorage`/`_sessionStorage`
// fields; rebind the globals to those. The Node descriptor is configurable, so
// defineProperty replaces it (a plain assignment would invoke the Node setter).
if (typeof window !== 'undefined') {
  const internals = window as unknown as Record<string, unknown>
  for (const [key, internal] of [
    ['localStorage', '_localStorage'],
    ['sessionStorage', '_sessionStorage'],
  ] as const) {
    const storage = internals[internal]
    if (!storage) continue
    Object.defineProperty(globalThis, key, {
      configurable: true,
      enumerable: true,
      writable: true,
      value: storage,
    })
    Object.defineProperty(window, key, {
      configurable: true,
      enumerable: true,
      writable: true,
      value: storage,
    })
  }
}

// jsdom doesn't implement matchMedia — provide a stub.
if (typeof window !== 'undefined' && !window.matchMedia) {
  Object.defineProperty(window, 'matchMedia', {
    writable: true,
    value: (query: string) => ({
      matches: false,
      media: query,
      onchange: null,
      addListener: () => {},
      removeListener: () => {},
      addEventListener: () => {},
      removeEventListener: () => {},
      dispatchEvent: () => false,
    }),
  })
}

// IntersectionObserver stub for virtualization-adjacent code.
if (typeof window !== 'undefined' && !('IntersectionObserver' in window)) {
  Object.defineProperty(window, 'IntersectionObserver', {
    writable: true,
    value: class {
      observe() {}
      unobserve() {}
      disconnect() {}
      takeRecords() {
        return []
      }
    },
  })
}
