// Regression test for leaf-certificate renewal file modes.
//
// The renewal branch wrote server.key with writeFileSync's default mode, so on
// a typical umask the freshly generated leaf private key was world-readable —
// unlike the initial writeMaterial() path, which is explicitly 0600. Existing
// files keep their old mode across writeFileSync, so the fix also chmods.

import { describe, it, expect, beforeEach, afterEach } from 'vitest'
import fs from 'node:fs'
import path from 'node:path'
import os from 'node:os'
import forge from 'node-forge'
import { loadCertMaterial } from '../tls.js'
import { resolveCertDir, ensureDirs } from '../paths.js'

const TMP_DIR = path.join(os.tmpdir(), `ool-tls-${process.pid}-${Date.now()}`)
let origAppData: string | undefined
let origHome: string | undefined

interface Pair {
  keys: { publicKey: forge.pki.PublicKey; privateKey: forge.pki.PrivateKey }
  cert: forge.pki.Certificate
}

/** A minimal self-issued certificate/keys pair. loadCertMaterial parses PEM and
 *  checks validity, so nothing here needs to verify against a real CA. */
function pair(cn: string, daysValid: number): Pair {
  const keys = forge.pki.rsa.generateKeyPair(2048)
  const cert = forge.pki.createCertificate()
  cert.publicKey = keys.publicKey
  cert.serialNumber = '01'
  cert.validity.notBefore = new Date(Date.now() - 60_000)
  cert.validity.notAfter = new Date(Date.now() + daysValid * 24 * 60 * 60 * 1000)
  cert.setSubject([{ name: 'commonName', value: cn }])
  cert.setIssuer([{ name: 'commonName', value: cn }])
  cert.setExtensions([{ name: 'basicConstraints', cA: false }])
  cert.sign(keys.privateKey, forge.md.sha256.create())
  return { keys, cert }
}

function writeExistingMaterial(): void {
  ensureDirs()
  const dir = resolveCertDir()
  const ca = pair('OpenOfficeLLM Test CA', 3650)
  const leaf = pair('localhost', 1) // inside the 30-day renewal window
  const files: Array<[string, string, number]> = [
    ['ca.crt', forge.pki.certificateToPem(ca.cert), 0o644],
    ['ca.key', forge.pki.privateKeyToPem(ca.keys.privateKey), 0o600],
    ['server.crt', forge.pki.certificateToPem(leaf.cert), 0o644],
    // Deliberately loose: this is the state a pre-fix renewal left behind.
    ['server.key', forge.pki.privateKeyToPem(leaf.keys.privateKey), 0o644],
  ]
  for (const [name, content, mode] of files) {
    fs.writeFileSync(path.join(dir, name), content, { encoding: 'utf8', mode })
    fs.chmodSync(path.join(dir, name), mode)
  }
}

beforeEach(() => {
  fs.rmSync(TMP_DIR, { recursive: true, force: true })
  origAppData = process.env.APPDATA
  origHome = process.env.HOME
  const appdata = path.join(TMP_DIR, 'appdata')
  fs.mkdirSync(appdata, { recursive: true })
  process.env.APPDATA = appdata
  process.env.HOME = TMP_DIR
})

afterEach(() => {
  process.env.APPDATA = origAppData
  process.env.HOME = origHome
  fs.rmSync(TMP_DIR, { recursive: true, force: true })
})

describe('leaf certificate renewal', () => {
  it('renews a leaf inside the renewal window', () => {
    writeExistingMaterial()
    const material = loadCertMaterial()
    expect(material.renewed).toBe(true)
    expect(material.leafKeyPem).toContain('PRIVATE KEY')
  })

  // Windows has no POSIX permission bits: fs.chmod there does no more than
  // toggle the read-only flag and stat reports 0o666. Owner-only is a POSIX
  // guarantee, so it is not asserted on win32, where the key's protection is
  // the user profile's ACL.
  it.skipIf(process.platform === 'win32')('writes the renewed private key owner-only', () => {
    writeExistingMaterial()
    const keyPath = path.join(resolveCertDir(), 'server.key')
    expect(fs.statSync(keyPath).mode & 0o777).toBe(0o644)

    const material = loadCertMaterial()
    expect(material.renewed).toBe(true)
    expect(fs.statSync(keyPath).mode & 0o777).toBe(0o600)
  })
})
