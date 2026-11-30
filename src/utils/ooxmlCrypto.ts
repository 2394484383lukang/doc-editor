import JSZip from 'jszip'
import * as CFB from 'cfb'

const BLOCK_KEY_VERIFIER_HASH_INPUT = new Uint8Array([
  0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79,
])
const BLOCK_KEY_VERIFIER_HASH_VALUE = new Uint8Array([
  0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e,
])
const BLOCK_KEY_KEY_VALUE = new Uint8Array([
  0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6,
])
const BLOCK_KEY_INTEGRITY_HMAC_KEY = new Uint8Array([
  0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6,
])
const BLOCK_KEY_INTEGRITY_HMAC_VAL = new Uint8Array([
  0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33,
])

function getSubtleCrypto(): SubtleCrypto {
  const subtle = globalThis.crypto?.subtle
  if (!subtle) {
    throw new Error('当前环境不支持 Web Crypto 加密，请在 localhost 或 HTTPS 环境下使用加密导出')
  }
  return subtle
}

function randomBytes(length: number): Uint8Array {
  const out = new Uint8Array(length)
  globalThis.crypto.getRandomValues(out)
  return out
}

export function generateRandomLockPassword(): string {
  const bytes = randomBytes(12)
  return Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('')
}

function concatBytes(...arrays: Uint8Array[]): Uint8Array {
  const total = arrays.reduce((sum, a) => sum + a.length, 0)
  const out = new Uint8Array(total)
  let offset = 0
  for (const a of arrays) {
    out.set(a, offset)
    offset += a.length
  }
  return out
}

function encodeUtf16LE(str: string): Uint8Array {
  const buf = new Uint8Array(str.length * 2)
  for (let i = 0; i < str.length; i++) {
    const code = str.charCodeAt(i)
    buf[i * 2] = code & 0xff
    buf[i * 2 + 1] = (code >> 8) & 0xff
  }
  return buf
}

function uint32LE(value: number): Uint8Array {
  const buf = new Uint8Array(4)
  const dv = new DataView(buf.buffer)
  dv.setUint32(0, value >>> 0, true)
  return buf
}

function uint64LE(value: number): Uint8Array {
  const buf = new Uint8Array(8)
  const dv = new DataView(buf.buffer)
  dv.setUint32(0, value >>> 0, true)
  dv.setUint32(4, Math.floor(value / 0x100000000) >>> 0, true)
  return buf
}

function toBase64(bytes: Uint8Array): string {
  let binary = ''
  const chunk = 0x8000
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk))
  }
  return btoa(binary)
}

function fromBase64(b64: string): Uint8Array {
  const binary = atob(b64)
  const out = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) {
    out[i] = binary.charCodeAt(i)
  }
  return out
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer
}

async function sha512(data: Uint8Array): Promise<Uint8Array> {
  const digest = await getSubtleCrypto().digest('SHA-512', toArrayBuffer(data))
  return new Uint8Array(digest)
}

async function hmacSha512(keyBytes: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
  const subtle = getSubtleCrypto()
  const key = await subtle.importKey(
    'raw',
    toArrayBuffer(keyBytes),
    { name: 'HMAC', hash: 'SHA-512' },
    false,
    ['sign'],
  )
  const sig = await subtle.sign('HMAC', key, toArrayBuffer(data))
  return new Uint8Array(sig)
}

/**
 * AES-256-CBC without PKCS#7 padding (MS-OFFCRYPTO uses explicit zero-padding to 16-byte blocks).
 * Since Web Crypto always appends a PKCS#7 block, slicing to `padded.length` yields exact no-pad CBC ciphertext.
 */
async function aesCbcEncryptNoPad(
  keyBytes: Uint8Array,
  iv: Uint8Array,
  plaintext: Uint8Array,
): Promise<Uint8Array> {
  const subtle = getSubtleCrypto()
  const paddedLen = Math.ceil(plaintext.length / 16) * 16 || 16
  const padded = new Uint8Array(paddedLen)
  padded.set(plaintext)

  const cryptoKey = await subtle.importKey(
    'raw',
    toArrayBuffer(keyBytes),
    { name: 'AES-CBC' },
    false,
    ['encrypt'],
  )
  const encrypted = await subtle.encrypt(
    { name: 'AES-CBC', iv: toArrayBuffer(iv) },
    cryptoKey,
    toArrayBuffer(padded),
  )
  return new Uint8Array(encrypted).slice(0, paddedLen)
}

/**
 * OOXML Sheet / Workbook / Word documentProtection SHA-512 hash (hash FIRST, then uint32LE iterator).
 */
export async function computeOoxmlProtectionHash(
  password: string,
  spinCount = 20000,
): Promise<{ hashBase64: string; saltBase64: string; spinCount: number }> {
  const salt = randomBytes(16)
  const pwBytes = encodeUtf16LE(password)
  let hash = await sha512(concatBytes(salt, pwBytes))

  const iterBuf = new Uint8Array(hash.length + 4)
  const iterView = new DataView(iterBuf.buffer)
  for (let i = 0; i < spinCount; i++) {
    iterBuf.set(hash, 0)
    iterView.setUint32(hash.length, i, true)
    hash = await sha512(iterBuf)
  }

  return {
    hashBase64: toBase64(hash),
    saltBase64: toBase64(salt),
    spinCount,
  }
}

/**
 * Applies native Word Read-Only Edit Protection (`<w:documentProtection w:edit="readOnly" w:enforcement="1" .../>`)
 * inside `word/settings.xml`. Enforced natively by WPS Writer & Microsoft Word.
 */
export async function applyDocxReadOnlyProtection(
  docxBuffer: ArrayBuffer,
  writePassword: string,
): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(docxBuffer)
  const settingsFile = zip.file('word/settings.xml')
  if (!settingsFile) return docxBuffer

  const effectivePassword = writePassword || generateRandomLockPassword()
  const { hashBase64, saltBase64, spinCount } = await computeOoxmlProtectionHash(
    effectivePassword,
    20000,
  )

  let settingsXml = await settingsFile.async('string')
  // Remove any existing protection nodes before inserting fresh ones
  settingsXml = settingsXml.replace(/<w:documentProtection\b[^>]*\/>/g, '')
  settingsXml = settingsXml.replace(/<w:writeProtection\b[^>]*\/>/g, '')

  const protectionXml =
    `<w:writeProtection w:recommended="1"/>` +
    `<w:documentProtection w:edit="readOnly" w:enforcement="1" ` +
    `w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" ` +
    `w:cryptAlgorithmSid="14" w:cryptSpinCount="${spinCount}" ` +
    `w:hash="${hashBase64}" w:salt="${saltBase64}"/>`

  settingsXml = settingsXml.replace('</w:settings>', `${protectionXml}</w:settings>`)
  zip.file('word/settings.xml', settingsXml)

  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' })
}

/**
 * Applies native Excel Workbook Structure Protection (`<workbookProtection lockStructure="1" .../>`)
 * and Read-Only recommendation inside `xl/workbook.xml`.
 */
export async function applyXlsxWorkbookProtection(
  xlsxBuffer: ArrayBuffer,
  writePassword: string,
): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(xlsxBuffer)
  const wbFile = zip.file('xl/workbook.xml')
  if (!wbFile) return xlsxBuffer

  const effectivePassword = writePassword || generateRandomLockPassword()
  const { hashBase64, saltBase64, spinCount } = await computeOoxmlProtectionHash(
    effectivePassword,
    20000,
  )

  let wbXml = await wbFile.async('string')
  wbXml = wbXml.replace(/<workbookProtection\b[^>]*\/>/g, '')
  wbXml = wbXml.replace(/<fileSharing\b[^>]*\/>/g, '')

  const protectionTag =
    `<fileSharing readOnlyRecommended="1"/>` +
    `<workbookProtection lockStructure="1" workbookAlgorithmName="SHA-512" ` +
    `workbookHashValue="${hashBase64}" workbookSaltValue="${saltBase64}" ` +
    `workbookSpinCount="${spinCount}"/>`

  if (wbXml.includes('<bookViews>')) {
    wbXml = wbXml.replace('<bookViews>', `${protectionTag}<bookViews>`)
  } else if (wbXml.includes('<sheets>')) {
    wbXml = wbXml.replace('<sheets>', `${protectionTag}<sheets>`)
  } else {
    wbXml = wbXml.replace('</workbook>', `${protectionTag}</workbook>`)
  }

  zip.file('xl/workbook.xml', wbXml)
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' })
}

/**
 * MS-OFFCRYPTO Agile Encryption key derivation (iterator FIRST, then previous hash).
 */
async function deriveAgilePasswordHash(
  password: string,
  salt: Uint8Array,
  spinCount: number,
): Promise<Uint8Array> {
  const pwBytes = encodeUtf16LE(password)
  let hash = await sha512(concatBytes(salt, pwBytes))

  const iterBuf = new Uint8Array(4 + hash.length)
  const iterView = new DataView(iterBuf.buffer)
  for (let i = 0; i < spinCount; i++) {
    iterView.setUint32(0, i, true)
    iterBuf.set(hash, 4)
    hash = await sha512(iterBuf)
  }
  return hash
}

async function deriveAgileBlockKey(
  passwordHash: Uint8Array,
  blockKey: Uint8Array,
  keySizeBytes: number,
): Promise<Uint8Array> {
  const h = await sha512(concatBytes(passwordHash, blockKey))
  if (h.length >= keySizeBytes) return h.slice(0, keySizeBytes)
  const out = new Uint8Array(keySizeBytes)
  out.fill(0x36)
  out.set(h, 0)
  return out
}

/**
 * Encrypts a `.docx` or `.xlsx` ZIP package using standard MS-OFFCRYPTO Agile Encryption
 * (AES-256-CBC + SHA-512 + HMAC-SHA512 dataIntegrity inside an OLE2 CFB container).
 * Supported natively by WPS Office, Microsoft Office 2010+, and LibreOffice.
 */
export async function encryptOoxmlAgile(
  zipBuffer: ArrayBuffer,
  openPassword: string,
): Promise<ArrayBuffer> {
  const spinCount = 20000
  const keyBits = 256
  const keyBytes = keyBits / 8
  const blockSize = 16
  const hashSize = 64
  const saltSize = 16
  const segmentSize = 4096

  const plainBytes = new Uint8Array(zipBuffer)
  const keyDataSalt = randomBytes(saltSize)
  const pwSalt = randomBytes(saltSize)
  const packageKey = randomBytes(keyBytes)

  // 1. Encrypt package in 4096-byte segments
  const totalSegments = Math.max(1, Math.ceil(plainBytes.length / segmentSize))
  const encryptedChunks: Uint8Array[] = [uint64LE(plainBytes.length)]

  for (let seg = 0; seg < totalSegments; seg++) {
    const start = seg * segmentSize
    const end = Math.min(plainBytes.length, start + segmentSize)
    const slice = plainBytes.subarray(start, end)
    const ivHash = await sha512(concatBytes(keyDataSalt, uint32LE(seg)))
    const segIv = ivHash.slice(0, blockSize)
    const encSeg = await aesCbcEncryptNoPad(packageKey, segIv, slice)
    encryptedChunks.push(encSeg)
  }

  const encryptedPackage = concatBytes(...encryptedChunks)

  // 2. Compute HMAC-SHA512 dataIntegrity over EncryptedPackage
  const hmacKey = randomBytes(hashSize)
  const hmacValue = await hmacSha512(hmacKey, encryptedPackage)

  const ivHmacKey = (await sha512(concatBytes(keyDataSalt, BLOCK_KEY_INTEGRITY_HMAC_KEY))).slice(
    0,
    blockSize,
  )
  const encryptedHmacKey = await aesCbcEncryptNoPad(packageKey, ivHmacKey, hmacKey)

  const ivHmacVal = (await sha512(concatBytes(keyDataSalt, BLOCK_KEY_INTEGRITY_HMAC_VAL))).slice(
    0,
    blockSize,
  )
  const encryptedHmacValue = await aesCbcEncryptNoPad(packageKey, ivHmacVal, hmacValue)

  // 3. Derive password key encryptor fields
  const pwHash = await deriveAgilePasswordHash(openPassword, pwSalt, spinCount)
  const verifierInput = randomBytes(saltSize)
  const verifierHash = await sha512(verifierInput)

  const kVerifierInput = await deriveAgileBlockKey(pwHash, BLOCK_KEY_VERIFIER_HASH_INPUT, keyBytes)
  const kVerifierValue = await deriveAgileBlockKey(pwHash, BLOCK_KEY_VERIFIER_HASH_VALUE, keyBytes)
  const kKeyValue = await deriveAgileBlockKey(pwHash, BLOCK_KEY_KEY_VALUE, keyBytes)

  const encryptedVerifierHashInput = await aesCbcEncryptNoPad(kVerifierInput, pwSalt, verifierInput)
  const encryptedVerifierHashValue = await aesCbcEncryptNoPad(kVerifierValue, pwSalt, verifierHash)
  const encryptedKeyValue = await aesCbcEncryptNoPad(kKeyValue, pwSalt, packageKey)

  // 4. Build EncryptionInfo stream (8-byte Agile header + UTF-8 XML)
  const xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" ` +
    `xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" ` +
    `xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">` +
    `<keyData saltSize="${saltSize}" blockSize="${blockSize}" keyBits="${keyBits}" hashSize="${hashSize}" ` +
    `cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" ` +
    `saltValue="${toBase64(keyDataSalt)}"/>` +
    `<dataIntegrity encryptedHmacKey="${toBase64(encryptedHmacKey)}" ` +
    `encryptedHmacValue="${toBase64(encryptedHmacValue)}"/>` +
    `<keyEncryptors>` +
    `<keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">` +
    `<p:encryptedKey spinCount="${spinCount}" saltSize="${saltSize}" blockSize="${blockSize}" ` +
    `keyBits="${keyBits}" hashSize="${hashSize}" cipherAlgorithm="AES" ` +
    `cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" ` +
    `saltValue="${toBase64(pwSalt)}" ` +
    `encryptedVerifierHashInput="${toBase64(encryptedVerifierHashInput)}" ` +
    `encryptedVerifierHashValue="${toBase64(encryptedVerifierHashValue)}" ` +
    `encryptedKeyValue="${toBase64(encryptedKeyValue)}"/>` +
    `</keyEncryptor>` +
    `</keyEncryptors>` +
    `</encryption>`

  const header = new Uint8Array([0x04, 0x00, 0x04, 0x00, 0x40, 0x00, 0x00, 0x00])
  const xmlBytes = new TextEncoder().encode(xml)
  const encryptionInfo = concatBytes(header, xmlBytes)

  // 5. Wrap in OLE2 Compound File Binary (CFB)
  const cfb = CFB.utils.cfb_new()
  CFB.utils.cfb_add(cfb, 'EncryptionInfo', encryptionInfo)
  CFB.utils.cfb_add(cfb, 'EncryptedPackage', encryptedPackage)
  const out = CFB.write(cfb, { type: 'array' }) as number[]
  return new Uint8Array(out).buffer
}

/**
 * Helper used for verification & round-trip decryption of Agile-encrypted OOXML files.
 */
export async function decryptOoxmlAgile(
  cfbBuffer: ArrayBuffer,
  openPassword: string,
): Promise<ArrayBuffer> {
  const cfb = CFB.read(new Uint8Array(cfbBuffer), { type: 'array' })
  const infoEntry = CFB.find(cfb, 'EncryptionInfo')
  const pkgEntry = CFB.find(cfb, 'EncryptedPackage')
  if (!infoEntry || !pkgEntry) {
    throw new Error('不是有效的加密 Office 文档')
  }

  const infoBytes = new Uint8Array(infoEntry.content as Uint8Array)
  const xmlStr = new TextDecoder().decode(infoBytes.subarray(8))

  const getAttr = (tag: string, attr: string): string => {
    const tagMatch = xmlStr.match(new RegExp(`<${tag}\\b[^>]*>`))
    if (!tagMatch) throw new Error(`Missing <${tag}>`)
    const attrMatch = tagMatch[0].match(new RegExp(`${attr}="([^"]+)"`))
    if (!attrMatch) throw new Error(`Missing ${attr} on <${tag}>`)
    return attrMatch[1]
  }

  const spinCount = Number(getAttr('p:encryptedKey', 'spinCount'))
  const keyBits = Number(getAttr('p:encryptedKey', 'keyBits'))
  const keyBytes = keyBits / 8
  const blockSize = Number(getAttr('keyData', 'blockSize'))
  const keyDataSalt = fromBase64(getAttr('keyData', 'saltValue'))
  const pwSalt = fromBase64(getAttr('p:encryptedKey', 'saltValue'))
  const encVerifierInput = fromBase64(getAttr('p:encryptedKey', 'encryptedVerifierHashInput'))
  const encVerifierValue = fromBase64(getAttr('p:encryptedKey', 'encryptedVerifierHashValue'))
  const encKeyValue = fromBase64(getAttr('p:encryptedKey', 'encryptedKeyValue'))
  const encHmacKey = fromBase64(getAttr('dataIntegrity', 'encryptedHmacKey'))
  const encHmacVal = fromBase64(getAttr('dataIntegrity', 'encryptedHmacValue'))

  // Decrypt helper for no-pad CBC via Web Crypto (appends valid PKCS#7 block via encrypt trick)
  const aesCbcDecryptNoPad = async (
    keyRaw: Uint8Array,
    iv: Uint8Array,
    ciphertext: Uint8Array,
  ): Promise<Uint8Array> => {
    const subtle = getSubtleCrypto()
    const key = await subtle.importKey('raw', toArrayBuffer(keyRaw), { name: 'AES-CBC' }, false, [
      'encrypt',
      'decrypt',
    ])
    // Craft a synthetic trailing block whose decryption produces 16 bytes of 0x10 PKCS#7 padding
    const lastCipherBlock = ciphertext.subarray(ciphertext.length - 16)
    const padPlain = new Uint8Array(16).fill(16)
    const fakeLast = new Uint8Array(
      await subtle.encrypt(
        { name: 'AES-CBC', iv: toArrayBuffer(lastCipherBlock) },
        key,
        toArrayBuffer(padPlain),
      ),
    ).slice(0, 16)
    const combined = concatBytes(ciphertext, fakeLast)
    const plain = await subtle.decrypt(
      { name: 'AES-CBC', iv: toArrayBuffer(iv) },
      key,
      toArrayBuffer(combined),
    )
    return new Uint8Array(plain).slice(0, ciphertext.length)
  }

  const pwHash = await deriveAgilePasswordHash(openPassword, pwSalt, spinCount)
  const kVerifierInput = await deriveAgileBlockKey(pwHash, BLOCK_KEY_VERIFIER_HASH_INPUT, keyBytes)
  const kVerifierValue = await deriveAgileBlockKey(pwHash, BLOCK_KEY_VERIFIER_HASH_VALUE, keyBytes)
  const kKeyValue = await deriveAgileBlockKey(pwHash, BLOCK_KEY_KEY_VALUE, keyBytes)

  const verifierInput = await aesCbcDecryptNoPad(kVerifierInput, pwSalt, encVerifierInput)
  const verifierHashExpected = await aesCbcDecryptNoPad(kVerifierValue, pwSalt, encVerifierValue)
  const verifierHashActual = await sha512(verifierInput)

  for (let i = 0; i < verifierHashActual.length; i++) {
    if (verifierHashActual[i] !== verifierHashExpected[i]) {
      throw new Error('密码错误')
    }
  }

  const packageKey = await aesCbcDecryptNoPad(kKeyValue, pwSalt, encKeyValue)
  const pkgBytes = new Uint8Array(pkgEntry.content as Uint8Array)

  // Verify HMAC-SHA512 dataIntegrity
  const ivHmacKey = (await sha512(concatBytes(keyDataSalt, BLOCK_KEY_INTEGRITY_HMAC_KEY))).slice(
    0,
    blockSize,
  )
  const hmacKey = await aesCbcDecryptNoPad(packageKey, ivHmacKey, encHmacKey)
  const ivHmacVal = (await sha512(concatBytes(keyDataSalt, BLOCK_KEY_INTEGRITY_HMAC_VAL))).slice(
    0,
    blockSize,
  )
  const expectedHmac = await aesCbcDecryptNoPad(packageKey, ivHmacVal, encHmacVal)
  const actualHmac = await hmacSha512(hmacKey, pkgBytes)
  for (let i = 0; i < actualHmac.length; i++) {
    if (actualHmac[i] !== expectedHmac[i]) {
      throw new Error('文档完整性校验失败')
    }
  }

  const origSize = new DataView(pkgBytes.buffer, pkgBytes.byteOffset, 8).getUint32(0, true)
  const encData = pkgBytes.subarray(8)
  const segmentSize = 4096
  const out = new Uint8Array(origSize)

  let offset = 0
  let seg = 0
  while (offset < encData.length && seg * segmentSize < origSize) {
    const chunk = encData.subarray(offset, Math.min(encData.length, offset + segmentSize))
    const segIv = (await sha512(concatBytes(keyDataSalt, uint32LE(seg)))).slice(0, blockSize)
    const dec = await aesCbcDecryptNoPad(packageKey, segIv, chunk)
    const remaining = origSize - seg * segmentSize
    out.set(dec.subarray(0, Math.min(dec.length, remaining)), seg * segmentSize)
    offset += chunk.length
    seg++
  }

  return out.buffer
}
