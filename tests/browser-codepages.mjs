import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { runInNewContext } from 'node:vm'

// A text-mode rebuild can drop SUB (0x1a) from the packed codepage tables.
// Load the browser build without Node globals so an installed codepage module
// cannot mask the missing bytes.
const context = {}
const code = readFileSync(new URL('../dist/xlsx.full.min.js', import.meta.url), 'utf8')
runInNewContext(code, context, { timeout: 10000 })
const { version } = JSON.parse(readFileSync(new URL('../package.json', import.meta.url)))
assert.equal(context.XLSX.version, version)
for (const codepage of [1250, 1251, 1252, 1253, 1254]) {
  const table = context.cptable[codepage].dec
  for (let i = 0x1a; i <= 0x7e; i++) {
    assert.equal(table[i], String.fromCharCode(i), 'Codepage ' + codepage + ' offset ' + i)
  }
}
console.log('Browser codepage offsets passed')
