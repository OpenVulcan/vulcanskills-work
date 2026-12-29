import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
import path from 'node:path'
import test from 'node:test'

const read = file => JSON.parse(readFileSync(file, 'utf8'))
const manifest = read('vulcan-skill.json')

test('package, host declaration and action schemas agree', () => {
  const pkg = read('package.json')
  assert.equal(manifest.version, pkg.version)
  assert.equal(manifest.id, pkg.vulcanSkills.id)
  assert.equal(manifest.protocol, pkg.vulcanSkills.protocol)
  assert.equal(pkg.vulcanSkills.host, 'dsh')
  const actions = new Set()
  for (const tool of manifest.tools) {
    const runtime = manifest.runtimes[tool.runtime]
    assert.equal(runtime.dependencies, 'host')
    assert.equal(runtime.host, pkg.vulcanSkills.host)
    assert(!actions.has(tool.id), tool.id)
    actions.add(tool.id)
    const schema = read(tool.inputSchema)
    assert.equal(schema.type, 'object', tool.id)
    assert.equal(schema.additionalProperties, false, tool.id)
    for (const key of schema.required ?? []) assert(Object.hasOwn(schema.properties, key), tool.id + '/' + key)
  }
  assert(actions.size > 0)
})

test('document handlers use DSH desktop Python', () => {
  assert(process.env.DSH_PRIMARY_RUNTIME, 'Set DSH_PRIMARY_RUNTIME to the desktop primary-runtime directory.')
  const python = path.join(process.env.DSH_PRIMARY_RUNTIME, 'dependencies/python',
    process.platform === 'win32' ? 'python.exe' : 'bin/python3')
  execFileSync(python, ['-I', '-B', '-X', 'utf8', 'tests/test_office.py'], { stdio: 'inherit', windowsHide: true })
})
