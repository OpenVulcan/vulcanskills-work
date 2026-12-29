import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { createHash } from 'node:crypto'

const pkg = JSON.parse(readFileSync('package.json', 'utf8'))
const manifest = JSON.parse(readFileSync('vulcan-skill.json', 'utf8'))
assert.equal(manifest.version, pkg.version)
assert.equal(manifest.id, pkg.vulcanSkills.id)
assert.equal(manifest.protocol, pkg.vulcanSkills.protocol)
assert.equal(manifest.runtimes.python.host, pkg.vulcanSkills.host)
assert.equal(manifest.runtimes.python.dependencies, 'host')
mkdirSync('dist', { recursive: true })
const [archive] = JSON.parse(execFileSync(process.execPath, [process.env.npm_execpath,
  'pack', '--json', '--ignore-scripts', '--pack-destination', 'dist'], { encoding: 'utf8' }))
const files = new Set(archive.files.map(file => file.path))
for (const file of ['SKILL.md', 'vulcan-skill.json', 'README.md', 'docs/build.md', 'assets/vulcan-logo.png', 'python/defusedxml/__init__.py', 'python/work/ocr_windows.ps1',
  'licenses/defusedxml-LICENSE.txt', 'licenses/vulcan-work-LICENSE.txt',
  ...manifest.tools.flatMap(tool => [tool.entry, tool.inputSchema])]) {
  assert(files.has(file), 'Missing skill asset ' + file)
}
for (const file of files) assert(!/(__pycache__|\.pyc$|^tests\/|^dist\/)/.test(file), 'Unexpected file ' + file)
const integrity = 'sha512-' + createHash('sha512').update(readFileSync('dist/' + archive.filename)).digest('base64')
assert.equal(integrity, archive.integrity)
const pin = { id: manifest.id, name: pkg.name, version: pkg.version, file: archive.filename, integrity, vulcanSkills: pkg.vulcanSkills }
writeFileSync('dist/' + manifest.id + '.json', JSON.stringify(pin, null, 2) + '\n')
console.log(archive.filename, archive.size, 'bytes', integrity)
