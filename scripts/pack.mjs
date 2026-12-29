import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { cpSync, globSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { createHash } from 'node:crypto'

const pkg = JSON.parse(readFileSync('package.json', 'utf8'))
const manifest = JSON.parse(readFileSync('vulcan-skill.json', 'utf8'))
assert.equal(manifest.version, pkg.version)
assert.equal(manifest.id, pkg.vulcanSkills.id)
assert.equal(manifest.protocol, pkg.vulcanSkills.protocol)
assert.equal(manifest.runtimes.python.host, pkg.vulcanSkills.host)
assert.equal(manifest.runtimes.python.dependencies, 'host')
// Keep repository links relative. npm displays the README outside the source tree.
// 仓库保留相对链接，打包时仅在临时目录为 npm 页面改写文档和图片链接。
const output = resolve('dist')
const repository = pkg.repository.url.replace(/^git\+/, '').replace(/\.git$/, '')
const raw = repository.replace('github.com', 'raw.githubusercontent.com')
const translations = globSync('README.*.md')
mkdirSync(output, { recursive: true })
const stage = mkdtempSync(join(output, '.package-'))
let archive
try {
  for (const file of [...globSync(pkg.files.filter(pattern => !pattern.startsWith('!'))), 'LICENSE']) {
    cpSync(file, join(stage, file), { recursive: true })
  }
  // npm can select any root README.*.md as the package page.
  // npm 可能选中根目录下任意语言的 README，译本统一放入归档的子目录。
  mkdirSync(join(stage, 'docs/readme'), { recursive: true })
  for (const file of ['README.md', ...translations]) {
    const text = readFileSync(file, 'utf8')
      .replace(/\]\((?![a-z]+:|#)([^)]+)\)/gi, '](' + repository + '/blob/main/$1)')
      .replaceAll('src="assets/', 'src="' + raw + '/main/assets/')
    const directory = file === 'README.md' ? stage : join(stage, 'docs/readme')
    writeFileSync(join(directory, file), text)
  }
  const { scripts, ...metadata } = pkg
  writeFileSync(join(stage, 'package.json'), JSON.stringify(metadata, null, 2) + '\n')
  const packed = execFileSync(process.execPath, [process.env.npm_execpath,
    'pack', '--json', '--ignore-scripts', '--pack-destination', output], { cwd: stage, encoding: 'utf8' })
  archive = JSON.parse(packed)[0]
} finally {
  rmSync(stage, { recursive: true, force: true })
}
assert.equal(archive.name, pkg.name)
assert.equal(archive.version, pkg.version)
const files = new Set(archive.files.map(file => file.path))
for (const file of ['SKILL.md', 'vulcan-skill.json', 'README.md', ...translations.map(file => 'docs/readme/' + file), 'docs/build.md', 'assets/vulcan-logo.png', 'python/defusedxml/__init__.py', 'python/work/ocr_windows.ps1',
  'licenses/defusedxml-LICENSE.txt', 'licenses/vulcan-work-LICENSE.txt',
  ...manifest.tools.flatMap(tool => [tool.entry, tool.inputSchema])]) {
  assert(files.has(file), 'Missing skill asset ' + file)
}
assert.deepEqual([...files].filter(file => /^readme(?:\.[^/]+)?$/i.test(file)), ['README.md'])
for (const file of files) assert(!/(__pycache__|\.pyc$|^tests\/|^dist\/)/.test(file), 'Unexpected file ' + file)
const integrity = 'sha512-' + createHash('sha512').update(readFileSync('dist/' + archive.filename)).digest('base64')
assert.equal(integrity, archive.integrity)
const pin = { id: manifest.id, name: pkg.name, version: pkg.version, file: archive.filename, integrity, vulcanSkills: pkg.vulcanSkills }
writeFileSync('dist/' + manifest.id + '.json', JSON.stringify(pin, null, 2) + '\n')
console.log(archive.filename, archive.size, 'bytes', integrity)
