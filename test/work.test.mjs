import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { existsSync, globSync, readFileSync } from 'node:fs'
import path from 'node:path'
import test from 'node:test'

const read = file => JSON.parse(readFileSync(file, 'utf8'))
const manifest = read('vulcan-skill.json')

test('package, host declaration and action schemas agree', () => {
  const pkg = read('package.json')
  assert.equal(manifest.version, pkg.version)
  assert.equal(manifest.id, pkg.vulcanSkills.id)
  assert.equal(manifest.description, pkg.description)
  const header = readFileSync(manifest.guide, 'utf8').split(/^---\s*$/m)[1]
  assert.equal(JSON.parse(header.match(/^description: (.+)$/m)[1]), manifest.description)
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

test('localized READMEs share language navigation, local resources and the script protocol', () => {
  const languages = globSync('README.*.md')
  const homepage = readFileSync('README.md', 'utf8')
  assert.equal(homepage, readFileSync('README.en.md', 'utf8'))
  assert(languages.includes('README.zh-CN.md'))
  for (const file of languages) {
    const text = readFileSync(file, 'utf8')
    const links = [...text.matchAll(/\]\(([^)]+)\)|src="([^"]+)"/g)].map(match => match[1] ?? match[2])
    for (const link of links) {
      if (!link.startsWith('https:') && !link.startsWith('#')) assert(existsSync(link), file + ' → ' + link)
    }
    for (const other of languages) {
      if (other !== file) assert(links.includes(other), file + ' → ' + other)
    }
    assert(text.includes(manifest.protocol), file + ' script protocol')
    assert(links.includes(manifest.guide), file + ' skill guide')
  }
})

const guide = readFileSync(manifest.guide, 'utf8')
const examples = [...guide.matchAll(/```json\s*([\s\S]*?)```/g)].map(match => JSON.parse(match[1]))

test('guide discovery and sheet mapping examples use declared IDs and the workbook batch contract', () => {
  const query = examples.find(item => item.operation === 'describe')
  assert.equal(query.skill, 'vulcan-work')
  assert(query.actions.length > 1 && new Set(query.actions).size === query.actions.length)
  for (const id of query.actions) assert(manifest.tools.some(tool => tool.id === id), id)
  const batch = examples.find(item => item.action === 'xlsx_list_sheets')
  assert.equal(batch.operation, 'call')
  assert.equal(batch.skill, query.skill)
  assert(query.actions.includes(batch.action))
  assert.deepEqual(Object.keys(batch.arguments), ['paths'])
  const schema = read(manifest.tools.find(tool => tool.id === batch.action).inputSchema)
  assert(batch.arguments.paths.length > 1 && batch.arguments.paths.length <= schema.properties.paths.maxItems)
})

test('the Work conversion example supplies the declared arguments instead of native Office parameters', () => {
  const { skill, action, arguments: example } = examples.find(item => item.action === 'document_convert')
  assert.equal(skill, 'vulcan-work')
  const convert = manifest.tools.find(tool => tool.id === action)
  const schema = read(convert.inputSchema)
  for (const key of schema.required) assert(Object.hasOwn(example, key), key)
  for (const key of Object.keys(example)) assert(Object.hasOwn(schema.properties, key), key)
  assert(schema.properties.format.enum.includes(example.format))
})

test('readback guide and schema share the single-file reader contracts', () => {
  const query = examples.find(item => item.operation === 'describe')
  const { action, skill, arguments: { files } } = examples.find(item => item.action === 'document_readback')
  assert.equal(skill, query.skill)
  assert(query.actions.includes(action))
  const schema = id => read(manifest.tools.find(tool => tool.id === id).inputSchema).properties
  const batch = schema(action).files
  assert(files.length <= batch.maxItems)
  assert.equal(new Set(files.map(f => f.path)).size, files.length)
  for (const file of files) {
    for (const key of Object.keys(file)) assert(Object.hasOwn(batch.items.properties, key), key)
  }
  const { ranges, start_page, end_page } = batch.items.properties
  assert.deepEqual(ranges, schema('xlsx_read_ranges').ranges)
  assert.deepEqual(start_page, schema('pdf_extract_text').start_page)
  assert.deepEqual(end_page, schema('pdf_extract_text').end_page)
})

test('document handlers use DSH desktop Python', () => {
  assert(process.env.DSH_PRIMARY_RUNTIME, 'Set DSH_PRIMARY_RUNTIME to the desktop primary-runtime directory.')
  const python = path.join(process.env.DSH_PRIMARY_RUNTIME, 'dependencies/python',
    process.platform === 'win32' ? 'python.exe' : 'bin/python3')
  execFileSync(python, ['-I', '-B', '-X', 'utf8', 'tests/test_office.py'], { stdio: 'inherit', windowsHide: true })
})
