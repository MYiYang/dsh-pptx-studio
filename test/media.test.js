/**
 * Snapshot path: `deck.json` → PNG (Pillow) → image PDF (stdlib).
 *
 * These are the checks that make "PDF/PNG without Office" believable:
 * geometry must follow the canvas conversion (1in = 96px), page count must
 * match the deck, the PDF must be a real PDF with one image per page, and a
 * missing CJK font must be reported instead of silently rendering tofu.
 *
 * Run: node test/media.test.js
 */
import assert from 'node:assert/strict'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

import { PythonRunner, runProcess } from '../lib/python.js'

let passed = 0
/**
 * Run one named check.
 * @param {string} name - test name.
 * @param {() => Promise<void>|void} fn - body.
 * @returns {Promise<void>} resolves when done.
 */
async function test(name, fn) {
  try {
    await fn()
    passed += 1
    console.log(`ok - ${name}`)
  } catch (error) {
    console.error(`not ok - ${name}`)
    throw error
  }
}

const ASSETS = fileURLToPath(new URL('../assets/', import.meta.url))
const runner = new PythonRunner({ assetsDir: ASSETS, log: () => {} })
const python = await runner.interpreter()
assert.ok(python, 'python + python-pptx is required for the python-side checks')

/** A deck with every element family the snapshot renderer must handle. */
const DECK = {
  version: 2,
  id: 'deck_media',
  title: '媒体自检',
  size: { w: 13.333, h: 7.5 },
  theme: {
    colors: { ink: '#0F172A', muted: '#94A3B8', accent: '#22D3EE', surface: '#F1F5F9', background: '#FFFFFF' },
    fonts: { latin: 'Microsoft YaHei', ea: 'Microsoft YaHei', heading: 'Microsoft YaHei' },
  },
  template: null,
  pipeline: { stage: 'built' },
  slides: [
    {
      id: 's1',
      background: { color: '#0F172A' },
      notes: '第一页的备注',
      elements: [
        { id: 'e1', type: 'rect', box: [0.6, 0.6, 12.1, 1.2], fill: '#16233B', line: '#24344F', radius: 0.12 },
        { id: 'e2', type: 'text', box: [0.9, 0.8, 8, 0.8], text: '标题一行', style: { size: 30, bold: true, color: '#F1F5F9' } },
        {
          id: 'e3', type: 'text', box: [0.9, 2.2, 11.5, 1],
          paragraphs: [{ text: '正文混排：', bold: true, runs: [{ text: '粗体', bold: true, color: '#22D3EE' }, { text: ' 与普通文字' }] }],
          style: { size: 14, color: '#CBD5E1' },
        },
        { id: 'e4', type: 'table', box: [0.9, 3.6, 6, 1.6], table: { header: true, rows: [['指标', '数值'], ['DAU', '+15%']] } },
        { id: 'e5', type: 'chart', box: [7.4, 3.4, 4.6, 2.4], chart: { kind: 'column', categories: ['Q1', 'Q2'], series: [{ name: '营收', values: [12, 20] }] } },
        { id: 'e6', type: 'line', box: [0.9, 6.6, 11.5, 0], line: '#24344F', lineWidth: 1 },
      ],
    },
    {
      id: 's2',
      background: { color: '#FFFFFF' },
      elements: [
        { id: 'e7', type: 'text', box: [0.9, 0.9, 10, 0.7], text: '第二页', style: { size: 24, bold: true, color: '#0F172A' } },
        { id: 'e8', type: 'rect', box: [0.9, 2, 3, 1.2], fill: '#F1F5F9', radius: 0.1, shadow: true },
      ],
    },
  ],
}

const workspace = mkdtempSync(join(tmpdir(), 'pptx-studio-media-'))
const deckPath = join(workspace, 'deck.json')
writeFileSync(deckPath, JSON.stringify(DECK, null, 2))

/**
 * Run one bundled helper and parse its JSON line.
 * @param {string} script - file name inside assets/.
 * @param {string[]} args - arguments.
 * @returns {Promise<any>} parsed report.
 */
async function helper(script, args) {
  const out = await runProcess(python, [join(ASSETS, script), ...args], { timeoutMs: 120_000 })
  const line = out.stdout.trim().split('\n').pop() || ''
  assert.ok(
    line.startsWith('{'),
    `${script} must print one JSON line; got stdout=${out.stdout.slice(0, 300)} stderr=${out.stderr.slice(0, 300)}`,
  )
  return JSON.parse(line)
}

await test('snapshot renders one PNG per page at the canvas conversion', async () => {
  const dir = join(workspace, 'png')
  const report = await helper('snapshot.py', [deckPath, '--out', dir, '--width', '1920'])
  assert.equal(report.ok, true, report.error)
  assert.equal(report.engine, 'snapshot')
  assert.equal(report.fidelity, 'snapshot')
  assert.equal(report.width, 1920)
  assert.equal(report.height, 1080, '16:9 at 1920px wide is 1080px tall')
  assert.equal(report.pages.length, 2)
  const files = readdirSync(dir).sort()
  assert.deepEqual(files, ['01.png', '02.png'])
  for (const page of report.pages) assert.ok(statSync(join(dir, page.file)).size > 1000, 'a page must not be blank')
  assert.ok(report.ms >= 0)
  assert.equal(typeof report.fonts.cjk, 'boolean')
})

await test('snapshot honours --range and --format', async () => {
  const dir = join(workspace, 'range')
  const single = await helper('snapshot.py', [deckPath, '--out', dir, '--width', '960', '--range', '2'])
  assert.equal(single.ok, true)
  assert.equal(single.pages.length, 1)
  assert.equal(single.pages[0].page, 2)
  assert.equal(single.width, 960)
  assert.equal(single.height, 540)
  assert.deepEqual(readdirSync(dir), ['02.png'])

  const jpegDir = join(workspace, 'jpg')
  const jpeg = await helper('snapshot.py', [deckPath, '--out', jpegDir, '--width', '640', '--format', 'jpeg', '--quality', '80'])
  assert.equal(jpeg.ok, true)
  assert.deepEqual(readdirSync(jpegDir).sort(), ['01.jpg', '02.jpg'])
  const header = readFileSync(join(jpegDir, '01.jpg')).subarray(0, 2)
  assert.equal(header[0], 0xFF)
  assert.equal(header[1], 0xD8)
})

await test('pdf_from_images writes an image PDF with one page per image', async () => {
  const images = join(workspace, 'jpg')
  const out = join(workspace, 'deck.pdf')
  const report = await helper('pdf_from_images.py', [deckPath, out, '--images', images, '--title', '媒体自检'])
  assert.equal(report.ok, true, report.error)
  assert.equal(report.engine, 'snapshot-pdf')
  assert.equal(report.pages, 2)
  assert.equal(report.width, 959.976)
  assert.equal(report.height, 540)
  const body = readFileSync(out, 'latin1')
  assert.equal(body.slice(0, 5), '%PDF-')
  assert.ok(body.includes('/Count 2'), 'one page object per image')
  assert.ok(body.includes('/DCTDecode'), 'images are embedded as JPEG streams')
  assert.ok(body.includes('/MediaBox [0 0 959.976000 540.000000]'), 'page box follows the deck size in points')
  assert.ok(body.includes('/Producer (dsh-pptx-studio snapshot)'))
  assert.ok(body.trimEnd().endsWith('%%EOF'))
  const trailerAt = body.lastIndexOf('startxref')
  const startxref = Number(body.slice(trailerAt, trailerAt + 40).split('\n')[1])
  assert.equal(body.slice(startxref, startxref + 4), 'xref', 'startxref must point at the xref table')
  const xref = body.slice(startxref).split('\n')
  assert.match(xref[3], /^\d{10} 00000 n $/)
  const offset = Number(xref[3].slice(0, 10))
  assert.equal(body.slice(offset, offset + 5), '1 0 o', 'the first object must sit at its recorded offset')
})

await test('pdf_from_images refuses an empty image set', async () => {
  const empty = join(workspace, 'empty')
  mkdirSync(empty, { recursive: true })
  const report = await helper('pdf_from_images.py', [deckPath, join(workspace, 'nope.pdf'), '--images', empty])
  assert.equal(report.ok, false)
  assert.match(report.error, /没有可拼的图片/)
})

await test('font resolution reports what this host can use', async () => {
  const report = await helper('fonts.py', [])
  assert.equal(typeof report.cjk, 'boolean')
  assert.equal(typeof report.source, 'string')
  assert.ok(Array.isArray(report.candidates))
  if (report.cjk) {
    assert.ok(existsSync(report.regular.path), 'the resolved font file must exist')
    assert.match(report.regular.path, /\.(ttf|ttc|otf)$/i)
  }
})

rmSync(workspace, { recursive: true, force: true })
console.log(`\nmedia: ${passed} checks passed`)
