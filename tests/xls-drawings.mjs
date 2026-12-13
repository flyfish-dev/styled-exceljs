import assert from 'node:assert/strict'
import { createRequire } from 'node:module'
import { resolve } from 'node:path'
import { pathToFileURL } from 'node:url'

const require = createRequire(import.meta.url)

function u16(value) {
  return [value & 0xff, (value >> 8) & 0xff]
}

function u32(value) {
  return [value & 0xff, (value >> 8) & 0xff, (value >> 16) & 0xff, (value >> 24) & 0xff]
}

function biffRecord(rt, body) {
  return [...u16(rt), ...u16(body.length), ...body]
}

function oaHeader(ver, inst, fbt, cb) {
  return [...u16((ver & 0x0f) | ((inst & 0x0fff) << 4)), ...u16(fbt), ...u32(cb)]
}

function oaBsePng(pngBytes) {
  const blipBody = [...new Array(16).fill(0x11), 0xff, ...pngBytes]
  const blip = [...oaHeader(0, 0x6e0, 0xf01e, blipBody.length), ...blipBody]
  const bseHeader = [
    6, // btWin32 = msoblipPNG
    6, // btMacOS = msoblipPNG
    ...new Array(16).fill(0x22), // rgbUid
    0xff,
    0x00, // tag
    ...u32(blip.length),
    ...u32(1), // cRef
    ...u32(0), // foDelay
    0,
    0,
    0,
    0, // usage/cbName/unused
  ]
  const body = [...bseHeader, ...blip]
  return [...oaHeader(2, 6, 0xf007, body.length), ...body]
}

function oaSpContainer(spid, pib, from, to) {
  const fsp = [...oaHeader(2, 75, 0xf00a, 8), ...u32(spid), ...u32(0x0a00)]
  const fopt = pib != null
    ? [...oaHeader(3, 1, 0xf00b, 6), ...u16(260 | 0x4000), ...u32(pib)]
    : []
  const anchor = [
    ...oaHeader(0, 0, 0xf010, 18),
    ...u16(2),
    ...u16(from.col),
    ...u16(from.dx),
    ...u16(from.row),
    ...u16(from.dy),
    ...u16(to.col),
    ...u16(to.dx),
    ...u16(to.row),
    ...u16(to.dy),
  ]
  const clientData = oaHeader(0, 0, 0xf011, 0)
  const body = [...fsp, ...fopt, ...anchor, ...clientData]
  return [...oaHeader(0x0f, 0, 0xf004, body.length), ...body]
}

function buildObjRecord(ot, id) {
  const ftCmo = [
    ...u16(0x0015),
    ...u16(18),
    ...u16(ot),
    ...u16(id),
    ...u16(0x0011),
    ...new Array(12).fill(0),
  ]
  const ftEnd = [...u16(0x0000), ...u16(0)]
  return biffRecord(0x005d, [...ftCmo, ...ftEnd])
}

// Minimal 1x1 transparent PNG
const TINY_PNG = [
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
  0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
  0x42, 0x60, 0x82,
]

function buildSyntheticBiff8Workbook(cfbApi, { shortText = false, mixedText = false, splitImage = false, trailingShape = false } = {}) {
  const globalsBof = biffRecord(0x0809, [
    ...u16(0x0600),
    ...u16(0x0005),
    ...new Array(12).fill(0),
  ])
  const bse1 = oaBsePng(TINY_PNG)
  const bse2 = oaBsePng(TINY_PNG)
  const bstoreBody = [...bse1, ...bse2]
  const bstore = [...oaHeader(0x0f, 2, 0xf001, bstoreBody.length), ...bstoreBody]
  const fdgg = [...oaHeader(0, 0, 0xf006, 16), ...new Array(16).fill(0)]
  const dggBody = [...fdgg, ...bstore]
  const dggContainer = [...oaHeader(0x0f, 0, 0xf000, dggBody.length), ...dggBody]
  const msoDrawingGroup = biffRecord(0x00eb, dggContainer)
  const globalsEof = biffRecord(0x000a, [])

  const sheetName = 'Sheet1'
  const boundSheetPlaceholder = biffRecord(0x0085, [
    ...u32(0),
    0,
    0,
    sheetName.length,
    0,
    ...Array.from(sheetName, (ch) => ch.charCodeAt(0)),
  ])
  const sheetBofOffset =
    globalsBof.length + boundSheetPlaceholder.length + msoDrawingGroup.length + globalsEof.length
  const boundSheet = biffRecord(0x0085, [
    ...u32(sheetBofOffset),
    0,
    0,
    sheetName.length,
    0,
    ...Array.from(sheetName, (ch) => ch.charCodeAt(0)),
  ])

  const sheetBof = biffRecord(0x0809, [
    ...u16(0x0600),
    ...u16(0x0010),
    ...new Array(12).fill(0),
  ])
  const dimensions = biffRecord(0x0200, [...u32(0), ...u32(21), ...u16(0), ...u16(4), ...u16(0)])

  // Column 0 width = 40 chars (280px at MDW=7); Column 1 hidden
  const col0Info = biffRecord(0x007d, [
    ...u16(0),
    ...u16(0),
    ...u16(40 * 256),
    ...u16(15),
    ...u16(0),
    ...u16(0),
  ])
  const col1HiddenInfo = biffRecord(0x007d, [
    ...u16(1),
    ...u16(1),
    ...u16(40 * 256),
    ...u16(15),
    ...u16(1),
    ...u16(0),
  ])

  // Explicit row height = 30pt (40px at 96 DPI); row 5 is hidden
  const rowRecords = []
  for (const r of [1, 2, 3, 5, 10, 11, 12, 13, 14, 15]) {
    const rowFlags = r === 5 ? (0x20 | 0x40) : 0x40
    rowRecords.push(
      ...biffRecord(0x0208, [
        ...u16(r),
        ...u16(0),
        ...u16(1),
        ...u16(30 * 20),
        0,
        0,
        0,
        0,
        rowFlags,
        0,
        ...u16(15),
      ]),
    )
  }

  // Drawing 1 inside MsoDrawing (single-column A, rows 1..3)
  const rootFspgr = [...oaHeader(1, 0, 0xf009, 16), ...new Array(16).fill(0)]
  const rootFsp = [...oaHeader(2, 0, 0xf00a, 8), ...u32(1024), ...u32(5)]
  const rootSpBody = [...rootFspgr, ...rootFsp]
  const rootSp = [...oaHeader(0x0f, 0, 0xf004, rootSpBody.length), ...rootSpBody]
  const sp1 = oaSpContainer(
    1025,
    1,
    { col: 0, dx: 0, row: 1, dy: 0 },
    { col: 0, dx: 1024, row: 3, dy: 256 },
  )
  const spgrBody = [...rootSp, ...sp1]
  const spgr = [...oaHeader(0x0f, 0, 0xf003, spgrBody.length), ...spgrBody]
  const fdg = [...oaHeader(0, 1, 0xf008, 8), ...new Array(8).fill(0)]
  const dgBody = [...fdg, ...spgr]
  const dgContainer = [...oaHeader(0x0f, 0, 0xf002, dgBody.length), ...dgBody]

  const msoDrawing1 = biffRecord(0x00ec, dgContainer)
  const obj1 = buildObjRecord(8, 1)

  // Drawing 2 emitted as Continue (0x003c) immediately after Obj #1 (single-column A, rows 10..15)
  const sp2 = oaSpContainer(
    1026,
    2,
    { col: 0, dx: 512, row: 10, dy: 128 },
    { col: 0, dx: 1024, row: 15, dy: 256 },
  )
  const continueDrawing2 = biffRecord(0x003c, sp2)
  const obj2 = buildObjRecord(8, 2)

  // Shape 3 emitted as Continue (0x003c) after Obj #2 on hidden col 1 / hidden row 5
  const sp3Hidden = oaSpContainer(
    1027,
    null,
    { col: 1, dx: 512, row: 5, dy: 128 },
    { col: 1, dx: 1024, row: 5, dy: 256 },
  )
  const continueDrawing3 = biffRecord(0x003c, sp3Hidden)
  const obj3Shape = buildObjRecord(6, 3)

  // Comment TxO whose text Continue chunk starts with [0x00, 0x41, 0x0d, 0xf0, ...] (looks like fbt=0xF00D, ver=0, len=9 > 8)
  const commentTextBytes = shortText ? [0x41, 0x0d, 0xf0, 0, 0, 0, 0] : [0x41, 0x0d, 0xf0, 0x42, 0x43, 0x44, 0x45, 0x46]
  const expectedCommentText = mixedText ? 'ABC中文' : String.fromCharCode(...commentTextBytes)
  const obj4Comment = buildObjRecord(25, 4)
  const txo = biffRecord(0x01b6, [
    ...new Array(10).fill(0),
    ...u16(expectedCommentText.length),
    ...u16(16),
    ...u16(0),
    ...u16(0),
  ])
  const txoTextContinue = mixedText ? [
    ...biffRecord(0x003c, [0, 65, 66, 67]),
    ...biffRecord(0x003c, [1, ...u16(0x4e2d), ...u16(0x6587)]),
  ] : biffRecord(0x003c, [0x00, ...commentTextBytes])
  const txoRunsContinue = biffRecord(0x003c, new Array(16).fill(0))
  const noteRecord = biffRecord(0x001c, [
    ...u16(0),
    ...u16(0),
    ...u16(2),
    ...u16(4),
    ...u16(1),
    0x00,
    0x75,
  ])
  const sheetEof = biffRecord(0x000a, [])

  // The last bytes of a bitmap and a valid seven-character TxO continuation
  // can look exactly like an OfficeArt container or an empty ClientTextbox.
  const imageTail = oaHeader(15, 0, 0xf004, 0)
  const imageRecords = splitImage ? [
    ...biffRecord(0x007f, [...u16(9), ...u16(1), ...u32(9), 67]),
    ...biffRecord(0x003c, imageTail),
  ] : []
  const workbookStream = Uint8Array.from([
    ...globalsBof,
    ...boundSheet,
    ...msoDrawingGroup,
    ...globalsEof,
    ...sheetBof,
    ...dimensions,
    ...col0Info,
    ...col1HiddenInfo,
    ...rowRecords,
    ...msoDrawing1,
    ...obj1,
    ...imageRecords,
    ...continueDrawing2,
    ...obj2,
    ...continueDrawing3,
    ...obj3Shape,
    ...obj4Comment,
    ...txo,
    ...txoTextContinue,
    ...txoRunsContinue,
    ...(trailingShape ? continueDrawing2 : []),
    ...noteRecord,
    ...sheetEof,
  ])

  const cfb = cfbApi.utils.cfb_new()
  cfbApi.utils.cfb_add(cfb, 'Workbook', workbookStream)
  return {
    xlsBytes: Uint8Array.from(cfbApi.write(cfb, { type: 'array' })),
    expectedCommentText,
  }
}

async function loadXlsxModule(specifier) {
  if (specifier.endsWith('.mjs')) {
    const mod = await import(pathToFileURL(resolve(specifier)).href)
    return mod.default || mod
  }
  return require(resolve(specifier))
}

function assertNoInternalAnchorFields(draw) {
  for (const list of [draw.images, draw.shapes, draw.charts]) {
    for (const item of list || []) {
      if (!item?.anchor) continue
      for (const pt of [item.anchor.from, item.anchor.to]) {
        if (!pt) continue
        assert.equal(Object.prototype.hasOwnProperty.call(pt, '_xlsDx'), false)
        assert.equal(Object.prototype.hasOwnProperty.call(pt, '_xlsDy'), false)
      }
    }
  }
}

function verifyModule(XLSX, label) {
  const { xlsBytes, expectedCommentText } = buildSyntheticBiff8Workbook(XLSX.CFB)

  // 1. With cellStyles + drawings: scaled by actual column width (280px) and row height (40px), hidden => 0
  const wbStyled = XLSX.read(xlsBytes, {
    type: 'array',
    dense: true,
    cellStyles: true,
    drawings: true,
  })
  const wsStyled = wbStyled.Sheets.Sheet1
  assert.ok(wsStyled, `${label}: Sheet1 missing`)
  assert.equal(wsStyled['!drawings']?.images?.length, 2, `${label}: expected 2 images`)
  assert.ok(wsStyled['!drawings']?.shapes?.length >= 1, `${label}: expected hidden shape`)

  const [img1, img2] = wsStyled['!drawings'].images
  assert.match(img1.dataURI, /^data:image\/png;base64,/)
  assert.match(img2.dataURI, /^data:image\/png;base64,/)

  assert.equal(img1.anchor.from.col, 0)
  assert.equal(img1.anchor.from.colOff, 0)
  assert.equal(img1.anchor.to.col, 0)
  assert.equal(img1.anchor.to.colOff, Math.round(280 * 9525))
  assert.equal(img1.anchor.from.row, 1)
  assert.equal(img1.anchor.from.rowOff, 0)
  assert.equal(img1.anchor.to.row, 3)
  assert.equal(img1.anchor.to.rowOff, Math.round(40 * 9525))

  assert.equal(img2.anchor.from.col, 0)
  assert.equal(img2.anchor.from.colOff, Math.round(0.5 * 280 * 9525))
  assert.equal(img2.anchor.to.col, 0)
  assert.equal(img2.anchor.to.colOff, Math.round(280 * 9525))
  assert.equal(img2.anchor.from.row, 10)
  assert.equal(img2.anchor.from.rowOff, Math.round(0.5 * 40 * 9525))
  assert.equal(img2.anchor.to.row, 15)
  assert.equal(img2.anchor.to.rowOff, Math.round(40 * 9525))

  const hiddenShape = wsStyled['!drawings'].shapes.find((s) => s.objectId === 1027)
  assert.ok(hiddenShape, `${label}: hidden shape 1027 missing`)
  assert.equal(hiddenShape.anchor.from.colOff, 0)
  assert.equal(hiddenShape.anchor.to.colOff, 0)
  assert.equal(hiddenShape.anchor.from.rowOff, 0)
  assert.equal(hiddenShape.anchor.to.rowOff, 0)

  assertNoInternalAnchorFields(wsStyled['!drawings'])
  assert.equal(wsStyled['!data']?.[0]?.[0]?.c?.[0]?.t, expectedCommentText)

  // 2. With cellStyles: false + drawings: true -> falls back to default 64px column width
  const wbUnstyled = XLSX.read(xlsBytes, {
    type: 'array',
    dense: true,
    cellStyles: false,
    drawings: true,
  })
  const wsUnstyled = wbUnstyled.Sheets.Sheet1
  assert.equal(wsUnstyled['!drawings']?.images?.length, 2)
  assert.equal(wsUnstyled['!drawings'].images[0].anchor.to.colOff, Math.round(64 * 9525))
  assertNoInternalAnchorFields(wsUnstyled['!drawings'])

  // 3. With drawings: false -> parses cleanly without !drawings and preserves TxO comment
  const wbNoDrawings = XLSX.read(xlsBytes, {
    type: 'array',
    dense: true,
    drawings: false,
  })
  const wsNoDrawings = wbNoDrawings.Sheets.Sheet1
  assert.equal(wsNoDrawings['!drawings'], undefined)
  assert.equal(wsNoDrawings['!data']?.[0]?.[0]?.c?.[0]?.t, expectedCommentText)

  const mixed = buildSyntheticBiff8Workbook(XLSX.CFB, { mixedText: true, trailingShape: true })
  const mixedSheet = XLSX.read(mixed.xlsBytes, { type: 'array', drawings: true }).Sheets.Sheet1
  assert.equal(mixedSheet.A1.c[0].t, mixed.expectedCommentText)
  assert.equal(mixedSheet['!drawings'].images.length, 3)

  for (const drawings of [true, false]) {
    const sample = buildSyntheticBiff8Workbook(XLSX.CFB, { shortText: true, splitImage: true, trailingShape: true })
    const sheet = XLSX.read(sample.xlsBytes, { type: 'array', dense: true, drawings }).Sheets.Sheet1
    assert.equal(sheet['!data'][0][0].c[0].t, sample.expectedCommentText, label + ': short TxO text')
    assert.deepEqual(Array.from(sheet['!objects'][1].ImData.data), [67, 15, 0, 4, 240, 0, 0, 0, 0])
    if (drawings) assert.equal(sheet['!drawings'].images.length, 3, label + ': following shape')
    else assert.equal(sheet['!drawings'], undefined)
  }
}

const targets = process.env.XLSX_TEST_MODULE
  ? [process.env.XLSX_TEST_MODULE]
  : ['./xlsx.js', './xlsx.mjs']

for (const target of targets) {
  const mod = await loadXlsxModule(target)
  verifyModule(mod, target)
}

console.log(`BIFF8 XLS drawing regression passed (${targets.join(', ')})`)
