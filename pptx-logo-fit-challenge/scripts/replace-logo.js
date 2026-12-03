'use strict'

/**
 * Usage:
 *   node scripts/replace-logo.js --logo path/to/logo.png
 *   npm run replace -- --logo assets/logos/square.png
 *
 * Produces:
 *   output/branded_square.pptx
 *   output/branded_h_rectangle.pptx
 *   output/branded_v_rectangle.pptx
 */

const fs = require('fs')
const path = require('path')
const JSZip = require('jszip')

const ROOT = path.join(__dirname, '..')
const TEMPLATE_PATH = path.join(ROOT, 'assets', 'template', 'test_pptx_file.pptx')
const OUTPUT_DIR = path.join(ROOT, 'output')
const SLIDE1 = 'ppt/slides/slide1.xml'
const SLIDE1_RELS = 'ppt/slides/_rels/slide1.xml.rels'
const UNIFIED_LOGO_MARKER = 'd.unifiedLogo'

const VARIANTS = [
  { key: 'square', logoFile: 'square.png' },
  { key: 'h_rectangle', logoFile: 'h_rectangle.png' },
  { key: 'v_rectangle', logoFile: 'v_rectangle.png' }
]

function parseArgs(argv) {
  const args = { logo: null, useReferenceLogos: false }
  for (let i = 2; i < argv.length; i++) {
    if (argv[i] === '--logo' && argv[i + 1]) {
      args.logo = path.resolve(argv[++i])
    }
    if (argv[i] === '--use-reference-logos') {
      args.useReferenceLogos = true
    }
  }
  return args
}

function escapeRegex(value) {
  return String(value).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

function readRelationshipTarget(relsXml, relationshipId) {
  const idFirst = new RegExp(
    `<Relationship[^>]*\\bId=["']${escapeRegex(relationshipId)}["'][^>]*\\bTarget=["']([^"']+)["']`,
    'i'
  ).exec(relsXml)
  if (idFirst?.[1]) return idFirst[1]

  const targetFirst = new RegExp(
    `<Relationship[^>]*\\bTarget=["']([^"']+)["'][^>]*\\bId=["']${escapeRegex(relationshipId)}["']`,
    'i'
  ).exec(relsXml)
  return targetFirst?.[1] || null
}

function resolveMediaPath(relTarget) {
  return path.posix.normalize(path.posix.join('ppt/slides', relTarget))
}

function findLogoPicXml(slideXml) {
  const blocks = slideXml.match(/<p:pic[\s>][\s\S]*?<\/p:pic>/g) || []
  return blocks.find((block) => block.includes(UNIFIED_LOGO_MARKER)) || null
}

function readPngDimensions(pngBuffer) {
  const signature = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
  if (
    pngBuffer.length < 24 ||
    !pngBuffer.subarray(0, 8).equals(signature) ||
    pngBuffer.toString('ascii', 12, 16) !== 'IHDR'
  ) {
    throw new Error('Logo must be a valid PNG with an IHDR header')
  }

  const width = pngBuffer.readUInt32BE(16)
  const height = pngBuffer.readUInt32BE(20)
  if (width === 0 || height === 0) {
    throw new Error('Logo PNG has invalid dimensions')
  }

  return { width, height }
}

function readXmlAttribute(element, name) {
  const match = new RegExp(`\\b${name}=["']([^"']+)["']`).exec(element)
  if (!match) {
    throw new Error(`Missing "${name}" attribute in picture transform`)
  }

  const value = Number(match[1])
  if (!Number.isFinite(value)) {
    throw new Error(`Invalid "${name}" attribute in picture transform`)
  }
  return value
}

function setXmlAttribute(element, name, value) {
  const attribute = new RegExp(`(\\b${name}=["'])([^"']+)(["'])`)
  if (!attribute.test(element)) {
    throw new Error(`Missing "${name}" attribute in picture transform`)
  }
  return element.replace(attribute, `$1${value}$3`)
}

function fitLogoPicXml(picXml, imageWidth, imageHeight) {
  const xfrmMatch = /<a:xfrm\b[^>]*>[\s\S]*?<\/a:xfrm>/.exec(picXml)
  if (!xfrmMatch) {
    throw new Error('Logo picture is missing its <a:xfrm> transform')
  }

  const offMatch = /<a:off\b[^>]*\/>/.exec(xfrmMatch[0])
  const extMatch = /<a:ext\b[^>]*\/>/.exec(xfrmMatch[0])
  if (!offMatch || !extMatch) {
    throw new Error('Logo picture transform is missing <a:off> or <a:ext>')
  }

  const frameX = readXmlAttribute(offMatch[0], 'x')
  const frameY = readXmlAttribute(offMatch[0], 'y')
  const frameWidth = readXmlAttribute(extMatch[0], 'cx')
  const frameHeight = readXmlAttribute(extMatch[0], 'cy')
  if (frameWidth <= 0 || frameHeight <= 0) {
    throw new Error('Logo picture frame has invalid dimensions')
  }

  const scale = Math.min(frameWidth / imageWidth, frameHeight / imageHeight)
  const fittedWidth = Math.round(imageWidth * scale)
  const fittedHeight = Math.round(imageHeight * scale)
  const fittedX = Math.round(frameX + (frameWidth - fittedWidth) / 2)
  const fittedY = Math.round(frameY + (frameHeight - fittedHeight) / 2)

  const newOff = setXmlAttribute(
    setXmlAttribute(offMatch[0], 'x', fittedX),
    'y',
    fittedY
  )
  const newExt = setXmlAttribute(
    setXmlAttribute(extMatch[0], 'cx', fittedWidth),
    'cy',
    fittedHeight
  )
  const newXfrm = xfrmMatch[0]
    .replace(offMatch[0], newOff)
    .replace(extMatch[0], newExt)

  return picXml.replace(xfrmMatch[0], newXfrm)
}

async function replaceLogo({ templateBuffer, logoBuffer, outputPath }) {
  const zip = await JSZip.loadAsync(templateBuffer)
  const slideEntry = zip.file(SLIDE1)
  const relsEntry = zip.file(SLIDE1_RELS)
  if (!slideEntry || !relsEntry) {
    throw new Error('Template is missing slide1 or its relationships')
  }

  const slideXml = await slideEntry.async('string')
  const relsXml = await relsEntry.async('string')
  const picXml = findLogoPicXml(slideXml)
  if (!picXml) {
    throw new Error(`No <p:pic> with marker "${UNIFIED_LOGO_MARKER}" found in slide1`)
  }

  const { width, height } = readPngDimensions(logoBuffer)
  const fittedPicXml = fitLogoPicXml(picXml, width, height)
  zip.file(SLIDE1, slideXml.replace(picXml, fittedPicXml))

  const embedMatch = picXml.match(/r:embed=["']([^"']+)["']/)
  if (!embedMatch) {
    throw new Error('Logo picture has no r:embed relationship')
  }

  const relTarget = readRelationshipTarget(relsXml, embedMatch[1])
  if (!relTarget) {
    throw new Error(`Relationship ${embedMatch[1]} not found in slide1.rels`)
  }

  const mediaPath = resolveMediaPath(relTarget)
  zip.file(mediaPath, logoBuffer)

  const outBuffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
  fs.mkdirSync(path.dirname(outputPath), { recursive: true })
  fs.writeFileSync(outputPath, outBuffer)
}

async function main() {
  const args = parseArgs(process.argv)

  if (!fs.existsSync(TEMPLATE_PATH)) {
    console.error(`Missing template. Run: npm run setup`)
    console.error(`Expected: ${TEMPLATE_PATH}`)
    process.exit(1)
  }

  const templateBuffer = fs.readFileSync(TEMPLATE_PATH)

  for (const variant of VARIANTS) {
    const logoPath = args.useReferenceLogos || !args.logo
      ? path.join(ROOT, 'assets', 'logos', variant.logoFile)
      : args.logo

    if (!fs.existsSync(logoPath)) {
      console.error(`Logo not found: ${logoPath}`)
      process.exit(1)
    }

    const logoBuffer = fs.readFileSync(logoPath)
    const outputPath = path.join(OUTPUT_DIR, `branded_${variant.key}.pptx`)

    await replaceLogo({ templateBuffer, logoBuffer, outputPath })
    console.log(`Wrote ${outputPath} (logo: ${path.basename(logoPath)})`)
  }

  console.log('\nThe three logos were fitted within their original frames without changing their proportions.')
}

main().catch((err) => {
  console.error(err.message)
  process.exit(1)
})
