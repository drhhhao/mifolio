// Rejects new raw colors in renderer CSS and packages/ui CSS: UI chrome must
// go through the design tokens in packages/ui/src/tokens.css (see CLAUDE.md).
// Raw values are allowed only inside custom-property declarations (token or
// accent definitions). Also enforces 100% custom-property key parity across
// :root, [data-theme='dark'], and @media (prefers-color-scheme: dark) in
// packages/ui/src/tokens.css.
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { spawnSync } from 'node:child_process'

const args = process.argv.slice(2)
let baseRef = process.env.FORMAT_BASE_REF || ''
if (args[0] === '--base') {
  args.shift()
  baseRef = args.shift() || ''
}
if (/^0+$/.test(baseRef)) baseRef = ''
if (args.length > 0) {
  console.error(`Unexpected argument: ${args[0]}`)
  process.exit(2)
}

const CSS_SCOPE = /^(?:apps\/[^/]+\/src\/renderer\/|packages\/ui\/src\/).+\.css$/
const RAW_COLOR = /#[0-9a-fA-F]{3,8}\b|\b(?:rgb|rgba|hsl|hsla)\(/
const TOKEN_DEF = /^\s*--[\w-]+\s*:/
const COMMENT_LINE = /^\s*(\/\*|\*)/

function git(commandArgs, { allowFailure = false } = {}) {
  const result = spawnSync('git', commandArgs, {
    encoding: 'utf8',
    maxBuffer: 256 * 1024 * 1024,
    stdio: ['ignore', 'pipe', 'inherit'],
  })
  if (result.error) {
    console.error(`git ${commandArgs[0]} failed: ${result.error.message}`)
    process.exit(1)
  }
  if (result.status !== 0 && !allowFailure) process.exit(result.status ?? 1)
  return result
}

const repoRoot = git(['rev-parse', '--show-toplevel']).stdout.trim()
const violations = new Map()
const fileLineAllowedCache = new Map()

function flag(file, line, text) {
  violations.set(`${file}:${line}`, text.trim())
}

// Computes which 1-based lines in a CSS file contain only comments and/or
// custom-property declarations (including multi-line declarations wrapped by
// Prettier). Lines with any non-custom-property code containing a raw color
// are not marked allowed.
function getAllowedRawColorLines(file) {
  if (fileLineAllowedCache.has(file)) return fileLineAllowedCache.get(file)
  const fullPath = join(repoRoot, file)
  if (!existsSync(fullPath)) {
    fileLineAllowedCache.set(file, null)
    return null
  }
  const source = readFileSync(fullPath, 'utf8')
  const lines = source.split('\n')
  const allowed = new Set()
  let inComment = false
  let inCustomProp = false

  for (let i = 0; i < lines.length; i++) {
    const rawLine = lines[i]
    let stripped = ''
    let j = 0
    while (j < rawLine.length) {
      if (inComment) {
        const end = rawLine.indexOf('*/', j)
        if (end === -1) {
          j = rawLine.length
        } else {
          inComment = false
          j = end + 2
        }
      } else {
        const start = rawLine.indexOf('/*', j)
        if (start === -1) {
          stripped += rawLine.slice(j)
          j = rawLine.length
        } else {
          stripped += rawLine.slice(j, start)
          inComment = true
          j = start + 2
        }
      }
    }

    // Evaluate each ';'-delimited fragment on the line so a single line like
    // `--a: #fff; color: #000;` still catches `color: #000`.
    let hasDisallowedColor = false
    const fragments = stripped.split(';')
    for (let f = 0; f < fragments.length; f++) {
      const frag = fragments[f]
      const isLast = f === fragments.length - 1
      if (!inCustomProp && TOKEN_DEF.test(frag)) {
        inCustomProp = true
      }
      if (!inCustomProp && RAW_COLOR.test(frag)) {
        hasDisallowedColor = true
      }
      if (inCustomProp && (!isLast || frag.includes('}'))) {
        inCustomProp = false
      }
    }

    if (!hasDisallowedColor) allowed.add(i + 1)
  }

  fileLineAllowedCache.set(file, allowed)
  return allowed
}

function checkLine(file, line, text) {
  if (!RAW_COLOR.test(text)) return
  const allowedLines = getAllowedRawColorLines(file)
  if (allowedLines) {
    if (allowedLines.has(line)) return
    flag(file, line, text)
    return
  }
  if (TOKEN_DEF.test(text) || COMMENT_LINE.test(text)) return
  flag(file, line, text)
}

function scanDiff(diffArgs) {
  const out = git(['diff', '-U0', ...diffArgs, '--', '*.css']).stdout
  let file = null
  let newLine = 0
  for (const line of out.split('\n')) {
    if (line.startsWith('+++ b/')) {
      const path = line.slice(6)
      file = CSS_SCOPE.test(path) ? path : null
    } else if (line.startsWith('@@')) {
      const m = /\+(\d+)/.exec(line)
      newLine = m ? Number(m[1]) : 0
    } else if (file && line.startsWith('+')) {
      checkLine(file, newLine, line.slice(1))
      newLine++
    }
  }
}

// Extracts top-level blocks after stripping CSS comments so we can check key
// parity across :root, [data-theme='dark'], and @media (prefers-color-scheme: dark).
function stripCssComments(css) {
  return css.replace(/\/\*[\s\S]*?\*\//g, '')
}

function extractCustomProps(blockBody) {
  const props = new Set()
  const re = /(?:^|[;{\s])(--[\w-]+)\s*:/g
  let match
  while ((match = re.exec(blockBody)) !== null) {
    props.add(match[1])
  }
  return props
}

function findBlockBody(css, headerPattern) {
  const match = headerPattern.exec(css)
  if (!match) return null
  let idx = match.index + match[0].length
  let depth = 1
  const start = idx
  while (idx < css.length && depth > 0) {
    if (css[idx] === '{') depth++
    else if (css[idx] === '}') depth--
    idx++
  }
  return depth === 0 ? css.slice(start, idx - 1) : null
}

function verifyTokensParity() {
  const relPath = 'packages/ui/src/tokens.css'
  const fullPath = join(repoRoot, relPath)
  if (!existsSync(fullPath)) return [`Missing ${relPath}`]

  const cleaned = stripCssComments(readFileSync(fullPath, 'utf8'))
  const rootBody = findBlockBody(cleaned, /(?:^|\n)\s*:root\s*\{/)
  const darkBody = findBlockBody(cleaned, /(?:^|\n)\s*\[data-theme=['"]dark['"]\]\s*\{/)
  const mediaBody = findBlockBody(
    cleaned,
    /@media\s*\(\s*prefers-color-scheme\s*:\s*dark\s*\)\s*\{/,
  )

  const errors = []
  if (!rootBody) errors.push(`${relPath}: missing :root block`)
  if (!darkBody) errors.push(`${relPath}: missing [data-theme='dark'] block`)
  if (!mediaBody) errors.push(`${relPath}: missing @media (prefers-color-scheme: dark) block`)
  if (errors.length > 0) return errors

  const rootKeys = extractCustomProps(rootBody)
  const darkKeys = extractCustomProps(darkBody)
  const mediaKeys = extractCustomProps(mediaBody)

  const compare = (labelA, setA, labelB, setB) => {
    const missingInB = [...setA].filter((k) => !setB.has(k)).sort()
    const extraInB = [...setB].filter((k) => !setA.has(k)).sort()
    if (missingInB.length > 0) {
      errors.push(`${relPath}: keys in ${labelA} missing from ${labelB}: ${missingInB.join(', ')}`)
    }
    if (extraInB.length > 0) {
      errors.push(`${relPath}: keys in ${labelB} missing from ${labelA}: ${extraInB.join(', ')}`)
    }
  }

  compare(':root', rootKeys, "[data-theme='dark']", darkKeys)
  compare(':root', rootKeys, '@media (prefers-color-scheme: dark)', mediaKeys)
  return errors
}

if (baseRef) {
  const verification = git(['rev-parse', '--verify', `${baseRef}^{commit}`], {
    allowFailure: true,
  })
  if (verification.status === 0) scanDiff([`${baseRef}...HEAD`])
  else
    console.warn(
      `Theme-color base ${baseRef} is not available in this checkout; ` +
        'checking working-tree changes only.',
    )
}
scanDiff([])
scanDiff(['--cached'])

for (const file of git(['ls-files', '--others', '--exclude-standard']).stdout.split('\n')) {
  if (!CSS_SCOPE.test(file) || !existsSync(join(repoRoot, file))) continue
  readFileSync(join(repoRoot, file), 'utf8')
    .split('\n')
    .forEach((text, i) => checkLine(file, i + 1, text))
}

// Always scan all packages/ui/src/*.css files in full so shared components
// never accumulate raw colors outside custom-property definitions.
const uiSrcDir = join(repoRoot, 'packages', 'ui', 'src')
if (existsSync(uiSrcDir)) {
  for (const entry of readdirSync(uiSrcDir)) {
    if (!entry.endsWith('.css')) continue
    const rel = `packages/ui/src/${entry}`
    readFileSync(join(uiSrcDir, entry), 'utf8')
      .split('\n')
      .forEach((text, i) => checkLine(rel, i + 1, text))
  }
}

const parityErrors = verifyTokensParity()

if (violations.size === 0 && parityErrors.length === 0) {
  console.log('No new raw colors in renderer/UI CSS; tokens.css parity OK.')
  process.exit(0)
}

if (violations.size > 0) {
  console.error(
    'New raw colors in renderer/UI CSS. UI chrome must use the design tokens from\n' +
      'packages/ui/src/tokens.css (raw values are only allowed when defining a\n' +
      'custom property). See the theming rules in CLAUDE.md.\n',
  )
  for (const [where, text] of violations) console.error(`  ${where}  ${text}`)
}

if (parityErrors.length > 0) {
  console.error('\nToken parity check failed in packages/ui/src/tokens.css:')
  for (const err of parityErrors) console.error(`  ${err}`)
}

process.exit(1)
