#!/usr/bin/env node
// Diff-based English-only guard for code comments: blocks newly added Chinese
// text in code comments while allowing Chinese prose in documentation files
// (README.md, AGENTS.md, docs/architecture/, docs/requirements/, etc.) and
// leaving pre-existing legacy comments untouched.
//
// Functional CJK string literals remain allowed (i18n resources, test fixture
// text, zh-UI matchers).
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { spawnSync } from 'node:child_process'

const HAN = /[\u3400-\u9fff]/
const CODE_RE = /\.(ts|tsx|mjs|cjs|js|rs)$/
const HASH_CODE_RE = /\.(py|sh)$/
const REGEX_PREV_KEYWORDS = new Set([
  'return',
  'case',
  'throw',
  'typeof',
  'void',
  'delete',
  'in',
  'of',
  'else',
  'do',
  'yield',
  'await',
  'new',
  'instanceof',
])
const REGEX_PREV_CHARS = new Set([
  '',
  '=',
  '(',
  '[',
  '{',
  ',',
  ';',
  ':',
  '!',
  '?',
  '&',
  '|',
  '~',
  '^',
  '+',
  '-',
  '*',
  '%',
  '>',
])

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

function git(commandArgs, { allowFailure = false } = {}) {
  const result = spawnSync('git', ['-c', 'core.quotepath=false', ...commandArgs], {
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

const root = git(['rev-parse', '--show-toplevel']).stdout.trim()
const violations = new Map()

function isCheckedCodeFile(file) {
  return CODE_RE.test(file) || HASH_CODE_RE.test(file)
}

function addCommentSpan(map, lineNum, text) {
  if (!text) return
  let arr = map.get(lineNum)
  if (!arr) {
    arr = []
    map.set(lineNum, arr)
  }
  arr.push(text)
}

function scanHashComments(source) {
  const map = new Map()
  let lineNum = 1
  let quote = null // "'", '"', "'''", '"""'
  for (let i = 0; i < source.length; i++) {
    const ch = source[i]
    if (ch === '\n') {
      lineNum++
      if (quote === "'" || quote === '"') quote = null
      continue
    }
    if (quote) {
      if (ch === '\\' && quote.length === 1) {
        i++
      } else if (quote.length === 3 && source.slice(i, i + 3) === quote) {
        quote = null
        i += 2
      } else if (quote.length === 1 && ch === quote) {
        quote = null
      }
      continue
    }
    if (ch === "'" || ch === '"') {
      if (source.slice(i, i + 3) === ch + ch + ch) {
        quote = ch + ch + ch
        i += 2
      } else {
        quote = ch
      }
    } else if (ch === '#') {
      const nl = source.indexOf('\n', i)
      const end = nl === -1 ? source.length : nl
      addCommentSpan(map, lineNum, source.slice(i + 1, end))
      i = end - 1
    }
  }
  return map
}

function scanCStyleComments(source, isRust) {
  const map = new Map()
  let lineNum = 1
  let blockDepth = 0
  let blockBuf = ''
  let quote = null // "'" or '"'
  let inRegex = false
  let inRegexClass = false
  const templateBraceStack = []
  let prevToken = ''
  let prevIsWord = false

  function flushBlockLine() {
    if (blockBuf) {
      addCommentSpan(map, lineNum, blockBuf)
      blockBuf = ''
    }
  }

  for (let i = 0; i < source.length; i++) {
    const ch = source[i]
    const next = source[i + 1]

    if (blockDepth > 0) {
      if (ch === '\n') {
        flushBlockLine()
        lineNum++
      } else if (isRust && ch === '/' && next === '*') {
        blockDepth++
        i++
      } else if (ch === '*' && next === '/') {
        blockDepth--
        i++
        if (blockDepth === 0) flushBlockLine()
      } else {
        blockBuf += ch
      }
      continue
    }

    if (inRegex) {
      if (ch === '\n') {
        inRegex = false
        inRegexClass = false
        lineNum++
      } else if (ch === '\\') {
        if (next === '\n') {
          inRegex = false
          inRegexClass = false
        } else {
          i++
        }
      } else if (ch === '[') {
        inRegexClass = true
      } else if (ch === ']') {
        inRegexClass = false
      } else if (ch === '/' && !inRegexClass) {
        inRegex = false
        prevToken = '/'
        prevIsWord = false
      }
      continue
    }

    if (quote) {
      if (ch === '\n') {
        lineNum++
        quote = null
      } else if (ch === '\\') {
        i++
        if (source[i] === '\n') lineNum++
      } else if (ch === quote) {
        quote = null
        prevToken = '"'
        prevIsWord = false
      }
      continue
    }

    // Inside a template literal body (not inside ${...})
    const inTemplateBody =
      templateBraceStack.length > 0 && templateBraceStack[templateBraceStack.length - 1] === -1
    if (inTemplateBody) {
      if (ch === '\n') {
        lineNum++
      } else if (ch === '\\') {
        i++
        if (source[i] === '\n') lineNum++
      } else if (ch === '`') {
        templateBraceStack.pop()
        prevToken = '`'
        prevIsWord = false
      } else if (ch === '$' && next === '{') {
        templateBraceStack[templateBraceStack.length - 1] = 0
        prevToken = '{'
        prevIsWord = false
        i++
      }
      continue
    }

    if (ch === '\n') {
      lineNum++
      continue
    }
    if (ch === ' ' || ch === '\t' || ch === '\r') continue

    // Comments
    if (ch === '/' && next === '/') {
      const nl = source.indexOf('\n', i)
      const end = nl === -1 ? source.length : nl
      addCommentSpan(map, lineNum, source.slice(i + 2, end))
      i = end - 1
      continue
    }
    if (ch === '/' && next === '*') {
      blockDepth = 1
      blockBuf = ''
      i++
      continue
    }

    // Strings & template literals
    if (ch === '"') {
      quote = '"'
      continue
    }
    if (ch === "'") {
      if (isRust) {
        // Distinguish Rust char literal ('a', '\n') from lifetime ('a, 'static)
        if (next === '\\') {
          const endIdx = source.indexOf("'", i + 2)
          if (endIdx !== -1 && endIdx - i <= 8) {
            i = endIdx
            prevToken = '"'
            prevIsWord = false
            continue
          }
        } else if (source[i + 2] === "'") {
          i += 2
          prevToken = '"'
          prevIsWord = false
          continue
        }
        prevToken = "'"
        prevIsWord = false
        continue
      }
      quote = "'"
      continue
    }
    if (!isRust && ch === '`') {
      templateBraceStack.push(-1)
      continue
    }

    // Regex literal heuristic (JS/TS only)
    if (!isRust && ch === '/') {
      const canStartRegex = prevIsWord
        ? REGEX_PREV_KEYWORDS.has(prevToken)
        : REGEX_PREV_CHARS.has(prevToken)
      if (canStartRegex) {
        inRegex = true
        inRegexClass = false
        continue
      }
    }

    // Track template expression braces
    if (templateBraceStack.length > 0 && templateBraceStack[templateBraceStack.length - 1] >= 0) {
      if (ch === '{') {
        templateBraceStack[templateBraceStack.length - 1]++
      } else if (ch === '}') {
        if (templateBraceStack[templateBraceStack.length - 1] === 0) {
          templateBraceStack[templateBraceStack.length - 1] = -1
          continue
        }
        templateBraceStack[templateBraceStack.length - 1]--
      }
    }

    // Track previous significant token for regex disambiguation
    if (/[A-Za-z0-9_$]/.test(ch)) {
      let end = i + 1
      while (end < source.length && /[A-Za-z0-9_$]/.test(source[end])) end++
      prevToken = source.slice(i, end)
      prevIsWord = true
      i = end - 1
    } else {
      prevToken = ch
      prevIsWord = false
    }
  }

  flushBlockLine()
  return map
}

function scanCommentsByLine(file, source) {
  if (HASH_CODE_RE.test(file)) return scanHashComments(source)
  return scanCStyleComments(source, file.endsWith('.rs'))
}

function checkFileAddedLines(file, source, addedLineSet) {
  if (!isCheckedCodeFile(file) || source == null) return
  const normalized = source.replace(/\r\n/g, '\n')
  const rawLines = normalized.split('\n')
  const commentsByLine = scanCommentsByLine(file, normalized)
  const targetLines = addedLineSet ?? [...commentsByLine.keys()]
  for (const lineNum of targetLines) {
    const spans = commentsByLine.get(lineNum)
    if (!spans) continue
    const rawLine = rawLines[lineNum - 1] ?? ''
    if (rawLine.includes('lang-switcher')) continue
    if (spans.some((s) => HAN.test(s))) {
      violations.set(`${file}:${lineNum}`, rawLine.trim())
    }
  }
}

function parseAddedLinesFromDiff(diffOutput) {
  const byFile = new Map()
  let currentFile = null
  let currentLine = 0
  for (const rawLine of diffOutput.split(/\r?\n/)) {
    if (rawLine.startsWith('diff --git ')) {
      currentFile = null
      continue
    }
    if (rawLine.startsWith('+++ b/')) {
      currentFile = rawLine.slice(6).replace(/\t$/, '')
      continue
    }
    if (rawLine.startsWith('@@ ')) {
      const m = rawLine.match(/\+(\d+)/)
      currentLine = m ? Number(m[1]) : 0
      continue
    }
    if (!currentFile || !isCheckedCodeFile(currentFile)) continue
    if (rawLine.startsWith('+') && !rawLine.startsWith('+++')) {
      let set = byFile.get(currentFile)
      if (!set) {
        set = new Set()
        byFile.set(currentFile, set)
      }
      set.add(currentLine)
      currentLine++
    } else if (!rawLine.startsWith('-')) {
      currentLine++
    }
  }
  return byFile
}

function readGitBlob(spec) {
  const res = git(['show', spec], { allowFailure: true })
  return res.status === 0 ? res.stdout : null
}

function readDiskFile(file) {
  const fullPath = join(root, file)
  return existsSync(fullPath) ? readFileSync(fullPath, 'utf8') : null
}

// 1. Check committed diff against --base when provided.
if (baseRef) {
  const verify = git(['rev-parse', '--verify', `${baseRef}^{commit}`], { allowFailure: true })
  if (verify.status === 0) {
    const baseAdded = parseAddedLinesFromDiff(git(['diff', '-U0', `${baseRef}...HEAD`]).stdout)
    for (const [file, lines] of baseAdded) {
      checkFileAddedLines(file, readGitBlob(`HEAD:${file}`), lines)
    }
  }
}

// 2. Check staged changes against index blobs.
const stagedAdded = parseAddedLinesFromDiff(git(['diff', '-U0', '--cached']).stdout)
for (const [file, lines] of stagedAdded) {
  checkFileAddedLines(file, readGitBlob(`:${file}`), lines)
}

// 3. Check unstaged changes against working tree files.
const unstagedAdded = parseAddedLinesFromDiff(git(['diff', '-U0']).stdout)
for (const [file, lines] of unstagedAdded) {
  checkFileAddedLines(file, readDiskFile(file), lines)
}

// 4. Check newly created untracked code files.
const untracked = git(['ls-files', '--others', '--exclude-standard', '-z']).stdout
for (const file of untracked.split('\0')) {
  if (!file || !isCheckedCodeFile(file)) continue
  checkFileAddedLines(file, readDiskFile(file), null)
}

if (violations.size > 0) {
  const formatted = [...violations.entries()]
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([loc, text]) => `  ${loc}: ${text}`)
  console.error(
    `Chinese text found in newly added code comments:\n${formatted.join('\n')}\n` +
      'Code comments must be English-only. Move CJK text into string literals or rewrite the comment in English.',
  )
  process.exit(1)
}
console.log('check-english-comments: OK')
