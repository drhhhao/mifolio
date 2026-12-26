import { statSync } from 'node:fs'
import { join } from 'node:path'
import { spawnSync } from 'node:child_process'

const LINTABLE_EXT = /\.(?:[cm]?js|tsx?)$/i
const MAX_ARG_CHARS = 24000

const args = process.argv.slice(2)
let fix = false
let baseRef = process.env.LINT_BASE_REF || ''
let baseFromArg = false

while (args.length > 0) {
  const arg = args.shift()
  if (arg === '--fix') {
    fix = true
  } else if (arg === '--base') {
    baseRef = args.shift() || ''
    baseFromArg = true
  } else {
    console.error(`Unexpected argument: ${arg}`)
    console.error('Usage: node tools/lint-changed.mjs [--fix] [--base <git-ref>]')
    process.exit(2)
  }
}

// The all-zero id means "no previous commit" (the first push of a branch or
// repo); there is nothing to diff against, so only working-tree changes are checked.
if (/^0+$/.test(baseRef)) baseRef = ''

function git(commandArgs, { allowFailure = false } = {}) {
  const result = spawnSync('git', commandArgs, {
    encoding: 'buffer',
    stdio: ['ignore', 'pipe', 'inherit'],
  })
  if (result.status !== 0 && !allowFailure) {
    process.exit(result.status ?? 1)
  }
  return result
}

const repoRoot = git(['rev-parse', '--show-toplevel']).stdout.toString().trim()
const files = new Set()

function addNullSeparated(output) {
  for (const file of output.toString().split('\0')) {
    if (!file || !LINTABLE_EXT.test(file)) continue
    const stat = statSync(join(repoRoot, file), { throwIfNoEntry: false })
    if (stat && stat.isFile()) files.add(file)
  }
}

if (baseRef) {
  const verification = git(['rev-parse', '--verify', `${baseRef}^{commit}`], {
    allowFailure: true,
  })
  if (verification.status !== 0) {
    // An explicit --base must resolve; a CI-provided ref may legitimately be
    // gone (force-pushed/rewritten history), where no diff base exists and
    // only working-tree changes can be checked.
    if (baseFromArg) {
      console.error(`Lint base is not a commit available in this checkout: ${baseRef}`)
      process.exit(2)
    }
    console.warn(
      `Lint base ${baseRef} is not available in this checkout (rewritten history?); ` +
        'checking working-tree changes only.',
    )
  } else {
    addNullSeparated(
      git(['diff', '--name-only', '--diff-filter=ACMRT', '-z', `${baseRef}...HEAD`]).stdout,
    )
  }
}

addNullSeparated(git(['diff', '--name-only', '--diff-filter=ACMRT', '-z']).stdout)
addNullSeparated(git(['diff', '--cached', '--name-only', '--diff-filter=ACMRT', '-z']).stdout)
addNullSeparated(git(['ls-files', '--others', '--exclude-standard', '-z']).stdout)

const changedFiles = [...files].sort()
if (changedFiles.length === 0) {
  console.log('No changed files to lint.')
  process.exit(0)
}

// Split very large file lists into batches so Windows CreateProcess stays well
// below its 32 KB command-line length limit.
const batches = []
let batch = []
let batchChars = 0
for (const file of changedFiles) {
  if (batch.length > 0 && batchChars + file.length + 1 > MAX_ARG_CHARS) {
    batches.push(batch)
    batch = []
    batchChars = 0
  }
  batch.push(file)
  batchChars += file.length + 1
}
if (batch.length > 0) batches.push(batch)

const eslintEntry = join(repoRoot, 'node_modules', 'eslint', 'bin', 'eslint.js')
const baseFlags = ['--no-warn-ignored']
if (fix) baseFlags.push('--fix')

let exitCode = 0
for (const chunk of batches) {
  const result = spawnSync(process.execPath, [eslintEntry, ...baseFlags, '--', ...chunk], {
    cwd: repoRoot,
    stdio: 'inherit',
  })
  if (result.error) {
    console.error(`Unable to run ESLint: ${result.error.message}`)
    process.exit(1)
  }
  if ((result.status ?? 1) !== 0) {
    exitCode = result.status ?? 1
  }
}

process.exit(exitCode)
