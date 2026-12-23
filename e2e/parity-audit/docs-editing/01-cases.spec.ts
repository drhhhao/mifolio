import { test } from '@playwright/test'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { closeAndSaveVideo } from '../../helpers'
import { launchDocs, runCase, writeJson, type Case } from './harness'

const ALL: Case[] = JSON.parse(readFileSync(join(__dirname, 'cases.json'), 'utf8'))
const ONLY = process.env.PA_ONLY ? new RegExp(process.env.PA_ONLY) : null
const GROUPS = ['nav', 'click', 'del', 'undo', 'char', 'para', 'ins', 'enter', 'auto', 'clip']

for (const group of GROUPS) {
  test(`docs-editing cases: ${group}`, async () => {
    const cases = ALL.filter((c) => c.group === group && (!ONLY || ONLY.test(c.id)))
    test.skip(cases.length === 0)
    test.setTimeout(60_000 + cases.length * 8_000)
    const { launched, ed } = await launchDocs(group)
    const results: Record<string, unknown> = {}
    try {
      for (const c of cases) {
        try {
          results[c.id] = await runCase(ed, c)
        } catch (err) {
          results[c.id] = { error: String(err).slice(0, 300) }
        }
      }
    } finally {
      writeJson(`mifolio-${group}${ONLY ? '-partial' : ''}.json`, results)
      await closeAndSaveVideo(launched, `pa-docs-editing-${group}`)
    }
  })
}
