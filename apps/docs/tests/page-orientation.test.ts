/** Turning the page turns the margins with it, as Word does (values checked against Word's COM). */
import type { SectionSettings } from '@mifolio/docx-engine'
import { expect, it } from 'vitest'
import { turnedPage } from '../src/renderer/page-margins'

const portrait = {
  orientation: 'portrait',
  pageWidth: 11906,
  pageHeight: 16838,
  marginTop: 1200,
  marginBottom: 1400,
  marginLeft: 1600,
  marginRight: 1800,
} as SectionSettings

it('portrait to landscape and back', () => {
  const landscape = turnedPage(portrait, 'landscape')
  expect(landscape).toMatchObject({
    pageWidth: 16838,
    pageHeight: 11906,
    marginTop: 1600,
    marginBottom: 1800,
    marginLeft: 1400,
    marginRight: 1200,
  })
  expect(turnedPage(landscape, 'portrait')).toMatchObject(portrait)
  expect(turnedPage(portrait, 'portrait')).toBe(portrait)
})

it('keeps the gutter on the binding side', () => {
  const bound = turnedPage({ ...portrait, gutter: 100, marginLeft: 1700 }, 'landscape')
  expect(bound).toMatchObject({ marginTop: 1600, marginLeft: 1500, marginRight: 1200 })
})
