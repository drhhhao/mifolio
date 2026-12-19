/**
 * Offline English WordNet thesaurus lookup for Docs (Tools > Thesaurus / Shift+F7).
 * Reads the bundled WordNet synonym sets locally with lazy loading (zero startup cost).
 * WordNet 3.0 Copyright 2006 by Princeton University; see LICENSE-WORDNET.txt.
 */

export type PartOfSpeech = 'n' | 'v' | 'a' | 'r'

export interface ThesaurusSense {
  pos: PartOfSpeech
  /** Synonym words in this sense, excluding the looked-up lemma */
  words: string[]
}

export interface ThesaurusGroup {
  pos: PartOfSpeech
  /** Ordered senses belonging to this part of speech */
  senses: string[][]
}

export interface Thesaurus {
  sets: Array<{ pos: PartOfSpeech; words: string[] }>
  byWord: Map<string, number[]>
}

const POS_ORDER: readonly PartOfSpeech[] = ['n', 'v', 'a', 'r']

/** Parses one synset per line: `<pos> <word1>,<word2>,...`; `#` lines are comments */
export function parseThesaurus(text: string): Thesaurus {
  const sets: Thesaurus['sets'] = []
  const byWord = new Map<string, number[]>()
  for (const rawLine of text.split('\n')) {
    const line = rawLine.endsWith('\r') ? rawLine.slice(0, -1) : rawLine
    if (!line || line.startsWith('#')) continue
    const pos = line[0] as PartOfSpeech
    const words = line.slice(2).split(',')
    const at = sets.push({ pos, words }) - 1
    for (const word of words) {
      const list = byWord.get(word)
      if (list) list.push(at)
      else byWord.set(word, [at])
    }
  }
  return { sets, byWord }
}

/** Returns the normalized word followed by candidate base forms for common English inflections */
export function baseForms(word: string): string[] {
  const w = word
    .trim()
    .toLowerCase()
    .replace(/\u2019/g, "'")
  if (!w) return []
  const forms = [w]
  const add = (form: string) => {
    if (form.length > 1 && !forms.includes(form)) forms.push(form)
  }
  if (w.endsWith('ies')) add(w.slice(0, -3) + 'y')
  if (w.endsWith('es')) add(w.slice(0, -2))
  if (w.endsWith('s')) add(w.slice(0, -1))
  for (const ending of ['ed', 'ing', 'er', 'est']) {
    if (!w.endsWith(ending)) continue
    const stem = w.slice(0, -ending.length)
    add(stem)
    add(stem + 'e')
    if (stem.length > 2 && stem[stem.length - 1] === stem[stem.length - 2]) add(stem.slice(0, -1))
    if (stem.endsWith('i')) add(stem.slice(0, -1) + 'y')
  }
  if (w.endsWith('ly')) add(w.slice(0, -2))
  return forms
}

/** Looks up synonym senses for a word in a parsed thesaurus, ordered by part of speech */
export function lookupIn(thesaurus: Thesaurus, word: string): ThesaurusSense[] {
  for (const form of baseForms(word)) {
    const ids = thesaurus.byWord.get(form)
    if (!ids) continue
    return ids
      .map((id) => thesaurus.sets[id]!)
      .map((set) => ({ pos: set.pos, words: set.words.filter((w) => w !== form) }))
      .filter((sense) => sense.words.length > 0)
      .sort((a, b) => POS_ORDER.indexOf(a.pos) - POS_ORDER.indexOf(b.pos))
  }
  return []
}

/** Groups flat senses by part of speech in canonical order (noun, verb, adjective, adverb) */
export function groupSensesByPos(senses: readonly ThesaurusSense[]): ThesaurusGroup[] {
  const byPos = new Map<PartOfSpeech, string[][]>()
  for (const sense of senses) {
    if (sense.words.length === 0) continue
    const list = byPos.get(sense.pos)
    if (list) list.push(sense.words)
    else byPos.set(sense.pos, [sense.words])
  }
  return POS_ORDER.flatMap((pos) => {
    const groupSenses = byPos.get(pos)
    return groupSenses ? [{ pos, senses: groupSenses }] : []
  })
}

let loaded: Promise<Thesaurus> | null = null

/** Lazily loads the bundled WordNet dictionary on first call and looks up synonyms */
export function lookupSynonyms(word: string): Promise<ThesaurusSense[]> {
  if (!word.trim()) return Promise.resolve([])
  loaded ??= import('./assets/thesaurus-en.txt?raw').then((m) => parseThesaurus(m.default))
  return loaded.then((thesaurus) => lookupIn(thesaurus, word))
}

/** Applies the capitalization pattern of the original word to the chosen synonym */
export function matchCase(original: string, synonym: string): string {
  if (!original || !synonym) return synonym
  if (
    original.length > 1 &&
    original === original.toUpperCase() &&
    original !== original.toLowerCase()
  )
    return synonym.toUpperCase()
  if (original[0] && original[0] !== original[0].toLowerCase())
    return synonym[0]!.toUpperCase() + synonym.slice(1)
  return synonym
}
