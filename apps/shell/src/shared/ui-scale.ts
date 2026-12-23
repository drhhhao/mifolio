/**
 * Interface-size presets, offered by the View menu, the tab-strip button and
 * Settings. They span 80% through 200% so both dense laptops (80%/90%) and
 * 4K/HiDPI displays (175%/200%) are well served.
 */
export const UI_SCALE_STEPS = [0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2] as const

/** The presets, plus `current` when a hand-edited settings file holds another value. */
export function uiScaleChoices(current: number): number[] {
  const choices: number[] = [...UI_SCALE_STEPS]
  if (!choices.includes(current)) choices.push(current)
  return choices.sort((a, b) => a - b)
}

export function uiScalePercent(scale: number): string {
  return `${Math.round(scale * 100)}%`
}
