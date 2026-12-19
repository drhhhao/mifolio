import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { flushSync } from 'react-dom'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { mixStereoTracks, outputSize, toStereoPcm } from '../src/renderer/video-export/export-video'
import { packPlanarAudio, videoBitrateForHeight } from '../src/renderer/video-export/encoder'
import {
  computeMediaVolumeAtTime,
  isPlayAcrossSlides,
  volumeGainOf,
} from '../src/renderer/components/ShowMediaLayer'
import { ExportVideoDialog } from '../src/renderer/components/ExportVideoDialog'

describe('video export 4K sizing and stereo audio mixing', () => {
  it('computes even output dimensions for 4K (2160p), 1080p, and 720p', () => {
    const widescreen = { widthPx: 960, heightPx: 540 }
    expect(outputSize(widescreen, 2160)).toEqual({ width: 3840, height: 2160 })
    expect(outputSize(widescreen, 1080)).toEqual({ width: 1920, height: 1080 })
    expect(outputSize(widescreen, 720)).toEqual({ width: 1280, height: 720 })

    const standard43 = { widthPx: 960, heightPx: 720 }
    expect(outputSize(standard43, 2160)).toEqual({ width: 2880, height: 2160 })

    expect(videoBitrateForHeight(2160)).toBe(24_000_000)
    expect(videoBitrateForHeight(1080)).toBe(8_000_000)
    expect(videoBitrateForHeight(720)).toBe(5_000_000)
  })

  it('converts mono and stereo buffers to StereoPcm and packs planar stereo or mono fallback', () => {
    const monoSrc = {
      numberOfChannels: 1,
      length: 3,
      getChannelData: () => new Float32Array([0.2, 0.4, 0.6]),
    }
    const monoStereo = toStereoPcm(monoSrc)
    expect([...monoStereo.left].map((v) => Math.round(v * 10))).toEqual([2, 4, 6])
    expect([...monoStereo.right].map((v) => Math.round(v * 10))).toEqual([2, 4, 6])

    const stereoSrc = {
      numberOfChannels: 2,
      length: 2,
      getChannelData: (c: number) =>
        c === 0 ? new Float32Array([0.2, 0.8]) : new Float32Array([0.6, 0.4]),
    }
    const stereo = toStereoPcm(stereoSrc)
    const packedStereo = packPlanarAudio(stereo, 2)
    expect(packedStereo.numberOfFrames).toBe(2)
    expect([...packedStereo.data].map((v) => Math.round(v * 10))).toEqual([2, 8, 6, 4])

    const packedMonoFallback = packPlanarAudio(stereo, 1)
    expect(packedMonoFallback.numberOfFrames).toBe(2)
    expect([...packedMonoFallback.data].map((v) => Math.round(v * 10))).toEqual([4, 6])
  })

  it('mixes narration, embedded media, and looping transition sound with clamping', () => {
    const narration = {
      left: new Float32Array([0.5, 0.5]),
      right: new Float32Array([0.2, 0.2]),
    }
    const embedded = {
      left: new Float32Array([0.8, 0.1]),
      right: new Float32Array([0.3, 0.1]),
    }
    const loopSound = {
      left: new Float32Array([0.1, -0.1]),
      right: new Float32Array([0.1, -0.1]),
    }

    const mixed = mixStereoTracks(4, [
      { pcm: narration, offsetSamples: 1 },
      { pcm: embedded, offsetSamples: 1 },
      { pcm: loopSound, offsetSamples: 0, loop: true },
    ])

    // Sample 0: only loopSound[0] = 0.1
    expect(mixed.left[0]).toBeCloseTo(0.1, 5)
    expect(mixed.right[0]).toBeCloseTo(0.1, 5)
    // Sample 1: narration(0.5/0.2) + embedded(0.8/0.3) + loopSound[1](-0.1/-0.1) -> L=1.2 clamped to 1.0, R=0.4
    expect(mixed.left[1]).toBeCloseTo(1.0, 5)
    expect(mixed.right[1]).toBeCloseTo(0.4, 5)
    // Sample 2: narration(0.5/0.2) + embedded(0.1/0.1) + loopSound[0](0.1/0.1) -> L=0.7, R=0.4
    expect(mixed.left[2]).toBeCloseTo(0.7, 5)
    expect(mixed.right[2]).toBeCloseTo(0.4, 5)
    // Sample 3: only loopSound[1] = -0.1
    expect(mixed.left[3]).toBeCloseTo(-0.1, 5)
    expect(mixed.right[3]).toBeCloseTo(-0.1, 5)
  })
})

describe('ShowMediaLayer playback controls (volume, trim, fade, acrossSlides)', () => {
  it('maps volume levels and computes trim + fade-in/fade-out volume envelope', () => {
    expect(volumeGainOf('mute')).toBe(0)
    expect(volumeGainOf('low')).toBe(0.25)
    expect(volumeGainOf('medium')).toBe(0.6)
    expect(volumeGainOf('high')).toBe(1)

    const opts = {
      volume: 'medium' as const,
      trimStartMs: 2000,
      trimEndMs: 10000,
      fadeInMs: 2000,
      fadeOutMs: 2000,
    }
    // At trim start (2s): fade-in begins at 0
    expect(computeMediaVolumeAtTime(2, 20, opts)).toBeCloseTo(0, 5)
    // Halfway through fade-in (3s): 0.6 * 0.5 = 0.3
    expect(computeMediaVolumeAtTime(3, 20, opts)).toBeCloseTo(0.3, 5)
    // Sustain middle (6s): full medium volume 0.6
    expect(computeMediaVolumeAtTime(6, 20, opts)).toBeCloseTo(0.6, 5)
    // Halfway through fade-out (9s): 0.6 * 0.5 = 0.3
    expect(computeMediaVolumeAtTime(9, 20, opts)).toBeCloseTo(0.3, 5)
    // At trim end (10s): 0
    expect(computeMediaVolumeAtTime(10, 20, opts)).toBeCloseTo(0, 5)
  })

  it('detects playAcrossSlides from either start mode or boolean flag', () => {
    expect(isPlayAcrossSlides({ start: 'acrossSlides' })).toBe(true)
    expect(isPlayAcrossSlides({ playAcrossSlides: true })).toBe(true)
    expect(isPlayAcrossSlides({ start: 'auto' })).toBe(false)
    expect(isPlayAcrossSlides(undefined)).toBe(false)
  })
})

describe('ExportVideoDialog Escape dismissal', () => {
  let mounted: { root: Root; container: HTMLElement } | null = null

  afterEach(() => {
    if (mounted) {
      flushSync(() => mounted!.root.unmount())
      mounted.container.remove()
      mounted = null
    }
    vi.restoreAllMocks()
  })

  it('closes on Escape when idle and ignores Escape while actively encoding', async () => {
    Object.defineProperty(window, 'slidesApi', {
      configurable: true,
      writable: true,
      value: {
        getShowTiming: vi.fn(async () => ({ advanceMs: null, narrationIds: [] })),
      },
    })

    const onCloseIdle = vi.fn()
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    mounted = { root, container }

    let resolveExport!: () => void
    const run = vi.fn(
      () =>
        new Promise<{ ok: true; path: string }>((res) => {
          resolveExport = () => res({ ok: true, path: 'deck.mp4' })
        }),
    )

    flushSync(() =>
      root.render(
        createElement(ExportVideoDialog, {
          slideCount: 1,
          run,
          onClose: onCloseIdle,
        }),
      ),
    )

    expect(container.querySelector('[role="dialog"]')).toBeTruthy()
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    expect(onCloseIdle).toHaveBeenCalledTimes(1)

    // Start encoding, then press Escape: dialog should stay open until export resolves or Cancel is clicked
    const onCloseBusy = vi.fn()
    flushSync(() =>
      root.render(
        createElement(ExportVideoDialog, {
          slideCount: 1,
          run,
          onClose: onCloseBusy,
        }),
      ),
    )
    flushSync(() => {
      container.querySelector<HTMLButtonElement>('button.primary')!.click()
    })
    expect(container.querySelector('[role="progressbar"]')).toBeTruthy()
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    expect(onCloseBusy).not.toHaveBeenCalled()

    resolveExport()
    await vi.waitFor(() => expect(onCloseBusy).toHaveBeenCalledTimes(1))
  })
})
