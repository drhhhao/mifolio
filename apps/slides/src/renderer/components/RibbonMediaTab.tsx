/**
 * Contextual Audio / Video Playback ribbon tab (ready for Wave 2B mounting in Ribbon.tsx).
 * Exposes PowerPoint's Playback controls: Play/Pause Preview, Trim Start/End (ms),
 * Fade In/Out (ms), Volume, Start mode (On Click / Automatically / Play Across Slides),
 * Play Full Screen (video), Hide During Show, Loop Until Stopped, and Rewind After Playing.
 */
import React from 'react'
import { BIG, Group } from './ribbon-shared'
import './RibbonMediaTab.css'

export type MediaStartMode = 'onClick' | 'auto' | 'acrossSlides'
export type MediaVolumeLevel = 'mute' | 'low' | 'medium' | 'high'

export interface MediaPlaybackConfig {
  start: MediaStartMode
  loop: boolean
  hideDuringShow: boolean
  fullScreen: boolean
  rewindAfterPlaying: boolean
  volume: MediaVolumeLevel
  trimStartMs: number
  trimEndMs: number | null
  fadeInMs: number
  fadeOutMs: number
}

export const DEFAULT_MEDIA_PLAYBACK_CONFIG: MediaPlaybackConfig = {
  start: 'onClick',
  loop: false,
  hideDuringShow: false,
  fullScreen: false,
  rewindAfterPlaying: false,
  volume: 'high',
  trimStartMs: 0,
  trimEndMs: null,
  fadeInMs: 0,
  fadeOutMs: 0,
}

export interface RibbonMediaTabProps {
  /** Selected media kind: controls whether video-only options (Play Full Screen) are enabled */
  kind: 'audio' | 'video'
  /** Current playback settings of the selected media element */
  playback: MediaPlaybackConfig
  /** Whether the inline preview player is currently playing */
  previewPlaying?: boolean
  /** Disable all controls (e.g., read-only deck) */
  disabled?: boolean
  /** Toggle live Play / Pause preview for the selected media element */
  onTogglePreview: () => void
  /** Commit a partial playback update to the engine / IPC layer */
  onChange: (patch: Partial<MediaPlaybackConfig>) => void
}

function PlayPauseGlyph({ playing }: { playing: boolean }) {
  return (
    <svg
      width={BIG}
      height={BIG}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.6}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      {playing ? (
        <>
          <rect x="6" y="5" width="4" height="14" rx="1" />
          <rect x="14" y="5" width="4" height="14" rx="1" />
        </>
      ) : (
        <polygon points="7,5 19,12 7,19" />
      )}
    </svg>
  )
}

function parseMsInput(raw: string): number {
  const n = Number.parseInt(raw, 10)
  return Number.isFinite(n) && n >= 0 ? n : 0
}

export function RibbonMediaTab({
  kind,
  playback,
  previewPlaying = false,
  disabled = false,
  onTogglePreview,
  onChange,
}: RibbonMediaTabProps) {
  const isVideo = kind === 'video'

  return (
    <>
      <Group label="Preview" groupId="mediaPreview">
        <button
          type="button"
          className={`rb-big ${previewPlaying ? 'active' : ''}`}
          disabled={disabled}
          aria-pressed={previewPlaying}
          data-media-cmd="preview"
          data-tip={previewPlaying ? 'Pause preview' : 'Play preview'}
          onClick={onTogglePreview}
        >
          <span className="rb-big-icon">
            <PlayPauseGlyph playing={previewPlaying} />
          </span>
          <span>{previewPlaying ? 'Pause' : 'Play'}</span>
        </button>
      </Group>

      <div className="ribbon-sep" />

      <Group label="Editing" groupId="mediaEditing">
        <div className="rb-media-field-col">
          <label className="rb-media-field">
            <span>Trim Start (ms)</span>
            <input
              type="number"
              className="rb-media-input"
              min={0}
              step={100}
              disabled={disabled}
              data-media-field="trimStartMs"
              value={playback.trimStartMs}
              onChange={(e) => onChange({ trimStartMs: parseMsInput(e.target.value) })}
            />
          </label>
          <label className="rb-media-field">
            <span>Trim End (ms)</span>
            <input
              type="number"
              className="rb-media-input"
              min={0}
              step={100}
              placeholder="Auto"
              disabled={disabled}
              data-media-field="trimEndMs"
              value={playback.trimEndMs ?? ''}
              onChange={(e) => {
                const raw = e.target.value.trim()
                onChange({ trimEndMs: raw === '' ? null : parseMsInput(raw) })
              }}
            />
          </label>
        </div>

        <div className="rb-media-field-col">
          <label className="rb-media-field">
            <span>Fade In (ms)</span>
            <input
              type="number"
              className="rb-media-input"
              min={0}
              step={100}
              disabled={disabled}
              data-media-field="fadeInMs"
              value={playback.fadeInMs}
              onChange={(e) => onChange({ fadeInMs: parseMsInput(e.target.value) })}
            />
          </label>
          <label className="rb-media-field">
            <span>Fade Out (ms)</span>
            <input
              type="number"
              className="rb-media-input"
              min={0}
              step={100}
              disabled={disabled}
              data-media-field="fadeOutMs"
              value={playback.fadeOutMs}
              onChange={(e) => onChange({ fadeOutMs: parseMsInput(e.target.value) })}
            />
          </label>
        </div>
      </Group>

      <div className="ribbon-sep" />

      <Group label={isVideo ? 'Video Options' : 'Audio Options'} groupId="mediaOptions">
        <div className="rb-media-field-col">
          <label className="rb-media-field">
            <span>Volume</span>
            <select
              className="rb-media-select"
              disabled={disabled}
              data-media-field="volume"
              value={playback.volume}
              onChange={(e) => onChange({ volume: e.target.value as MediaVolumeLevel })}
            >
              <option value="low">Low</option>
              <option value="medium">Medium</option>
              <option value="high">High</option>
              <option value="mute">Mute</option>
            </select>
          </label>
          <label className="rb-media-field">
            <span>Start</span>
            <select
              className="rb-media-select"
              disabled={disabled}
              data-media-field="start"
              value={playback.start}
              onChange={(e) => onChange({ start: e.target.value as MediaStartMode })}
            >
              <option value="onClick">On Click</option>
              <option value="auto">Automatically</option>
              <option value="acrossSlides">Play Across Slides</option>
            </select>
          </label>
        </div>

        <div className="rb-media-checks">
          {isVideo && (
            <label className={`rb-media-check${disabled ? ' disabled' : ''}`}>
              <input
                type="checkbox"
                disabled={disabled}
                data-media-field="fullScreen"
                checked={playback.fullScreen}
                onChange={(e) => onChange({ fullScreen: e.target.checked })}
              />
              <span>Play Full Screen</span>
            </label>
          )}
          <label className={`rb-media-check${disabled ? ' disabled' : ''}`}>
            <input
              type="checkbox"
              disabled={disabled}
              data-media-field="hideDuringShow"
              checked={playback.hideDuringShow}
              onChange={(e) => onChange({ hideDuringShow: e.target.checked })}
            />
            <span>Hide During Show</span>
          </label>
          <label className={`rb-media-check${disabled ? ' disabled' : ''}`}>
            <input
              type="checkbox"
              disabled={disabled}
              data-media-field="loop"
              checked={playback.loop}
              onChange={(e) => onChange({ loop: e.target.checked })}
            />
            <span>Loop Until Stopped</span>
          </label>
          <label className={`rb-media-check${disabled ? ' disabled' : ''}`}>
            <input
              type="checkbox"
              disabled={disabled}
              data-media-field="rewindAfterPlaying"
              checked={playback.rewindAfterPlaying}
              onChange={(e) => onChange({ rewindAfterPlaying: e.target.checked })}
            />
            <span>Rewind After Playing</span>
          </label>
        </div>
      </Group>
    </>
  )
}
