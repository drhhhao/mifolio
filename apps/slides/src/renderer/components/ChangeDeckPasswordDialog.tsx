/**
 * Set, change, or remove the open password on the active `.pptx` presentation.
 * Uses only semantic theme tokens from `packages/ui/src/tokens.css` and Slides'
 * shared modal classes so Wave 1B can wire it into File / Review in a few lines.
 */
import { useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'

interface DialogCopy {
  setTitle: string
  changeTitle: string
  setDesc: string
  changeDesc: string
  newPasswordLabel: string
  confirmPasswordLabel: string
  mismatchError: string
  failedError: string
  applyBtn: string
  savingBtn: string
  removeBtn: string
  showPwd: string
  hidePwd: string
}

function copyFor(lang: string): DialogCopy {
  if (lang === 'zh') {
    return {
      setTitle: '用密码加密演示文稿',
      changeTitle: '更改演示文稿密码',
      setDesc: '保存后需输入密码打开',
      changeDesc: '更新或移除打开密码',
      newPasswordLabel: '新密码',
      confirmPasswordLabel: '确认密码',
      mismatchError: '两次输入的密码不一致',
      failedError: '密码更新失败，请重试',
      applyBtn: '确定',
      savingBtn: '正在保存…',
      removeBtn: '移除密码',
      showPwd: '显示密码',
      hidePwd: '隐藏密码',
    }
  }
  if (lang === 'zh-TW') {
    return {
      setTitle: '以密碼加密簡報',
      changeTitle: '變更簡報密碼',
      setDesc: '儲存後需輸入密碼開啟',
      changeDesc: '更新或移除開啟密碼',
      newPasswordLabel: '新密碼',
      confirmPasswordLabel: '確認密碼',
      mismatchError: '兩次輸入的密碼不一致',
      failedError: '密碼更新失敗，請重試',
      applyBtn: '確定',
      savingBtn: '正在儲存…',
      removeBtn: '移除密碼',
      showPwd: '顯示密碼',
      hidePwd: '隱藏密碼',
    }
  }
  return {
    setTitle: 'Encrypt with Password',
    changeTitle: 'Change Presentation Password',
    setDesc: 'Require a password to open this presentation.',
    changeDesc: 'Set a new open password or remove encryption.',
    newPasswordLabel: 'New password',
    confirmPasswordLabel: 'Confirm password',
    mismatchError: 'Passwords do not match.',
    failedError: 'Could not update password. Please try again.',
    applyBtn: 'OK',
    savingBtn: 'Saving...',
    removeBtn: 'Remove Password',
    showPwd: 'Show password',
    hidePwd: 'Hide password',
  }
}

function EyeIcon({ visible }: { visible: boolean }) {
  return visible ? (
    <svg
      width={16}
      height={16}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.8}
      aria-hidden="true"
    >
      <path d="M17.94 17.94A10.94 10.94 0 0 1 12 20C7 20 2.73 16.11 1 12c.73-1.74 1.87-3.3 3.31-4.57" />
      <path d="M9.9 4.24A10.94 10.94 0 0 1 12 4c5 0 9.27 3.89 11 8a11.05 11.05 0 0 1-2.16 3.19" />
      <path d="M14.12 14.12a3 3 0 1 1-4.24-4.24" />
      <line x1="1" y1="1" x2="23" y2="23" />
    </svg>
  ) : (
    <svg
      width={16}
      height={16}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.8}
      aria-hidden="true"
    >
      <path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z" />
      <circle cx="12" cy="12" r="3" />
    </svg>
  )
}

export interface ChangeDeckPasswordDialogProps {
  /** True when the active presentation currently has an open password. */
  encrypted: boolean
  /**
   * Apply a new password (`string`) or remove encryption (`null`).
   * Return an error message string to keep the dialog open, or `null` on success.
   */
  onSubmit: (password: string | null) => Promise<string | null>
  onClose: () => void
}

export function ChangeDeckPasswordDialog({
  encrypted,
  onSubmit,
  onClose,
}: ChangeDeckPasswordDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { lang, t } = useI18n()
  const copy = copyFor(lang)
  const [password, setPassword] = useState('')
  const [confirmation, setConfirmation] = useState('')
  const [showPwd, setShowPwd] = useState(false)
  const [showConfirm, setShowConfirm] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)

  const runSubmit = async (nextPassword: string | null) => {
    if (busy) return
    setBusy(true)
    setError(null)
    try {
      const failure = await onSubmit(nextPassword)
      if (failure) setError(failure)
      else onClose()
    } catch (reason: unknown) {
      setError(reason instanceof Error ? reason.message : copy.failedError)
    } finally {
      setBusy(false)
    }
  }

  const submitNewPassword = () => {
    if (busy || !password || !confirmation) return
    if (password !== confirmation) {
      setError(copy.mismatchError)
      return
    }
    void runSubmit(password)
  }

  const eyeBtnStyle = {
    position: 'absolute' as const,
    right: 6,
    top: '50%',
    transform: 'translateY(-40%)',
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    width: 26,
    height: 26,
    padding: 0,
    border: 'none',
    borderRadius: 'var(--radius-6)',
    background: 'transparent',
    color: 'var(--text-dim)',
    cursor: 'pointer',
  }

  return (
    <div className="modal-backdrop" onClick={busy ? undefined : onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{encrypted ? copy.changeTitle : copy.setTitle}</h2>
        <p className="modal-note">{encrypted ? copy.changeDesc : copy.setDesc}</p>
        <label>
          {copy.newPasswordLabel}
          <div style={{ position: 'relative', display: 'flex', alignItems: 'center' }}>
            <input
              type={showPwd ? 'text' : 'password'}
              autoFocus
              autoComplete="new-password"
              maxLength={1024}
              disabled={busy}
              value={password}
              style={{ paddingRight: 36 }}
              onChange={(e) => {
                setPassword(e.target.value)
                setError(null)
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') submitNewPassword()
              }}
            />
            <button
              type="button"
              tabIndex={-1}
              disabled={busy}
              aria-label={showPwd ? copy.hidePwd : copy.showPwd}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => setShowPwd((s) => !s)}
              style={eyeBtnStyle}
            >
              <EyeIcon visible={showPwd} />
            </button>
          </div>
        </label>
        <label>
          {copy.confirmPasswordLabel}
          <div style={{ position: 'relative', display: 'flex', alignItems: 'center' }}>
            <input
              type={showConfirm ? 'text' : 'password'}
              autoComplete="new-password"
              maxLength={1024}
              disabled={busy}
              value={confirmation}
              aria-invalid={!!error}
              style={{ paddingRight: 36 }}
              onChange={(e) => {
                setConfirmation(e.target.value)
                setError(null)
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') submitNewPassword()
              }}
            />
            <button
              type="button"
              tabIndex={-1}
              disabled={busy}
              aria-label={showConfirm ? copy.hidePwd : copy.showPwd}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => setShowConfirm((s) => !s)}
              style={eyeBtnStyle}
            >
              <EyeIcon visible={showConfirm} />
            </button>
          </div>
        </label>
        {error && (
          <p className="modal-note dlg-error" role="alert">
            {error}
          </p>
        )}
        <div className="modal-actions">
          {encrypted && (
            <button
              type="button"
              disabled={busy}
              onClick={() => void runSubmit(null)}
              style={{
                marginInlineEnd: 'auto',
                color: 'var(--danger)',
                borderColor: 'var(--danger-border)',
                background: 'var(--danger-bg)',
              }}
            >
              {copy.removeBtn}
            </button>
          )}
          <button type="button" disabled={busy} onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={busy || !password || !confirmation}
            onClick={submitNewPassword}
          >
            {busy ? copy.savingBtn : copy.applyBtn}
          </button>
        </div>
      </div>
    </div>
  )
}
