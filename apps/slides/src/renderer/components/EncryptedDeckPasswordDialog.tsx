/**
 * Password prompt shown when opening an ECMA-376 encrypted `.pptx` deck.
 * Matches the modal contract and theme-token conventions of GenOffice Slides
 * so Wave 1B can mount it directly in `App.tsx`.
 */
import { useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'

interface DialogCopy {
  title: string
  body: (name?: string) => string
  passwordLabel: string
  placeholder: string
  openBtn: string
  openingBtn: string
  showPwd: string
  hidePwd: string
}

function copyFor(lang: string): DialogCopy {
  if (lang === 'zh') {
    return {
      title: '输入演示文稿密码',
      body: (name) => (name ? `“${name}”受密码保护` : '此演示文稿受密码保护'),
      passwordLabel: '密码',
      placeholder: '请输入打开密码',
      openBtn: '打开',
      openingBtn: '正在打开…',
      showPwd: '显示密码',
      hidePwd: '隐藏密码',
    }
  }
  if (lang === 'zh-TW') {
    return {
      title: '輸入簡報密碼',
      body: (name) => (name ? `「${name}」受密碼保護` : '此簡報受密碼保護'),
      passwordLabel: '密碼',
      placeholder: '請輸入開啟密碼',
      openBtn: '開啟',
      openingBtn: '正在開啟…',
      showPwd: '顯示密碼',
      hidePwd: '隱藏密碼',
    }
  }
  return {
    title: 'Password Required',
    body: (name) =>
      name ? `"${name}" is password-protected.` : 'This presentation is password-protected.',
    passwordLabel: 'Password',
    placeholder: 'Enter password to open',
    openBtn: 'Open',
    openingBtn: 'Opening...',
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

export interface EncryptedDeckPasswordDialogProps {
  /** Basename of the encrypted `.pptx` file being opened. */
  fileName?: string
  /** Translated error string from a failed decrypt attempt, or null. */
  error: string | null
  /** True while decryption IPC is in flight. */
  busy?: boolean
  onSubmit: (password: string) => void
  onClose: () => void
}

export function EncryptedDeckPasswordDialog({
  fileName,
  error,
  busy = false,
  onSubmit,
  onClose,
}: EncryptedDeckPasswordDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { lang, t } = useI18n()
  const copy = copyFor(lang)
  const [password, setPassword] = useState('')
  const [showPassword, setShowPassword] = useState(false)

  const submit = () => {
    if (!busy && password.length > 0) onSubmit(password)
  }

  return (
    <div className="modal-backdrop" onClick={busy ? undefined : onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{copy.title}</h2>
        <p className="modal-note">{copy.body(fileName)}</p>
        <label>
          {copy.passwordLabel}
          <div style={{ position: 'relative', display: 'flex', alignItems: 'center' }}>
            <input
              type={showPassword ? 'text' : 'password'}
              autoFocus
              autoComplete="current-password"
              disabled={busy}
              placeholder={copy.placeholder}
              value={password}
              aria-invalid={!!error}
              style={{ paddingRight: 36 }}
              onChange={(e) => setPassword(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') submit()
              }}
            />
            <button
              type="button"
              tabIndex={-1}
              disabled={busy}
              aria-label={showPassword ? copy.hidePwd : copy.showPwd}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => setShowPassword((s) => !s)}
              style={{
                position: 'absolute',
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
              }}
            >
              <EyeIcon visible={showPassword} />
            </button>
          </div>
        </label>
        {error && (
          <p className="modal-note dlg-error" role="alert">
            {error}
          </p>
        )}
        <div className="modal-actions">
          <button type="button" disabled={busy} onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={busy || password.length === 0}
            onClick={submit}
          >
            {busy ? copy.openingBtn : copy.openBtn}
          </button>
        </div>
      </div>
    </div>
  )
}
