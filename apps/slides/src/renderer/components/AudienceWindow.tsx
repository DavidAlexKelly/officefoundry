/**
 * The audience window's page (`?audience=<session id>`): the show from the
 * presenter's window once its deck arrived, a note while waiting and after the
 * end, and a prompt for full screen, which a browser grants only after a click
 * or key press in this window.
 */
import React, { useEffect, useState, useSyncExternalStore } from 'react'
import {
  audiencePhase,
  enterAudienceFullscreen,
  subscribeAudiencePhase,
} from '../../browser/show-windows'
import { useI18n } from '../i18n/locale'
import { AudienceView } from './AudienceView'

/** the window fills its screen: page full screen (a popup opened full screen too) or the browser's */
function isFullScreen(): boolean {
  return !!document.fullscreenElement || !!window.matchMedia?.('(display-mode: fullscreen)').matches
}

export function AudienceWindow() {
  const { t } = useI18n()
  const phase = useSyncExternalStore(subscribeAudiencePhase, audiencePhase)
  const [fullScreen, setFullScreen] = useState(isFullScreen)
  /** the prompt was answered (full screen refused or left): it does not come back on its own */
  const [dismissed, setDismissed] = useState(false)

  useEffect(() => {
    document.title = t('paneAudienceTitle')
    // the key is fixed; t is not referentially stable
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  useEffect(() => {
    const update = () => setFullScreen(isFullScreen())
    document.addEventListener('fullscreenchange', update)
    window.addEventListener('resize', update)
    return () => {
      document.removeEventListener('fullscreenchange', update)
      window.removeEventListener('resize', update)
    }
  }, [])

  const goFullScreen = () => {
    setDismissed(true)
    void enterAudienceFullscreen().catch(() => undefined)
  }

  // F5 (and Shift+F5) start full screen here instead of reloading the window
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'F5') return
      e.preventDefault()
      e.stopPropagation()
      if (!document.fullscreenElement) goFullScreen()
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  if (phase === 'ended') return <div className="audience-note">{t('paneAudienceClosed')}</div>
  if (phase !== 'showing') return <div className="audience-note">{t('paneAudienceWaiting')}</div>

  return (
    <>
      <AudienceView />
      {!fullScreen && !dismissed && (
        <div
          className="audience-fs"
          onClick={(e) => {
            // the slide behind does not take this click as "next"
            e.stopPropagation()
            goFullScreen()
          }}
        >
          <button type="button" className="audience-fs-card" autoFocus>
            <span className="audience-fs-title">{t('paneAudienceFullscreen')}</span>
            <span className="audience-fs-sub">{t('paneAudienceFullscreenSub')}</span>
          </button>
        </div>
      )}
    </>
  )
}
