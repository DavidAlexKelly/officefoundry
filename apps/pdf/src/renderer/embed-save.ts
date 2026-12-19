/**
 * Inside Word, save when Word asks: Workshop's save trigger reaches Word,
 * whose PDF view passes it here while a PDF is open (see shared/embed.ts).
 */
import { useEffect, useRef } from 'react'
import { onEmbedderSave } from '../shared/embed'

export function useEmbedderSaveRequest(save: () => unknown): void {
  // the latest save closure: the editor's save reads this render's state
  const saveRef = useRef(save)
  saveRef.current = save
  useEffect(() => onEmbedderSave(() => void saveRef.current()), [])
}
