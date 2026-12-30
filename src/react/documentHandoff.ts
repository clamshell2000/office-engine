import { createContext } from 'react'
import type { DocSource } from '../core/source'
import type { DocumentClient } from '../core/worker/client'
import type { TextFile } from '../core/worker/protocol'
import type { Imported } from './file/importFile'

/** a save under way: the edits it read the document with (unknown until it has), and what it comes to */
export type Running = { read?: number; done: Promise<void> }

export function newSaveSession() {
  return {
    live: true,
    /** A save may finish in a different view from the one that started it. */
    view: undefined as { publish: () => void; setSaving: (saving: boolean) => void } | undefined,
    /** counts the edits of the document: in it, in its source, in a comment */
    revision: 0,
    /** the revision the last save that stored the document read: unsaved means the two differ */
    stored: 0,
    /** the revision of the last edit made outside a room, which one joined later does not hold */
    local: 0,
    /** counts the edits of its source: a preview is built from one of them */
    source: 0,
    /** `docProps/core.xml` of the Office file saved last: what the document's details say from then on */
    core: undefined as string | undefined,
    /** the time the last save gave, and the edits it was of */
    marked: undefined as { of: string; time: Date } | undefined,
    running: null as Running | null,
    next: null as Promise<void> | null,
    /** what was being typed when the last waiting call was made, on its way into the document */
    held: undefined as Promise<unknown> | undefined,
  }
}

/** Only the custom element moves an open document between React roots. The new view takes it once. */
export interface DocumentHandoff {
  moving: boolean
  current?: {
    client: DocumentClient
    src: DocSource | null | undefined
    opened: Imported | null
    renamed: string | null
    saveSession: ReturnType<typeof newSaveSession>
    lastEdit: 'doc' | 'source' | null
    code: string | null
    codeOpen: boolean
    textFile: Promise<TextFile | null> | null
    builtFrom: WeakMap<object, number>
    whole: WeakSet<DocumentClient>
  }
}

export const HandoffContext = createContext<DocumentHandoff | null>(null)
