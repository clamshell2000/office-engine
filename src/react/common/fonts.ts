/**
 * The host's fonts (DocViewer's `fonts`): FontFace objects in the page's font set while a viewer declares them,
 * shared by the viewers that declare the same file. The views ask for the ones their text names and wait for them
 * before measuring (DOCX), or measure again once they are there (XLSX).
 */
import { createContext, useContext, useEffect, useMemo, useRef, useState } from 'react'
import { cssUrl, faceDescriptors, faceFamily, familyKey, fontFamilies, fontsFor, type FontSource } from '../../core/fonts'
import { sizeObserver } from './dom'
import { useForceUpdate, useLatest } from './hooks'

/** `timeout`: how long a view waits for a font before it lays the text out without it (a browser's own block period) */
export const FONT_LIMITS = { timeout: 3000 }

type State = 'idle' | 'loading' | 'loaded' | 'error' | 'timeout'

/** one declared font file, shared by every viewer on the page that declares it */
export interface HostFace {
  key: string
  src: FontSource
  users: number
  state: State
  face?: FontFace
  /** what the FontFace was made from: the CSS url() or the bytes (a print frame makes its own) */
  data?: string | BufferSource
  error?: Error
}

const faces = new Map<string, HostFace>()
const listeners = new Set<(f: HostFace, removed: boolean) => void>()
const emit = (f: HostFace, removed = false) => {
  for (const l of [...listeners]) l(f, removed)
}

/** the declaration (`fontKey`) each FontFace made for the host's fonts is for */
const hostFaces = new WeakMap<FontFace, string>()

const fontSet = (): FontFaceSet | undefined => (typeof document !== 'undefined' && typeof FontFace !== 'undefined' ? document.fonts : undefined)

const bytesIds = new WeakMap<object, number>()
let nextBytes = 0

/** what tells two declarations of a face apart: family, descriptors and file (its URL, or the bytes object itself) */
export function fontKey(f: FontSource): string {
  const d = faceDescriptors(f)
  let file: string
  if (typeof f.src === 'string') file = 'u:' + f.src
  else {
    let id = bytesIds.get(f.src)
    if (id === undefined) bytesIds.set(f.src, (id = ++nextBytes))
    file = 'b:' + id
  }
  return [familyKey(f.family), d.weight ?? '', d.style ?? '', d.unicodeRange ?? '', file].join('|')
}

const describe = (f: HostFace) => `"${f.src.family}"${typeof f.src.src === 'string' ? ` (${f.src.src})` : ''}`

function fail(f: HostFace, e: unknown) {
  if (f.state === 'error') return
  f.state = 'error'
  const why = e instanceof Error && e.message ? `: ${e.message}` : ''
  f.error = new Error(`Font ${describe(f)} could not be loaded${why}`)
  console.warn(`[office-engine] ${f.error.message}; text in it is shown in the next font of its list`)
  emit(f)
}

/** the FontFace, in the page's font set: from then on the browser also fetches it itself when text in it is shown */
function attach(f: HostFace, data: string | ArrayBuffer | ArrayBufferView) {
  // (a view over a SharedArrayBuffer is refused by FontFace itself, as a failed font)
  const set = fontSet()
  if (!set) return
  try {
    f.data = typeof data === 'string' ? cssUrl(new URL(data, document.baseURI).href) : (data as BufferSource)
    f.face = new FontFace(faceFamily(f.src.family), f.data, faceDescriptors(f.src))
    hostFaces.set(f.face, f.key)
    set.add(f.face)
  } catch (e) {
    f.face = undefined
    fail(f, e)
  }
}

/** the face of a declaration, held by one more viewer: the first one adds it to the page's font set */
export function acquireFont(src: FontSource): HostFace {
  const key = fontKey(src)
  let f = faces.get(key)
  if (!f) faces.set(key, (f = { key, src, users: 0, state: 'idle' }))
  // a Blob's bytes are read when the font is first needed
  if (f.users++ === 0 && !f.face && !(typeof Blob !== 'undefined' && src.src instanceof Blob)) attach(f, src.src as string | ArrayBuffer | ArrayBufferView)
  emit(f)
  return f
}

/** a viewer lets the face go: it leaves the page's font set when no viewer holds it */
export function releaseFont(f: HostFace) {
  f.users--
  // later: a viewer that declares it again at once (an effect run again) keeps the same face, not a second download
  queueMicrotask(() => {
    if (f.users > 0 || faces.get(f.key) !== f) return
    faces.delete(f.key)
    if (f.face) fontSet()?.delete(f.face)
    emit(f, true)
  })
}

/** starts loading a face once; it settles as loaded, failed, or timed out (and may still arrive later) */
export function loadFont(f: HostFace) {
  if (f.state !== 'idle' || !fontSet()) return
  f.state = 'loading'
  const timer = setTimeout(() => {
    if (f.state !== 'loading') return
    f.state = 'timeout'
    console.warn(`[office-engine] font ${describe(f)} is still loading after ${FONT_LIMITS.timeout / 1000} s: the text is laid out without it, and again once it arrives`)
    emit(f)
  }, FONT_LIMITS.timeout)
  const src = f.src.src
  const made = f.face
    ? Promise.resolve(f.face)
    : src instanceof Blob
      ? src.arrayBuffer().then((bytes) => {
          attach(f, bytes)
          if (!f.face) throw f.error
          return f.face
        })
      : Promise.reject(new Error('not a font file'))
  made
    .then((face) => face.load())
    .then(
      () => {
        clearTimeout(timer)
        f.state = 'loaded'
        emit(f)
      },
      (e) => {
        clearTimeout(timer)
        fail(f, e)
      },
    )
}

const NONE: readonly FontSource[] = []

/** the fonts the host declared, for the views inside a viewer */
export const FontsContext = createContext<readonly FontSource[]>(NONE)

/**
 * The host's fonts while the viewer is shown: in the page's font set (nothing is fetched until text needs one),
 * released when no viewer declares them any more. A font that cannot be loaded is reported to `onError`.
 */
export function useHostFonts(fonts: readonly FontSource[] | undefined, onError?: (error: Error) => void): readonly FontSource[] {
  const given = fonts ?? NONE
  const valid = given.filter((f) => !!f && typeof f.family === 'string' && !!f.family.trim() && (typeof f.src === 'string' || (typeof f.src === 'object' && f.src !== null)))
  // the same fonts in a new array (a host's inline list) are not another declaration
  const key = valid.map(fontKey).join('\n')
  const list = useMemo(() => {
    if (valid.length < given.length) console.warn('[office-engine] a font without a family name or a src is ignored')
    return valid.length ? valid : NONE
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key, valid.length < given.length])
  const errorTo = useLatest(onError)
  useEffect(() => {
    if (!list.length) return
    const held = new Set(list.map(acquireFont))
    const told = new Set<HostFace>()
    const tell = (f: HostFace) => {
      if (f.state !== 'error' || !held.has(f) || told.has(f)) return
      told.add(f)
      errorTo.current?.(f.error!)
    }
    held.forEach(tell)
    const off = onFonts(tell)
    return () => {
      off()
      held.forEach(releaseFont)
    }
  }, [list, errorTo])
  return list
}

/**
 * The host's fonts in the document the viewer is in too, when that is another than the script's (a frame): the text on
 * screen there is drawn with that document's fonts. (The script's own set has them still: text is measured there.)
 */
export function useFontsThere(at: { readonly current: Element | null }, fonts: readonly FontSource[]) {
  useEffect(() => {
    const doc = at.current?.ownerDocument
    const view = doc?.defaultView as (Window & typeof globalThis) | null | undefined
    if (!fonts.length || !doc || doc === document || !view?.FontFace) return
    const wanted = new Set(fonts.map(fontKey))
    const added = new Map<string, FontFace>()
    const add = (f: HostFace) => {
      if (!wanted.has(f.key) || added.has(f.key) || f.data === undefined) return
      try {
        const face = new view.FontFace(faceFamily(f.src.family), f.data, faceDescriptors(f.src))
        doc.fonts.add(face)
        added.set(f.key, face)
      } catch {
        // as on the script's page, which has said so: the text is shown in the next font of its list
      }
    }
    faces.forEach(add)
    // (the bytes of a Blob are there once it is read)
    const off = onFonts(add)
    return () => {
      off()
      added.forEach((face) => doc.fonts.delete(face))
    }
  }, [at, fonts])
}

/** called when a face is held, settles or is let go */
export function onFonts(fn: (f: HostFace, removed: boolean) => void) {
  listeners.add(fn)
  return () => void listeners.delete(fn)
}

/** told when a face that was loaded already comes into the page's font set, or leaves it (see `watchSet`) */
const arrivals = new Set<() => void>()
export function onArrivals(fn: () => void) {
  arrivals.add(fn)
  return () => void arrivals.delete(fn)
}

/** of the scripts a document may be set in: a face of any of them changes how wide this is */
const PROBE_TEXT = 'mmmmmmmmlli WQ0 АБ Ωα مرحبا שלום ไทย हिन्दी 中あ한'

/**
 * `document.fonts.add` of a face that is loaded already says nothing: no `loadingdone`, and `fonts.ready` is not
 * renewed. The browser lays its text out in the face all the same, so a hidden line in each family changes its size:
 * that is what tells us to look at the set, with no polling and nothing wrapped.
 */
function watchSet(changed: () => void) {
  const box = document.createElement('de-probe')
  box.setAttribute('aria-hidden', 'true')
  box.style.cssText = 'display:block;position:absolute;left:-99999px;top:0;width:0;height:0;overflow:hidden;visibility:hidden;margin:0;padding:0;border:0'
  // (in a tree of its own, closed: the lines are no part of the page's `textContent`, and nothing that looks for a text in
  // the page, a host's own tests say, finds them)
  const tree = box.attachShadow({ mode: 'closed' })
  const probed = new Set<string>()
  const sized = sizeObserver(document.body, () => changed())
  return {
    /** probes the families of `names` that have no probe yet */
    add(names: Iterable<string>) {
      for (const family of names) {
        if (probed.has(family)) continue
        probed.add(family)
        for (const [weight, style] of [['400', 'normal'], ['700', 'normal'], ['400', 'italic'], ['700', 'italic']]) {
          const line = document.createElement('de-probe')
          line.style.cssText = 'display:block;width:max-content;white-space:pre;font-size:100px;line-height:normal'
          line.style.fontFamily = `"${faceFamily(family)}", monospace`
          line.style.fontWeight = weight
          line.style.fontStyle = style
          line.textContent = PROBE_TEXT
          tree.append(line)
          sized.observe(line)
        }
      }
      if (tree.firstChild && !box.isConnected) document.body.append(box)
    },
    stop() {
      sized.disconnect()
      box.remove()
    },
  }
}

export interface DocFonts {
  /**
   * Whether text in these CSS font stacks can be measured: the host's fonts they name have loaded, failed or timed
   * out. Starts loading the ones that have not; the view renders again when they settle.
   */
  ready(stacks: Iterable<string>): boolean
  /**
   * Grows when a font arrives that text measured before was laid out without: one that timed out, one the page
   * loads through CSS, a host font taken away. What was measured is measured again.
   */
  gen: number
}

/** the fonts of one view's document: what it waits for, and when it measures again */
export function useDocFonts(): DocFonts {
  const declared = useContext(FontsContext)
  const [, rerender] = useForceUpdate()
  const [gen, setGen] = useState(0)
  /**
   * `watch`: the families its text is set in; `late`: faces it declared and measured text without; `seen`: faces it
   * did not declare (the page's own @font-face, another viewer's) that arrived; `mine`: what it declared
   */
  const ref = useRef<{ watch: Set<string>; late: WeakSet<FontFace>; seen: WeakSet<FontFace>; mine: Set<string>; probes?: ReturnType<typeof watchSet>; known: Set<string>; loaded: Set<FontFace> } | null>(null)
  // (`known`: the families whose faces in the set have been looked at; `loaded`: the faces of those, loaded)
  const st = (ref.current ??= { watch: new Set(), late: new WeakSet(), seen: new WeakSet(), mine: new Set(), known: new Set(), loaded: new Set() })
  st.mine = useMemo(() => new Set(declared.map(fontKey)), [declared])
  useEffect(() => {
    const set = fontSet()
    const { watch, late, seen } = st
    const again = () => setGen((g) => g + 1)
    // the browser loaded a font this view did not ask for that text here is set in (the browser fetches such a font
    // when text first needs it): that text was laid out while it was missing
    const done = (e: Event) => {
      let hit = false
      for (const face of (e as FontFaceSetLoadEvent).fontfaces ?? []) {
        const key = hostFaces.get(face)
        if ((key && st.mine.has(key)) || seen.has(face) || !watch.has(familyKey(face.family))) continue
        seen.add(face)
        hit = true
      }
      if (hit) again()
    }
    set?.addEventListener('loadingdone', done)
    // a face put into the set already loaded, or taken out of it: nothing is said of either
    const look = () => {
      if (!set) return
      let hit = false
      for (const face of st.loaded) {
        if (set.has(face)) continue
        st.loaded.delete(face)
        hit = true
      }
      set.forEach((face) => {
        if (face.status !== 'loaded' || st.loaded.has(face) || !watch.has(familyKey(face.family))) return
        st.loaded.add(face)
        const key = hostFaces.get(face)
        // (a host's own is told of by `onFonts`, one that loaded by `loadingdone`)
        if ((key && st.mine.has(key)) || seen.has(face)) return
        seen.add(face)
        hit = true
      })
      if (!hit) return
      arrivals.forEach((f) => f())
      again()
    }
    if (set && document.body) st.probes = watchSet(look)
    const off = onFonts((f, removed) => {
      // a host font that arrived after text was measured without it, or one taken away from text laid out with it
      if (f.face && !removed && f.state === 'loaded' && late.has(f.face)) {
        late.delete(f.face)
        again()
      } else if (removed && f.state === 'loaded' && watch.has(familyKey(f.src.family))) again()
      else rerender()
    })
    return () => {
      set?.removeEventListener('loadingdone', done)
      st.probes?.stop()
      st.probes = undefined
      st.known.clear()
      off()
    }
  }, [st, rerender])
  // the families the text turned out to be in: what is in the set of them by now is what it was measured with
  useEffect(() => {
    const set = fontSet()
    if (!set || !st.probes || st.watch.size === st.known.size) return
    const fresh = [...st.watch].filter((f) => !st.known.has(f))
    for (const f of fresh) st.known.add(f)
    // (a probe is text in its family: it would fetch every face of it that waits for text to need it, in weights and
    // scripts the document does not have. Such a family is told of by `loadingdone`)
    const waiting = new Set<string>()
    set.forEach((face) => {
      const family = familyKey(face.family)
      if (!fresh.includes(family)) return
      if (face.status === 'loaded') st.loaded.add(face)
      else waiting.add(family)
    })
    st.probes.add(fresh.filter((f) => !waiting.has(f)))
  })
  return {
    gen,
    ready(stacks) {
      const list = [...stacks]
      for (const s of list) for (const fam of fontFamilies(s)) st.watch.add(fam)
      if (!declared.length || !fontSet()) return true
      let ok = true
      for (const d of fontsFor(declared, list)) {
        const f = faces.get(fontKey(d))
        // declared a moment ago: the viewer holds it after this render, and that renders again
        if (!f) {
          ok = false
          continue
        }
        loadFont(f)
        if (f.state === 'idle' || f.state === 'loading') ok = false
        // what is measured now is measured without it: when it arrives, it is measured again
        else if (f.state === 'timeout' && f.face) st.late.add(f.face)
      }
      return ok
    },
  }
}

/**
 * The host's fonts the page has loaded, in another document too (the print frame): its text breaks as the page's
 * does. They start loading; the document's `fonts.ready` tells when they are there.
 */
export function copyFonts(doc: Document) {
  const W = doc.defaultView as (Window & typeof globalThis) | null
  if (!W?.FontFace || !doc.fonts) return
  for (const f of faces.values()) {
    if (f.state !== 'loaded' || f.data === undefined) continue
    try {
      const face = new W.FontFace(faceFamily(f.src.family), f.data, faceDescriptors(f.src))
      doc.fonts.add(face)
      face.load().catch(() => {})
    } catch {
      // as on the page: the text is shown in the next font of its list
    }
  }
}
