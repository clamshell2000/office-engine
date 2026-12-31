import { flushSync } from 'react-dom'

/** what a reader acts on the page with */
const ACTS = ['pointerdown', 'keydown', 'beforeinput', 'compositionstart', 'cut', 'copy', 'paste', 'drop']

/** the longest a page is behind, in ms */
const LONGEST = 100

/**
 * A page that may be behind its document after a collaborator changed it. What a reader does on such a page (a caret
 * put or moved, a key) is read as a place of the document as it is, and the caret taken before it was then put back
 * over it: typing went elsewhere. So a change is drawn in the task that made it, not in a later one of React's. With
 * more changes waiting (a copy that comes back takes in hundreds) they are drawn together, before anything the
 * reader does, and never later than `LONGEST`: the last of them may change nothing here, or be refused.
 */
export class Behind {
  behind = false
  private timer?: ReturnType<typeof setTimeout>

  constructor(private redraw: () => void) {}

  /** the document changed; `more`: it is about to change again */
  changed(more?: boolean) {
    if (!more) return this.draw()
    if (this.behind) return
    this.behind = true
    this.timer = setTimeout(this.draw, LONGEST)
    // (the window's, on the way down: before whatever on the page takes it)
    for (const type of ACTS) globalThis.window?.addEventListener(type, this.draw, true)
  }

  private draw = () => {
    if (this.behind) for (const type of ACTS) globalThis.window?.removeEventListener(type, this.draw, true)
    this.behind = false
    clearTimeout(this.timer)
    flushSync(this.redraw)
  }
}
