/** A cell's checkbox, in the color of its text and as high as its font (grid and web page) */
export function CellBox({ on, size, label, onTurn }: { on: boolean; size: number; label: string; onTurn?: (e: React.MouseEvent) => void }) {
  return (
    <span className="de-check" role="checkbox" aria-checked={on} aria-label={label} aria-readonly={!onTurn || undefined} onClick={onTurn}>
      <svg viewBox="0 0 16 16" width={size} height={size} aria-hidden>
        <rect x="1" y="1" width="14" height="14" rx="2" fill="none" stroke="currentColor" strokeWidth="1.5" />
        {on && <path d="M4 8.5l2.7 2.7L12 5.3" fill="none" stroke="currentColor" strokeWidth="2" />}
      </svg>
    </span>
  )
}

/** the side of the square: the font's size, a little more */
export const boxSize = (fontPx: number) => Math.round(fontPx * 1.1)
