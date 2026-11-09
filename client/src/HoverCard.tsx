import { type ReactNode, useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { safeColor } from './colors';
import { RANGE_DASH } from './dates';
import type { CardContent } from './legend';
import { EventIcon } from './IconField';

const GAP = 6;
const EDGE = 8;

/**
 * The card shown at once when the pointer is over an event (month view and yearly graph). It is
 * drawn over everything, also over the calendar's "+N" box, beside the event: under it and aligned
 * to its right edge, above it when there is no room below, and always inside the window. Scrolling,
 * dragging or clicking closes it.
 */
export function useHoverCard() {
  const [shown, setShown] = useState<{ content: CardContent; anchor: DOMRect; element: Element } | null>(null);
  const show = useCallback(
    (content: CardContent, element: Element) => setShown({ content, anchor: element.getBoundingClientRect(), element }),
    [],
  );
  // Only the card of the element left: the calendar may report leaving an event after the pointer
  // has already entered the next one.
  const hide = useCallback((element: Element) => setShown((current) => (current?.element === element ? null : current)), []);

  useEffect(() => {
    if (!shown) return;
    // A press starts a click or a drag.
    const close = () => setShown(null);
    window.addEventListener('scroll', close, true);
    window.addEventListener('pointerdown', close, true);
    window.addEventListener('wheel', close, true);
    window.addEventListener('blur', close);
    return () => {
      window.removeEventListener('scroll', close, true);
      window.removeEventListener('pointerdown', close, true);
      window.removeEventListener('wheel', close, true);
      window.removeEventListener('blur', close);
    };
  }, [shown]);

  const card = shown ? createPortal(<HoverCard content={shown.content} anchor={shown.anchor} />, document.body) : null;
  return { show, hide, card };
}

function HoverCard({ content, anchor }: { content: CardContent; anchor: DOMRect }) {
  const ref = useRef<HTMLDivElement>(null);
  // Placed once its size is known, before it is painted.
  useLayoutEffect(() => {
    const card = ref.current;
    if (!card) return;
    const width = card.offsetWidth;
    const height = card.offsetHeight;
    let left = anchor.right - width;
    if (left < EDGE) left = Math.min(anchor.left, window.innerWidth - width - EDGE);
    left = Math.max(EDGE, left);
    let top = anchor.bottom + GAP;
    if (top + height > window.innerHeight - EDGE) top = anchor.top - height - GAP;
    top = Math.max(EDGE, Math.min(top, window.innerHeight - height - EDGE));
    card.style.left = `${left}px`;
    card.style.top = `${top}px`;
    card.style.visibility = 'visible';
  }, [content, anchor]);

  const { owner } = content;
  const swatchClass = owner.swatch === 'unit' ? 'swatch' : owner.swatch === 'layer' ? 'swatch layer-swatch' : 'swatch holiday-swatch';
  const swatchStyle =
    owner.swatch === 'unit' ? { background: safeColor(owner.color) } : { ['--layer-color' as string]: safeColor(owner.color) };
  const path: ReactNode[] = [];
  owner.parts.forEach((part, index) => {
    if (index > 0) path.push(<span key={`sep${index}`} className="sep">›</span>);
    path.push(index === owner.parts.length - 1 ? <b key={index}>{part}</b> : <span key={index}>{part}</span>);
  });

  return (
    <div ref={ref} className="hovercard" role="tooltip" style={{ visibility: 'hidden' }}>
      <div className="hovercard-path">
        <span className={swatchClass} style={swatchStyle} />
        <EventIcon src={owner.icon} />
        {owner.prefix && <span className="hovercard-prefix">{owner.prefix}:</span>}
        {path}
      </div>
      <div className="hovercard-title">{content.title}</div>
      <div className="hovercard-row">
        <span>תאריך</span>
        {/* A range breaks only after its dash, never between a weekday and its date. */}
        <span>
          {content.dates.split(RANGE_DASH).map((end, i, ends) => (
            <span key={i}>
              {i > 0 && ' '}
              <span className="hovercard-nowrap">
                {end}
                {i < ends.length - 1 && RANGE_DASH.trimEnd()}
              </span>
            </span>
          ))}
        </span>
      </div>
      {content.time && (
        <div className="hovercard-row">
          <span>שעה</span>
          <span>{content.time}</span>
        </div>
      )}
      {content.category && (
        <div className="hovercard-row">
          <span>קטגוריה</span>
          <span>{content.category}</span>
        </div>
      )}
      {content.marks.length > 0 && (
        <div className="hovercard-marks">
          {content.marks.map((mark) => (
            <span key={mark.className}>
              <span className={mark.className} />
              {mark.label}
            </span>
          ))}
        </div>
      )}
    </div>
  );
}
