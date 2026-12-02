// SharePoint version, "תעסוקה": the hover card of the occupancy graph (a bar, or a drag's line).
import type React from 'react';
import { type ReactNode, useLayoutEffect, useState } from 'react';

export interface Tip {
  x: number;
  y: number;
  content: ReactNode;
  bad?: boolean;
}

/** The hover card of the graph (a bar, or a drag's line), with a state of its own - see `tipControl`. */
export function GraphTip({ control }: { control: React.RefObject<((tip: Tip | null) => void) | null> }) {
  const [tip, setTip] = useState<Tip | null>(null);
  useLayoutEffect(() => {
    control.current = setTip;
    return () => {
      control.current = null;
    };
  }, [control]);
  if (!tip) return null;
  return (
    <div
      className={`location-tip occ-tip${tip.bad ? ' is-bad' : ''}`}
      role="tooltip"
      style={{ top: tip.y + 16, left: Math.max(8, Math.min(tip.x + 14, window.innerWidth - 300)) }}
    >
      {tip.content}
    </div>
  );
}
