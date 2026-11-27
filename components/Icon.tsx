import type { LucideIcon } from "lucide-react";

interface IconProps {
  icon: LucideIcon;
  size?: 16 | 20;
  className?: string;
}

/** One icon wrapper so size and stroke width stay consistent everywhere. */
export function Icon({ icon: Glyph, size = 16, className }: IconProps) {
  return (
    <Glyph
      aria-hidden="true"
      className={className}
      focusable="false"
      size={size}
      strokeWidth={1.75}
    />
  );
}
