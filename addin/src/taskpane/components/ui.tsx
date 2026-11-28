import * as React from "react";
import { makeStyles, mergeClasses, tokens, Tooltip } from "@fluentui/react-components";
import { BRAND, HEADING_FONT } from "../theme";

/**
 * Small shared pieces of the redesigned pane: explained labels ("pills"), an info dot,
 * figure tiles and section headings. Every pill and info dot carries a plain-language
 * tooltip, shown on hover, on keyboard focus and on tap.
 */
const useStyles = makeStyles({
  pill: {
    display: "inline-flex",
    alignItems: "center",
    borderRadius: "999px",
    padding: "1px 9px",
    fontSize: tokens.fontSizeBase200,
    lineHeight: "18px",
    fontWeight: tokens.fontWeightMedium,
    whiteSpace: "nowrap",
    border: "1px solid transparent",
    cursor: "help",
    ":focus-visible": { outline: `2px solid ${tokens.colorBrandStroke1}`, outlineOffset: "1px" },
  },
  solid: { backgroundColor: tokens.colorBrandBackground, color: BRAND.white },
  steel: { backgroundColor: BRAND.steel, color: BRAND.white },
  soft: { backgroundColor: tokens.colorNeutralBackground3, color: tokens.colorNeutralForeground1, border: `1px solid ${tokens.colorNeutralStroke2}` },
  warn: { backgroundColor: "transparent", color: BRAND.terracotta, border: `1px solid ${BRAND.terracotta}` },
  outline: { backgroundColor: "transparent", color: tokens.colorNeutralForeground3, border: `1px solid ${tokens.colorNeutralStroke2}` },
  info: {
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    width: "16px",
    height: "16px",
    marginLeft: "4px",
    borderRadius: "50%",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    color: tokens.colorNeutralForeground3,
    backgroundColor: "transparent",
    fontSize: "11px",
    fontWeight: tokens.fontWeightSemibold,
    fontFamily: "inherit",
    lineHeight: 1,
    padding: 0,
    cursor: "help",
    verticalAlign: "middle",
    flexShrink: 0,
    ":hover": { color: tokens.colorBrandForeground1 },
    ":focus-visible": { outline: `2px solid ${tokens.colorBrandStroke1}`, outlineOffset: "1px" },
  },
  tiles: { display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "8px", marginBottom: "10px" },
  tile: {
    backgroundColor: tokens.colorNeutralBackground3,
    borderRadius: tokens.borderRadiusMedium,
    padding: "8px 10px",
    cursor: "help",
    ":focus-visible": { outline: `2px solid ${tokens.colorBrandStroke1}`, outlineOffset: "1px" },
  },
  // Lining numerals: the typeface's default old-style "1" reads as a capital I.
  figure: { fontFamily: HEADING_FONT, fontSize: "28px", lineHeight: "30px", fontWeight: 600, fontVariantNumeric: "lining-nums", color: tokens.colorNeutralForeground1 },
  tileLabel: {
    fontSize: "11px",
    letterSpacing: "0.08em",
    textTransform: "uppercase",
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground3,
  },
  heading: {
    fontFamily: HEADING_FONT,
    fontVariantNumeric: "lining-nums",
    fontWeight: 600,
    fontSize: "19px",
    lineHeight: "24px",
    margin: "10px 0 2px",
    color: tokens.colorNeutralForeground1,
    display: "flex",
    alignItems: "center",
  },
});

export type PillTone = "solid" | "steel" | "soft" | "warn" | "outline";

/** A short label with an explanation behind it. */
export function Pill({ tone = "outline", tip, children }: { tone?: PillTone; tip: string; children: React.ReactNode }) {
  const s = useStyles();
  return (
    <Tooltip content={tip} relationship="description" withArrow>
      <span tabIndex={0} className={mergeClasses(s.pill, s[tone])}>
        {children}
      </span>
    </Tooltip>
  );
}

/** A small "i" that explains the thing next to it. */
export function Info({ tip, label = "More information" }: { tip: string; label?: string }) {
  const s = useStyles();
  return (
    <Tooltip content={tip} relationship="description" withArrow>
      <button type="button" className={s.info} aria-label={label}>
        i
      </button>
    </Tooltip>
  );
}

/** Wraps any control with an explanation shown on hover or focus. */
export function Tip({ tip, children }: { tip: string; children: React.ReactElement }) {
  return (
    <Tooltip content={tip} relationship="description" withArrow>
      {children}
    </Tooltip>
  );
}

export interface Figure {
  label: string;
  value: number | string;
  tip: string;
}

/** Three headline figures across the top of a list. */
export function Figures({ items }: { items: Figure[] }) {
  const s = useStyles();
  return (
    <div className={s.tiles}>
      {items.map((f) => (
        <Tooltip key={f.label} content={f.tip} relationship="description" withArrow>
          <div className={s.tile} tabIndex={0}>
            <div className={s.figure}>{f.value}</div>
            <div className={s.tileLabel}>{f.label}</div>
          </div>
        </Tooltip>
      ))}
    </div>
  );
}

export function SectionHeading({ children, tip }: { children: React.ReactNode; tip?: string }) {
  const s = useStyles();
  return (
    <div className={s.heading}>
      {children}
      {tip && <Info tip={tip} />}
    </div>
  );
}
