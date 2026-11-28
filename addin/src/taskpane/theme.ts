/**
 * Elgwaily Kamal brand identity v2.0 applied to the pane and dashboard: navy as the anchor,
 * white and light grey for room, Cormorant Garamond headings over Inter text.
 * (Brand folder on SharePoint: 6. Branding / Brand v2.0 / EK_Brand_Identity_v2.0.md.)
 */
import { createDarkTheme, createLightTheme, type BrandVariants, type Theme } from "@fluentui/react-components";

export const BRAND = {
  navy: "#16324F",
  ink: "#0B3042",
  white: "#FFFFFF",
  lightGrey: "#F1F3F5",
  fog: "#DAE0E8",
  slate: "#9AA1A8",
  rule: "#C9CDD2",
  body: "#333333",
  secondary: "#5F656B",
  steel: "#6A93BD",
  terracotta: "#B37660",
  // Dark mode (website palette, inverted)
  darkPage: "#0C1826",
  darkBand: "#1C3A5C",
  darkText: "#D5DCE3",
};

export const HEADING_FONT = "'Cormorant Garamond', Georgia, 'Times New Roman', serif";
export const BODY_FONT = "Inter, 'Segoe UI', -apple-system, BlinkMacSystemFont, Arial, sans-serif";

// A ramp around navy: 80 is the brand colour itself, lighter steps head towards steel blue and fog.
const ramp: BrandVariants = {
  10: "#03080D",
  20: "#07121C",
  30: "#0B1C2C",
  40: "#0F2439",
  50: "#122A43",
  60: "#142E49",
  70: "#15304C",
  80: BRAND.navy,
  90: "#2A4766",
  100: "#3F5B79",
  110: "#55718E",
  120: BRAND.steel,
  130: "#8EABCB",
  140: "#B0C4DA",
  150: "#D0DCE9",
  160: "#E9EFF5",
};

const fonts = { fontFamilyBase: BODY_FONT };

export const lightTheme: Theme = {
  ...createLightTheme(ramp),
  ...fonts,
  colorNeutralForeground1: BRAND.body,
  colorNeutralForeground2: BRAND.body,
  colorNeutralForeground3: BRAND.secondary,
  colorNeutralStroke1: BRAND.rule,
  colorNeutralStroke2: BRAND.rule,
  colorNeutralBackground2: BRAND.lightGrey,
  colorNeutralBackground3: BRAND.lightGrey,
};

const dark = createDarkTheme(ramp);
export const darkTheme: Theme = {
  ...dark,
  ...fonts,
  colorNeutralBackground1: BRAND.darkPage,
  colorNeutralBackground2: "#122235",
  colorNeutralBackground3: "#122235",
  colorNeutralForeground1: BRAND.darkText,
  colorNeutralForeground2: BRAND.darkText,
  colorNeutralForeground3: "#9FB0C2",
  colorNeutralStroke1: "#2B4460",
  colorNeutralStroke2: "#2B4460",
  colorBrandBackground: BRAND.darkBand,
  colorBrandBackgroundHover: "#24486F",
  colorBrandBackgroundPressed: "#183350",
  colorCompoundBrandBackground: BRAND.steel,
  colorCompoundBrandBackgroundHover: "#8EABCB",
  colorCompoundBrandBackgroundPressed: "#55718E",
  colorBrandForeground1: "#8EABCB",
  colorBrandForegroundLink: "#8EABCB",
  colorBrandStroke1: BRAND.steel,
  colorCompoundBrandStroke: BRAND.steel,
};
