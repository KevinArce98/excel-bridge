---
name: excel-bridge
description: Read and write styled .xlsx in the browser and Node, weighed on a calibration-lab balance.
colors:
  bench: "#F4F5F3"
  bench-recess: "#EAECE9"
  panel: "#FBFBFA"
  steel: "#C9CDD1"
  steel-soft: "#DFE2E3"
  ink: "#16191C"
  ink-2: "#3A4046"
  ink-3: "#5A6168"
  stable-green: "#22C55E"
  green-text: "#137539"
  green-wash: "#E3F3E8"
  amber-text: "#A3520A"
  amber-wash: "#FBF1E2"
  readout: "#101315"
  readout-rule: "#2C3237"
  readout-ink: "#EEF1EF"
  readout-mid: "#B4BCC2"
  readout-dim: "#858D94"
  weight-edge: "#9AA1A8"
  weight-body: "#D7DBDE"
  weight-shine: "#F1F2F3"
  slip-paper: "#FDFDFB"
  housing: "#121416"
  housing-recess: "#0E1011"
  housing-panel: "#191C1F"
  housing-steel: "#343A40"
  housing-steel-soft: "#262A2E"
  housing-ink: "#ECEEED"
  housing-ink-2: "#C0C6CB"
  housing-ink-3: "#959CA3"
  housing-green-text: "#4ADE80"
  housing-green-wash: "#14261B"
  housing-amber-text: "#F2B45A"
  housing-amber-wash: "#2A2115"
  housing-readout: "#0A0B0C"
typography:
  readout:
    fontFamily: "Barlow, DIN Alternate, Bahnschrift, sans-serif"
    fontSize: "clamp(5.4rem, 12.4vw, 12rem)"
    fontWeight: 700
    lineHeight: 0.86
    letterSpacing: "-0.03em"
    fontFeature: "'tnum' 1, 'lnum' 1"
  display:
    fontFamily: "Barlow, DIN Alternate, Bahnschrift, sans-serif"
    fontSize: "clamp(2.4rem, 3.7vw, 3.35rem)"
    fontWeight: 700
    lineHeight: 1.03
    letterSpacing: "-0.014em"
  headline:
    fontFamily: "Barlow, DIN Alternate, Bahnschrift, sans-serif"
    fontSize: "clamp(1.9rem, 3.2vw, 2.8rem)"
    fontWeight: 700
    lineHeight: 1.04
    letterSpacing: "-0.012em"
  title:
    fontFamily: "Barlow, DIN Alternate, Bahnschrift, sans-serif"
    fontSize: "1.65rem"
    fontWeight: 600
    lineHeight: 1.15
    letterSpacing: "-0.005em"
  body:
    fontFamily: "Public Sans, system-ui, -apple-system, Segoe UI, sans-serif"
    fontSize: "16px"
    fontWeight: 400
    lineHeight: 1.6
  prose:
    fontFamily: "Public Sans, system-ui, -apple-system, Segoe UI, sans-serif"
    fontSize: "16.5px"
    fontWeight: 400
    lineHeight: 1.7
  label:
    fontFamily: "Barlow, DIN Alternate, Bahnschrift, sans-serif"
    fontSize: "12px"
    fontWeight: 600
    lineHeight: 1.3
    letterSpacing: "0.14em"
  nav:
    fontFamily: "Barlow, DIN Alternate, Bahnschrift, sans-serif"
    fontSize: "14px"
    fontWeight: 600
    letterSpacing: "0.12em"
  wordmark:
    fontFamily: "JetBrains Mono, ui-monospace, SFMono-Regular, Menlo, monospace"
    fontSize: "19px"
    fontWeight: 800
    letterSpacing: "-0.03em"
  code:
    fontFamily: "JetBrains Mono, ui-monospace, SFMono-Regular, Menlo, monospace"
    fontSize: "13.5px"
    fontWeight: 400
    lineHeight: 1.75
rounded:
  hairline: "2px"
  inline: "4px"
  chip: "6px"
  key: "8px"
  window: "10px"
  frame: "12px"
  panel: "14px"
  housing: "20px"
  round: "999px"
spacing:
  gutter: "clamp(18px, 4vw, 56px)"
  wrap: "1280px"
  key-gap: "10px"
  row: "12px 16px"
  section: "clamp(72px, 9vw, 128px)"
components:
  button-primary:
    backgroundColor: "{colors.ink}"
    textColor: "{colors.bench}"
    typography: "{typography.nav}"
    rounded: "{rounded.key}"
    padding: "0 22px"
    height: "48px"
  button-primary-hover:
    backgroundColor: "{colors.ink-2}"
  button-line:
    backgroundColor: "transparent"
    textColor: "{colors.ink}"
    rounded: "{rounded.key}"
    padding: "0 22px"
    height: "48px"
  button-line-hover:
    backgroundColor: "{colors.bench-recess}"
  export-key:
    backgroundColor: "{colors.bench}"
    textColor: "{colors.ink}"
    rounded: "{rounded.key}"
    padding: "10px 12px 11px"
    height: "64px"
  export-key-selected:
    backgroundColor: "{colors.panel}"
  readout-window:
    backgroundColor: "{colors.readout}"
    textColor: "{colors.readout-ink}"
    typography: "{typography.readout}"
    rounded: "{rounded.frame}"
  balance-housing:
    backgroundColor: "{colors.panel}"
    rounded: "{rounded.housing}"
    padding: "clamp(16px, 2vw, 26px)"
  code-window:
    backgroundColor: "{colors.readout}"
    textColor: "{colors.readout-ink}"
    typography: "{typography.code}"
    rounded: "{rounded.window}"
    padding: "18px 20px 20px"
  find-field:
    backgroundColor: "{colors.panel}"
    textColor: "{colors.ink}"
    rounded: "{rounded.key}"
    height: "36px"
    width: "clamp(170px, 18vw, 250px)"
  icon-button:
    backgroundColor: "{colors.panel}"
    textColor: "{colors.ink-2}"
    rounded: "{rounded.round}"
    size: "36px"
  docs-sheet:
    backgroundColor: "{colors.panel}"
    textColor: "{colors.ink-2}"
    typography: "{typography.prose}"
    rounded: "{rounded.panel}"
    padding: "clamp(28px, 4.4vw, 60px) clamp(22px, 5vw, 68px)"
  callout:
    backgroundColor: "{colors.bench}"
    rounded: "{rounded.window}"
    padding: "14px 20px 6px"
  callout-breaking:
    backgroundColor: "{colors.amber-wash}"
  measured-table-head:
    backgroundColor: "{colors.bench-recess}"
    textColor: "{colors.ink-3}"
    typography: "{typography.label}"
    padding: "11px 14px"
  glp-slip:
    backgroundColor: "{colors.slip-paper}"
    textColor: "{colors.ink}"
    rounded: "{rounded.hairline}"
    padding: "16px 18px 18px"
    width: "min(100%, 360px)"
  toast:
    backgroundColor: "{colors.ink}"
    textColor: "{colors.bench}"
    rounded: "{rounded.window}"
    padding: "12px 18px"
---

# Design System: excel-bridge

## Overview

**Creative North Star: "The Calibration Bench"**

excel-bridge is weighed, not described. Every surface is the front of an analytical balance on a lab bench: pale bench white, steel hairlines, graphite ink, and one dark readout window where the numbers live in tabular digits. The library's size is the reading; the page's job is to let it settle. The docs are the same instrument's calibration procedure: numbered clauses, measured tables, NOTE and LIMIT boxes on a single sheet.

The system is minimalist through restraint, not emptiness. Density lives in the measured parts (certificate strip, tables, keys); everything else is air and hairlines. Depth comes from tone and 1px rules, never from lift. Green is a lamp, not a paint: it marks what is stable, selected or current, and the wordmark's "bridge". The light bench and the dark graphite housing are one instrument in two lighting conditions; the readout stays dark in both.

Confirmed rejections from the build: no dev-library hero (centred headline, install pill, feature-card row), no dark-SaaS glow, no glass, no gradients, no feature-card grids.

**Key Characteristics:**
- Bench white or graphite housing ground, steel hairlines, graphite ink.
- An always-dark readout window with tabular Barlow digits.
- Green as an indicator lamp and selection mark, never as a surface fill.
- Engraved Barlow caps for instrument labels; Public Sans for prose; JetBrains Mono for wordmark, code and measurement data.
- Graduation ticks as the rule language (masthead, weight baseline, bar columns, docs `hr`).
- Flat: hairlines only. The GLP slip and the toast are the only shadowed objects.

## Colors

A near-neutral lab palette (bench white, steel, graphite) with a single green lamp and a narrow amber for limits; every role has a light-bench and a graphite-housing value, switched by `data-theme` and `prefers-color-scheme`.

### Primary
- **Stable Green** (stable-green): the lit STABLE indicator, the selected-state underline on keys, tabs and package-manager switches, the current dot in the docs rail and TOC, text selection, and the brand mark's lamp. Identical in both themes.
- **Lab Green Text** (green-text; housing-green-text in dark): green as text and strokes on the bench, chosen for AA contrast: the wordmark's "bridge", links, the TIP callout name, the excel-bridge weight outline, copied-state confirmation.
- **Green Wash** (green-wash; housing-green-wash in dark): search-hit highlight and the excel-bridge column in the comparison table. The only green area tint.

### Secondary
- **Limit Amber** (amber-text; housing-amber-text in dark): LIMIT, WARNING and BREAKING callout names, "PRO ONLY" and caveat marks in tables, the error toast.
- **Amber Wash** (amber-wash; housing-amber-wash in dark): BREAKING callouts and the release-channel note bar.

### Neutral
- **Bench White** (bench) / **Graphite Housing** (housing): page ground.
- **Bench Recess** (bench-recess) / housing-recess: table heads, hover fills, inline code.
- **Panel** (panel) / housing-panel: raised instrument faces: balance housing, docs sheet, install field, search, icon buttons.
- **Steel Hairline** (steel) / housing-steel: every border and graduation tick. **Soft Steel** (steel-soft) / housing-steel-soft: row dividers inside tables.
- **Graphite Ink** (ink, ink-2, ink-3) / housing-ink set: headings, body, and engraved labels and metadata, in that order.
- **Readout** (readout; housing-readout in dark) with **readout-rule**, **readout-ink**, **readout-mid**, **readout-dim**: the balance display, code windows, tab bars and the certificate strip. Always dark.
- **Weight Steel** (weight-edge, weight-body, weight-shine): the drawn calibration cylinders only.
- **Slip Paper** (slip-paper): the printed GLP slip only.

### Named Rules
**The Lamp Rule.** Stable Green marks a state (stable, selected, current) or the wordmark. It is a 2-3px underline, an 11px dot, a stroke or a wash; it never fills a button, a panel or a section.

**The Always-Dark Readout Rule.** Readouts, code windows and the certificate strip use the readout ramp in both themes. Never invert a readout to light.

## Typography

**Display Font:** Barlow (with DIN Alternate, Bahnschrift fallback)
**Body Font:** Public Sans (with system-ui fallback)
**Label/Mono Font:** JetBrains Mono (with ui-monospace fallback)

All three are self-hosted through Fontsource (Barlow 400-700, Public Sans 400-700, JetBrains Mono 400, 500, 800). No webfont CDN.

**Character:** Barlow's DIN lineage reads as engraved instrument lettering and gives the readout its industrial digits; Public Sans keeps prose plain and civic; JetBrains Mono carries anything that is literal: the wordmark, code, file names, measurement records.

### Hierarchy
- **Readout** (700, clamp(5.4rem, 12.4vw, 12rem), 0.86, tabular and lining figures): the balance reading only. A small variant (clamp(3.6rem, 6vw, 5.4rem)) sits on secondary scales.
- **Display** (700, clamp(2.4rem, 3.7vw, 3.35rem), 1.03): the landing H1. The closing line scales up to clamp(2.6rem, 5.4vw, 4.6rem); docs H1 is clamp(2.2rem, 3.6vw, 3rem).
- **Headline** (700, clamp(1.9rem, 3.2vw, 2.8rem), 1.04): landing section heads, sitting on a full-width ink rule.
- **Title** (600, 1.65rem, 1.15): docs clauses, auto-numbered with a tabular counter in ink-3; H3 at 1.22rem, H4 at 1.04rem.
- **Body** (400, 16px, 1.6) and **Prose** (400, 16.5px, 1.7, max 70ch): landing copy and docs reading.
- **Label** (600, 12px, 0.12-0.18em tracking, uppercase): engraved instrument labels: indicator, method line, table heads, code window names, callout names, tabs. Nav uses the same voice at 14px.
- **Wordmark** (JetBrains Mono 800, 19px, -0.03em): lowercase `excel-bridge`, the dash in ink-3, "bridge" in green text.

### Named Rules
**The Engraving Rule.** Uppercase tracked Barlow is for labels that name a control or a measured quantity. It never sits above a heading as a kicker.

**The Tabular Rule.** Any number that is compared (readouts, KB values, table cells, clause numbers) uses tabular figures.

## Layout

A 1280px wrap with a fluid gutter (clamp(18px, 4vw, 56px)). The landing first view is an asymmetric two-column bench (0.82fr copy, 1.18fr balance) with the weight set on a graduated baseline and a full-bleed certificate strip beneath. Sections open with a two-column head (title left, explanation right) on a 1px ink rule, spaced clamp(72px, 9vw, 128px). Docs use a three-column shell (236px rail, fluid sheet, 200px TOC, max 1400px), dropping the TOC at 1180px, folding the rail at 900px and making the sheet full-bleed at 640px. Export keys run five across, three at 1100px. The masthead is sticky, 64px, with a graduation scale as its bottom edge. Spacing is rhythm-by-role rather than a numeric scale: 10-12px within controls, 16-26px within instruments, section clamps between them.

## Elevation & Depth

Flat. The housing, sheet, keys, tables and windows carry no box-shadow; depth is tonal (bench, panel, recess, dark readout) and drawn with 1px steel hairlines. Inset 2-3px green box-shadows are used as selection underlines, not elevation, and the readout carries a 1px inset rule.

### Shadow Vocabulary
- **Slip paper** (`box-shadow: 0 1px 2px rgba(22, 25, 28, 0.12), 0 14px 28px -18px rgba(22, 25, 28, 0.45)`): the printed GLP slip, a loose object resting on the bench.
- **Toast** (`box-shadow: 0 10px 30px -12px rgba(0, 0, 0, 0.5)`): the transient status toast floating above the page.

### Named Rules
**The Hairline Rule.** Instruments are bolted to the bench: hairlines only. Only free objects (the slip, the toast) cast a shadow.

## Shapes

Machined, softly radiused corners that grow with the object: 4px inline code and focus rings, 6px copy chips, 8px keys, buttons and search, 10px code windows, callouts, tables and install field, 12px readout and frames, 14px docs sheet, 20px balance housing. Circles are reserved for icon buttons, indicator lamps and rail dots; the language switch is a full pill. The GLP slip is near-square (2px) because it is paper. Graduation ticks (1px every 8px, major every 40px) are the recurring geometry.

## Components

### Buttons
Engraved, compact and decisive.
- **Shape:** key radius (8px), 48px tall, Barlow 600 16px with 0.04em tracking.
- **Primary:** ink fill, bench text, 1px ink border; hover steps to ink-2.
- **Line:** transparent with an ink border; hover fills bench-recess.
- **Quiet:** borderless ink-2 text; hover fills bench-recess.
- **Focus:** 2px green-text outline, 3px offset. Disabled at 45% opacity.

### Export Keys (signature)
Five weighing keys under the readout. Bench fill, steel hairline, 8px radius, 64px tall, mono name over an engraved KB value. Hover darkens the border to ink-3; selected switches to panel fill, ink border and a 3px green inset underline. Pressing one re-weighs: digits roll and settle over 640ms on the expo-out ease, the lamp dims to graphite while settling and lights green when stable. Reduced motion jumps straight to the value.

### Balance and Readout (signature)
A panel housing (20px radius, steel hairline) holding a dark readout window: STABLE lamp and engraved label, right-aligned tabular digits with a KB unit in readout-mid, and a method line under a readout hairline.

### Weight Set
Steel cylinders drawn in SVG, sized by true volume, standing on an ink baseline with a graduation scale. The excel-bridge weight takes a 2px green-text outline and green label.

### Certificate Strip
Full-bleed readout band of mono key/value pairs (12px), dim keys, readout-ink values, engraved title.

### Inputs / Fields
- **Find field:** panel fill, steel hairline, 8px radius, 36px tall, search icon and `/` kbd; focus-within darkens the border to ink-3. Collapses to a 36px circle under 760px and expands to a fixed bar when opened. Results float in a 12px-radius panel without shadow.
- **Install field:** ink-bordered panel with npm/pnpm/yarn/bun switches (engraved, green underline when checked) and a mono command with a copy key.

### Navigation
Engraved uppercase Barlow 14px links in ink-2; hover gains a steel underline, current page a 2px green underline. Wordmark left; find, language pill and theme toggle right. Docs rail: 7px hollow dot per link, filled green when current. TOC: numbered entries on a steel left rule, current marked by a green dot.

### Code Windows and Tabs
Readout fill, 10px radius, engraved name and copy chip in a caption bar over a readout hairline, 13.5px mono at 1.75. Tab bars share the readout fill; the selected tab gets a 2px green underline.

### Docs Sheet, Callouts and Tables
The sheet is a single panel (14px radius, steel hairline) holding numbered clauses. Callouts are bench-filled 10px boxes with an engraved name: TIP in green text, LIMIT, WARNING and BREAKING in amber, BREAKING on amber wash. Measured tables: steel frame, bench-recess engraved head, soft-steel row dividers, right-aligned tabular numbers; bar columns draw ink bars over graduation ticks, competitors in steel.

### GLP Slip
A printed weighing record: slip paper, 2px radius, mono 12.5px, dashed rules between head, fields and net weight. Feeds in over 1s with a top-down clip reveal.

## Do's and Don'ts

### Do:
- **Do** keep the readout, code windows and certificate strip on the readout ramp in both themes.
- **Do** use green-text (#137539 on the bench, #4ADE80 on the housing) for green words and strokes; keep stable-green for lamps, dots and underlines.
- **Do** draw rules as 1px steel hairlines or graduation ticks.
- **Do** set compared numbers in tabular figures and state the method beside any measured size.
- **Do** honour reduced motion: the settle jumps to the value, the slip appears without feeding.

### Don't:
- **Don't** add box-shadow to the housing, sheet, keys, cards or tables; only the GLP slip and the toast cast shadows.
- **Don't** fill buttons, panels or sections with green.
- **Don't** put engraved uppercase labels above headings as kickers.
- **Don't** use glow, glass, gradients or feature-card grids.
- **Don't** invert the readout to a light window in the light theme.
