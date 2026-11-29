# Design notes for the HTML report

The HTML report follows the DXC Luxoft design system. This note records which of the available design-system versions was used and why, what was taken from it, and two things about the supplied assets that someone should follow up.

## The three design-system versions

Three versions were available when the report was built.

The first is the DXC presentation identity, taken from the DACH Town Hall deck of October 2026. It is a system for slides: a fixed 1152 by 648 canvas, headlines in upper-case GT Standard Bold, no shadows, and a rule that the coral accent is never used for text on the cream background. It is the right source for a deck about the inventory and the wrong one for a data-dense page that scrolls, so it was not applied to the report. Its rule about coral text was adopted anyway, since it is a contrast rule and holds for any medium: the report uses Melon for rules, bars and badges and never for running text on Canvas.

The second is the DXC Technology parent system. It shares its tokens with the Luxoft system and carries the parent DXC marks. It was not applied either: the report has one brand, and that is the Luxoft one.

The third is the DXC Luxoft system, with the co-brand lockup. It is the one the report uses. The logo in the header is that official lockup, unchanged; everything the report says in words says Luxoft, in the eyebrow, in the footer and in the file's metadata.

## What was taken from the system

Colour: Canvas (#F6F3F0) as the page background, Midnight Blue (#0E1020) for text and for the header band, Melon (#FF7E51) and Royal (#004AAC) as accents, with the neutral and tint steps the system defines. Severity is shown with the system's badge tones: warm for high, gold for medium, the informational blue for low, and neutral grey for the highlight rules carried over from Excel. Colour is never the only carrier of meaning; every badge has its word.

Type: GT Standard L Extended for the display sizes and Inter for everything else, with the system's eyebrow style, an upper-case label preceded by a short melon rule, above each heading.

Components: the card, the pill button in its filled and outlined forms, the badge, the input field and the data table, with the system's radii and spacing scale. The header band has the gradient hairline along its top edge. There are no icons anywhere, which is a rule of the system and also keeps the file free of an icon font.

Footer: the tool name and version, and the sensitivity label when one was asked for. There is no copyright line; the fork is a personal project under the upstream MIT licence.

## The typeface licence

GT Standard L Extended is licensed, and the licence terms for embedding it in a file that is handed to clients were not available when the fork was built. The font files are therefore not in the repository. If they are placed in `Modules/Private/3.ReportingFunctions/HtmlReport/fonts/` with the names `GT-Standard-*.otf`, the report embeds them; if not, headings fall back to Inter. The pattern is in `.gitignore`, and the release script leaves the files out unless `-IncludeBrandFont` is given. Someone who can read the licence should decide whether embedding is allowed, and until then client-facing reports are better produced without it.

Inter is included under the SIL Open Font License, with the licence text next to the font file, in a variable-weight file reduced to the Latin range.

## The logo file

The DXC Luxoft lockup supplied with the design system, `dxc-luxoft-color-horizontal.svg`, renders solid black. The file refers to two style classes for its fills, and the style block that defines them is missing from the file. The parent DXC mark in the same system is intact and shows the intended fills: the radial gradient for the mark and Midnight Blue for the lettering. The copy in this repository has those fills written back as attributes on the shapes, which is what the missing style block would have applied. The geometry was not touched.

This is a reconstruction from the sibling file and not the brand team's original. The design system should be given a corrected export, and the copy here replaced with it.

## Open questions from the design systems

Two of the design-system READMEs ask for things that would improve them and that only the brand team can supply. The Luxoft system asks for an official export of the DXC icon set. The parent system notes that the icons in the brand PowerPoint were not unpacked and that the brand guidelines PDF was too large to process, and asks for the icons as files and for a smaller PDF. Neither affects the report, which uses no icons.

## Accessibility

Contrast was measured in Chrome on six views of a sample report: the overview, an inventory sheet, the Findings, Collection gaps and Changes sheets, and the row panel. Every text element with an opaque colour was compared with the background behind it against the WCAG 2.1 AA thresholds of 4.5:1 for body text and 3:1 for large text. The first measurement failed in two places, both of them design-system tokens used for secondary text: Gray 500 on Canvas gave 4.1:1 and Gray 400 on white gave 2.5:1. The report now uses one darker grey, #6B665F, for secondary text, which gives 5.2:1 on Canvas, and all six views pass. This is a deliberate departure from the palette and is commented in the template; the brand team may want to look at the same two tokens in the design system itself. The semi-transparent text in the dark header band was not part of the measurement.

The page can be used from the keyboard. Navigation links, buttons, the filter field, every column header and every table row are in the tab order; Enter or Space on a row opens the panel and Escape closes it. Tables are real tables with header cells.

That is the extent of what was checked. The report has not been tried with a screen reader and has not had an accessibility audit.
