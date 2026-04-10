# Veridian Bridge

**Veridian Bridge** is a Node.js command-line utility that **migrates slide content** from a source PowerPoint file (`.pptx`) into a **destination template** while keeping the template’s theme, masters, and slide layouts. It works at the Office Open XML package level (ZIP + XML), not through the PowerPoint application API.

## What it does

- **Parses** source and template decks: slides, layouts, masters, themes, and relationships.
- **Maps** each source slide to an appropriate layout in the template using heuristics (cover handling for the first slide, allowed layout names, footer/date/slide-number–capable layouts where applicable, and filters for closing or excluded layout types).
- **Transfers** shapes, text, images, charts, and embedded objects, remapping relationship IDs and package paths so the output remains a valid `.pptx`.
- **Prepares** the output by clearing the template’s existing slides, optionally stripping decorative divider shapes from template layouts/masters, and rewriting `presentation.xml`, `[Content_Types].xml`, and slide relationship files.

## Requirements

- **Node.js** 18+ recommended (ES2020 target)
- **npm** (or compatible package manager)

## Installation

```bash
git clone <repository-url>
cd <project-directory>
npm install
```

## Usage

```bash
npm start -- --source <path/to/source.pptx> --template <path/to/template.pptx> --output <path/to/output.pptx>
```

Or, after `npm run build`:

```bash
node dist/index.js --source <source.pptx> --template <template.pptx> --output <output.pptx>
```

### Options

| Option | Description |
|--------|-------------|
| `-s, --source <path>` | Source presentation (required). |
| `-t, --template <path>` | Destination template `.pptx` (required). |
| `-o, --output <path>` | Output file path (required). |
| `--slide-range <range>` | Optional subset, e.g. `1-5`, `1,3,5`, `2-`. |

### Example

```bash
npx ts-node src/index.ts --source deck_old.pptx --template corporate_theme.pptx --output deck_migrated.pptx
```

## Behavior notes

- A **final “Thank you” / closing slide** may be omitted when it matches simple text heuristics and is the last slide in the source deck.
- **Layout selection** is driven by the template’s available layouts and the rules in `src/mapper.ts`; results depend on how the template is authored.
- **Complex decks** (heavy animations, SmartArt, uncommon OLE objects) may require manual review in PowerPoint after migration.

## Project layout

| Path | Role |
|------|------|
| `src/index.ts` | CLI entry, orchestration, slide filtering. |
| `src/parser.ts` | `.pptx` parsing and placeholder extraction. |
| `src/mapper.ts` | Source slide → destination layout mapping. |
| `src/transferrer.ts` | Per-slide XML transfer and shape handling. |
| `src/builder.ts` | Assembles final package, presentation metadata updates. |
| `src/mediaHandler.ts` | Media, chart, and embedding path / rId management. |
| `src/types.ts` | Shared types and OOXML constants. |

## Scripts

```bash
npm start    # Run CLI via ts-node
npm run build   # Compile TypeScript to dist/
npm run lint    # ESLint on src/
```

## License

Specify your license in `package.json` and add a `LICENSE` file if this repository is distributed.
