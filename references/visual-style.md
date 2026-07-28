# Visual Style Reference

Use this reference when a generated workbook must resemble user-provided Excel
flowchart exemplars.

## Observed Structure

- Build flowcharts from Excel-native drawing objects rather than screenshots.
- Use shape objects for process boxes and connector objects for normal arrows.
- Prefer straight and elbow connectors; use curved connectors only when needed.
- Place arrowheads at the destination end.
- Use block-arrow shapes only when the exemplar uses them as semantic objects.

## Common Shape Types

- Process step: `flowChartProcess`
- Document: `flowChartDocument`
- Decision/check: `flowChartDecision`
- System/database: `flowChartMagneticDisk`
- Multiple documents: `flowChartMultidocument`
- Input/output data: `flowChartInputOutput`
- Generic label or step: `rect`
- Control marker: `star12`

## Styling Defaults

- Fill: white `#FFFFFF`
- Outline and connector: black `#000000`
- Line weight: `0.75pt`
- Connector arrowhead: triangle at the destination
- Font size: normally `10pt` or `11pt`
- Alignment: centered for short labels
- Control marker: 12-point star with a restrained accent fill

## Layout Defaults

- Use A3 landscape for printable FLO/DOC-style maps.
- Use fixed row heights, column widths, or point coordinates to avoid drift.
- Keep swimlane labels in a left header or top header band.
- Use a light lane grid behind white flowchart shapes.
- Split long processes across sheets instead of reducing font size excessively.

## Fidelity Tips

- Copy the exemplar's page setup, theme, dimensions, margins, and lane geometry before adding shapes.
- Inspect `xl/drawings/*.xml` when exact shape, line, fill, or connector fidelity matters.
- Avoid `openpyxl` writes to shape-heavy workbooks.
