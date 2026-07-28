---
name: generate-excel-flowcharts
description: Generate Japanese business process flowcharts as editable Excel workbooks using native Excel shapes, flowchart symbols, and connector arrows. Use when Codex needs to create, recreate, or automate J-SOX/FLO/DOC-style 業務フロー, 業務フローチャート, or internal-control process diagrams in .xlsx files, especially when the output must visually match Excel-authored flowcharts with standard shapes and connectors.
---

# Generate Excel Flowcharts

## Overview

Create editable Excel flowchart workbooks using Excel-native shapes and connectors.
Prefer Excel COM, VBA, or Office Script generation over pasted images or saving
shape-bearing files through `openpyxl`.

## Workflow

1. Clarify the process scope only when required: process name, lanes/departments, step labels, documents/systems, decisions, controls, and output path.
2. If matching an exemplar, inspect its drawing XML and use it as the visual authority. Read `references/visual-style.md`.
3. Convert the process into a node/edge/control JSON spec. Use explicit point coordinates for high-fidelity output; use lane and order hints only for drafts.
4. Read `references/spec-format.md`, then run `scripts/generate_excel_flowchart.ps1` when Windows Excel is available. Otherwise use equivalent VBA, Office Script, or Excel COM automation.
5. Validate visually. Confirm that arrows are connectors, text is not clipped, and print setup is A3 landscape when expected.

## Core Rules

- Use native Excel shapes rather than pasted flowchart images.
- Use native connectors for flow arrows.
- Attach arrows with `ConnectorFormat.BeginConnect` and `EndConnect`.
- Use a triangle arrowhead at the destination unless the user requests otherwise.
- Keep boxes, documents, decisions, controls, and arrows selectable and editable.
- Do not save an existing shape-heavy workbook through `openpyxl`; use it read-only for inspection.

## Shape Mapping

- `process`: flowchart process
- `document`: flowchart document
- `decision`: flowchart decision
- `database` or `system`: flowchart magnetic disk
- `multidocument`: flowchart multidocument
- `data` or `inputOutput`: flowchart data/input-output
- `rect` or `textbox`: rectangle
- `control`: 12-point star for `C1`, `C2`, and so on

## Spec-Driven Generation

Draft a JSON spec containing:

- `lanes`: department and system swimlanes
- `nodes`: shape `id`, `type`, `text`, and coordinates or lane hints
- `edges`: `from`, `to`, connector `kind`, and optional connection sites
- `controls`: `C#` markers near controlled steps

Read `references/spec-format.md` before generating a spec.

## Implementation Notes

- Use points for coordinates.
- Default to black `0.75pt` outlines, white fills, and 10-11pt Japanese-friendly fonts unless the exemplar differs.
- Place lane frames behind process shapes and create nodes before connectors.
- If routing is poor, set explicit `fromSite` and `toSite`, then call `RerouteConnections`.
- Split dense processes across sheets instead of shrinking text below readability.

## Validation Checklist

- Workbook opens without a repair prompt.
- Page setup matches the request, usually A3 landscape and one page wide.
- Every normal arrow is an Excel connector.
- Destination arrowheads are visible.
- Shapes remain editable and retain their text.
- Japanese text fits without clipping.
- Control markers are close to the controlled step and numbered consistently.
