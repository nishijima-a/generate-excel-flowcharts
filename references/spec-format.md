# Flowchart Spec Format

Use this format with `scripts/generate_excel_flowchart.ps1`.

## Minimal Example

```json
{
  "title": "販売プロセス 業務フローチャート",
  "sheetName": "販売P",
  "page": {
    "paperSize": "A3",
    "orientation": "landscape",
    "fitToPagesWide": 1,
    "fitToPagesTall": 1
  },
  "style": {
    "fontName": "Yu Gothic",
    "fontSize": 10,
    "lineColor": "000000",
    "lineWeight": 0.75,
    "fillColor": "FFFFFF",
    "controlFillColor": "4BACC6"
  },
  "lanes": [
    { "id": "sales", "label": "営業部" },
    { "id": "warehouse", "label": "倉庫" },
    { "id": "accounting", "label": "経理部" }
  ],
  "nodes": [
    { "id": "n1", "lane": "sales", "type": "document", "text": "注文書", "x": 140, "y": 120, "w": 95, "h": 50 },
    { "id": "n2", "lane": "sales", "type": "process", "text": "受注確認", "x": 285, "y": 120, "w": 105, "h": 42 },
    { "id": "n3", "lane": "warehouse", "type": "process", "text": "出荷準備", "x": 430, "y": 245, "w": 105, "h": 42 },
    { "id": "n4", "lane": "accounting", "type": "database", "text": "販売管理システム", "x": 575, "y": 370, "w": 115, "h": 58 }
  ],
  "edges": [
    { "from": "n1", "to": "n2", "kind": "straight" },
    { "from": "n2", "to": "n3", "kind": "elbow" },
    { "from": "n3", "to": "n4", "kind": "elbow" }
  ],
  "controls": [
    { "id": "C1", "target": "n2", "dx": -24, "dy": -28 }
  ]
}
```

## Fields

- `title`: optional workbook title placed near the top-left.
- `sheetName`: optional Excel sheet name.
- `page`: optional print settings.
- `style`: optional defaults for font, fills, outlines, and connectors.
- `lanes`: optional swimlanes. Each lane needs `id` and `label`.
- `nodes`: required. Each node needs unique `id`, `type`, and `text`.
- `edges`: optional. Each edge needs `from` and `to` node ids.
- `controls`: optional. Each control marker needs `id` and `target`.

## Node Placement

Preferred placement is explicit point coordinates:

- `x`: left position in points.
- `y`: top position in points.
- `w`: width in points.
- `h`: height in points.

Draft placement can omit `x` and `y`. The script will place nodes by lane and order, but high-fidelity work should use explicit coordinates.

## Edge Options

- `kind`: `straight`, `elbow`, or `curve`; default is `elbow`.
- `fromSite` and `toSite`: optional Excel connection site numbers. Use these when automatic routing attaches to the wrong side.
- `arrow`: `triangle`, `none`, or `open`; default is `triangle`.
- `lineColor` and `lineWeight`: optional per-edge overrides.

## Control Options

- `dx` and `dy`: offsets from the target node's top-left corner.
- `w` and `h`: marker size in points; default is about `40 x 36`.
- `fillColor`: optional marker fill override.
