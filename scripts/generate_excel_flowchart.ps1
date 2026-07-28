[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SpecPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [switch]$Visible,
    [switch]$ValidateOnly
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Get-JsonValue {
    param($Object, [string]$Name, $Default = $null)
    if ($null -eq $Object) { return $Default }
    $prop = $Object.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $Default }
    return $prop.Value
}

function ConvertTo-OleColor {
    param([string]$Hex)
    $clean = $Hex.Trim().TrimStart("#")
    if ($clean.Length -ne 6) { throw "Color must be RRGGBB: $Hex" }
    $r = [Convert]::ToInt32($clean.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($clean.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($clean.Substring(4, 2), 16)
    return $r + ($g * 256) + ($b * 65536)
}

function Read-Spec {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { throw "Spec file not found: $Path" }
    return Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
}

function Assert-Spec {
    param($Spec)
    if ($null -eq (Get-JsonValue $Spec "nodes")) { throw "Spec requires a nodes array." }

    $nodeIds = @{}
    foreach ($node in $Spec.nodes) {
        $id = Get-JsonValue $node "id"
        if ([string]::IsNullOrWhiteSpace($id)) { throw "Every node requires id." }
        if ($nodeIds.ContainsKey($id)) { throw "Duplicate node id: $id" }
        $nodeIds[$id] = $true
        if ([string]::IsNullOrWhiteSpace((Get-JsonValue $node "type"))) { throw "Node $id requires type." }
        if ($null -eq (Get-JsonValue $node "text")) { throw "Node $id requires text." }
    }

    foreach ($edge in @(Get-JsonValue $Spec "edges" @())) {
        $from = Get-JsonValue $edge "from"
        $to = Get-JsonValue $edge "to"
        if (-not $nodeIds.ContainsKey($from)) { throw "Edge references missing from node: $from" }
        if (-not $nodeIds.ContainsKey($to)) { throw "Edge references missing to node: $to" }
    }

    foreach ($control in @(Get-JsonValue $Spec "controls" @())) {
        $target = Get-JsonValue $control "target"
        if (-not $nodeIds.ContainsKey($target)) { throw "Control references missing target node: $target" }
    }
}

function Get-ShapeType {
    param([string]$Type)
    switch ($Type) {
        "process" { return 61 }
        "document" { return 67 }
        "decision" { return 63 }
        "database" { return 86 }
        "system" { return 86 }
        "multidocument" { return 68 }
        "data" { return 64 }
        "inputOutput" { return 64 }
        "rect" { return 1 }
        "rectangle" { return 1 }
        "textbox" { return 1 }
        "control" { return 150 }
        default { throw "Unsupported node type: $Type" }
    }
}

function Get-ConnectorType {
    param([string]$Kind)
    switch ($Kind) {
        "straight" { return 1 }
        "curve" { return 3 }
        default { return 2 }
    }
}

function Get-ArrowheadStyle {
    param([string]$Arrow)
    switch ($Arrow) {
        "none" { return 1 }
        "open" { return 3 }
        default { return 2 }
    }
}

function Set-ShapeText {
    param($Shape, [string]$Text, [string]$FontName, [double]$FontSize)
    $Shape.TextFrame2.TextRange.Text = $Text
    $Shape.TextFrame2.TextRange.Font.Name = $FontName
    $Shape.TextFrame2.TextRange.Font.Size = $FontSize
    $Shape.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    $Shape.TextFrame2.VerticalAnchor = 3
    $Shape.TextFrame2.WordWrap = -1
    $Shape.TextFrame2.MarginLeft = 2
    $Shape.TextFrame2.MarginRight = 2
    $Shape.TextFrame2.MarginTop = 2
    $Shape.TextFrame2.MarginBottom = 2
}

function Set-ShapeStyle {
    param($Shape, [string]$FillColor, [string]$LineColor, [double]$LineWeight)
    $Shape.Fill.Visible = -1
    $Shape.Fill.ForeColor.RGB = ConvertTo-OleColor $FillColor
    $Shape.Line.Visible = -1
    $Shape.Line.ForeColor.RGB = ConvertTo-OleColor $LineColor
    $Shape.Line.Weight = $LineWeight
}

function Get-AutoSitePair {
    param($FromShape, $ToShape)
    $fromCenterX = $FromShape.Left + ($FromShape.Width / 2)
    $fromCenterY = $FromShape.Top + ($FromShape.Height / 2)
    $toCenterX = $ToShape.Left + ($ToShape.Width / 2)
    $toCenterY = $ToShape.Top + ($ToShape.Height / 2)
    $dx = $toCenterX - $fromCenterX
    $dy = $toCenterY - $fromCenterY

    if ([Math]::Abs($dx) -ge [Math]::Abs($dy)) {
        if ($dx -ge 0) { return @(4, 2) }
        return @(2, 4)
    }
    if ($dy -ge 0) { return @(3, 1) }
    return @(1, 3)
}

$spec = Read-Spec $SpecPath
Assert-Spec $spec

if ($ValidateOnly) {
    Write-Host "Spec is valid: $SpecPath"
    exit 0
}

$style = Get-JsonValue $spec "style"
$fontName = Get-JsonValue $style "fontName" "Yu Gothic"
$fontSize = [double](Get-JsonValue $style "fontSize" 10)
$fillColor = Get-JsonValue $style "fillColor" "FFFFFF"
$lineColor = Get-JsonValue $style "lineColor" "000000"
$lineWeight = [double](Get-JsonValue $style "lineWeight" 0.75)
$controlFillColor = Get-JsonValue $style "controlFillColor" "4BACC6"

$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = [bool]$Visible
    $excel.DisplayAlerts = $false

    $workbook = $excel.Workbooks.Add()
    $worksheet = $workbook.Worksheets.Item(1)
    $sheetName = Get-JsonValue $spec "sheetName" "Flowchart"
    $worksheet.Name = $sheetName
    $worksheet.Cells.Font.Name = $fontName
    $worksheet.Cells.Font.Size = $fontSize

    $title = Get-JsonValue $spec "title" ""
    if (-not [string]::IsNullOrWhiteSpace($title)) {
        $worksheet.Range("A1").Value2 = $title
        $worksheet.Range("A1").Font.Bold = $true
        $worksheet.Range("A1").Font.Size = 14
    }

    $page = Get-JsonValue $spec "page"
    $worksheet.PageSetup.PaperSize = 8
    $worksheet.PageSetup.Orientation = 2
    $worksheet.PageSetup.Zoom = $false
    $worksheet.PageSetup.FitToPagesWide = [int](Get-JsonValue $page "fitToPagesWide" 1)
    $worksheet.PageSetup.FitToPagesTall = [int](Get-JsonValue $page "fitToPagesTall" 1)
    $worksheet.PageSetup.LeftMargin = $excel.InchesToPoints(0.25)
    $worksheet.PageSetup.RightMargin = $excel.InchesToPoints(0.25)
    $worksheet.PageSetup.TopMargin = $excel.InchesToPoints(0.35)
    $worksheet.PageSetup.BottomMargin = $excel.InchesToPoints(0.35)

    for ($i = 1; $i -le 30; $i++) { $worksheet.Columns.Item($i).ColumnWidth = 6 }
    for ($i = 1; $i -le 45; $i++) { $worksheet.Rows.Item($i).RowHeight = 18 }

    $chartLeft = 30.0
    $chartTop = 60.0
    $laneHeaderWidth = 86.0
    $laneHeight = 118.0
    $chartWidth = 1080.0
    $lanes = @(Get-JsonValue $spec "lanes" @())

    for ($i = 0; $i -lt $lanes.Count; $i++) {
        $lane = $lanes[$i]
        $top = $chartTop + ($i * $laneHeight)
        $frame = $worksheet.Shapes.AddShape(1, $chartLeft, $top, $chartWidth, $laneHeight)
        $frame.Fill.Visible = 0
        $frame.Line.ForeColor.RGB = ConvertTo-OleColor "000000"
        $frame.Line.Weight = 0.75

        $label = $worksheet.Shapes.AddShape(1, $chartLeft, $top, $laneHeaderWidth, $laneHeight)
        Set-ShapeStyle $label "F2F2F2" "000000" 0.75
        Set-ShapeText $label (Get-JsonValue $lane "label" "") $fontName 10
    }

    $nodeShapes = @{}
    $laneIndex = @{}
    for ($i = 0; $i -lt $lanes.Count; $i++) {
        $laneIndex[(Get-JsonValue $lanes[$i] "id")] = $i
    }

    $autoOrder = @{}
    foreach ($node in $spec.nodes) {
        $id = Get-JsonValue $node "id"
        $type = Get-JsonValue $node "type"
        $laneId = Get-JsonValue $node "lane" ""
        $order = [int](Get-JsonValue $node "order" 0)
        if ($order -eq 0) {
            if (-not $autoOrder.ContainsKey($laneId)) { $autoOrder[$laneId] = 0 }
            $autoOrder[$laneId] = $autoOrder[$laneId] + 1
            $order = $autoOrder[$laneId]
        }

        $laneNo = 0
        if ($laneIndex.ContainsKey($laneId)) { $laneNo = $laneIndex[$laneId] }
        $x = [double](Get-JsonValue $node "x" ($chartLeft + $laneHeaderWidth + 35 + (($order - 1) * 140)))
        $y = [double](Get-JsonValue $node "y" ($chartTop + ($laneNo * $laneHeight) + 34))
        $w = [double](Get-JsonValue $node "w" 100)
        $h = [double](Get-JsonValue $node "h" 46)

        $shape = $worksheet.Shapes.AddShape((Get-ShapeType $type), $x, $y, $w, $h)
        Set-ShapeStyle $shape (Get-JsonValue $node "fillColor" $fillColor) (Get-JsonValue $node "lineColor" $lineColor) ([double](Get-JsonValue $node "lineWeight" $lineWeight))
        Set-ShapeText $shape (Get-JsonValue $node "text" "") $fontName ([double](Get-JsonValue $node "fontSize" $fontSize))
        $nodeShapes[$id] = $shape
    }

    foreach ($control in @(Get-JsonValue $spec "controls" @())) {
        $target = $nodeShapes[(Get-JsonValue $control "target")]
        $x = $target.Left + [double](Get-JsonValue $control "dx" -24)
        $y = $target.Top + [double](Get-JsonValue $control "dy" -28)
        $w = [double](Get-JsonValue $control "w" 40)
        $h = [double](Get-JsonValue $control "h" 36)
        $marker = $worksheet.Shapes.AddShape((Get-ShapeType "control"), $x, $y, $w, $h)
        Set-ShapeStyle $marker (Get-JsonValue $control "fillColor" $controlFillColor) $lineColor 0.75
        Set-ShapeText $marker (Get-JsonValue $control "id" "") $fontName 10
    }

    foreach ($edge in @(Get-JsonValue $spec "edges" @())) {
        $fromShape = $nodeShapes[(Get-JsonValue $edge "from")]
        $toShape = $nodeShapes[(Get-JsonValue $edge "to")]
        $kind = Get-JsonValue $edge "kind" "elbow"
        $connector = $worksheet.Shapes.AddConnector((Get-ConnectorType $kind), 0, 0, 100, 100)
        $sites = Get-AutoSitePair $fromShape $toShape
        $fromSite = [int](Get-JsonValue $edge "fromSite" $sites[0])
        $toSite = [int](Get-JsonValue $edge "toSite" $sites[1])
        $connector.ConnectorFormat.BeginConnect($fromShape, $fromSite)
        $connector.ConnectorFormat.EndConnect($toShape, $toSite)
        $connector.Line.ForeColor.RGB = ConvertTo-OleColor (Get-JsonValue $edge "lineColor" $lineColor)
        $connector.Line.Weight = [double](Get-JsonValue $edge "lineWeight" $lineWeight)
        $connector.Line.EndArrowheadStyle = Get-ArrowheadStyle (Get-JsonValue $edge "arrow" "triangle")
        $connector.RerouteConnections()
    }

    $resolvedOutput = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
    $outDir = Split-Path -Parent $resolvedOutput
    if (-not (Test-Path -LiteralPath $outDir)) {
        New-Item -ItemType Directory -Path $outDir | Out-Null
    }
    $workbook.SaveAs($resolvedOutput, 51)
    Write-Host "Created workbook: $resolvedOutput"
}
finally {
    if ($null -ne $workbook) { $workbook.Close($false) | Out-Null }
    if ($null -ne $excel) {
        $excel.Quit() | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}
