# Work on a staged copy carrying package-bound anchors. No formula is activated or recreated.

function Get-ExistingEquationShape([string]$Anchor) {
    $bookmark = $script:Document.Bookmarks.Item($Anchor)
    try {
        $range = $bookmark.Range
        if ($range.InlineShapes.Count -ne 1) { throw "Expected one formula at $Anchor" }
        $shape = $range.InlineShapes.Item(1)
        if ($shape.OLEFormat.ProgID -ne 'Equation.DSMT4') {
            Release-ComObject $shape
            throw "Expected a MathType OLE formula at $Anchor"
        }
        return $shape
    } finally {
        Release-ComObject $range
        Release-ComObject $bookmark
    }
}

function Get-ExistingEquationNumber($Shape) {
    $paragraph = $Shape.Range.Paragraphs.Item(1)
    $fields = $paragraph.Range.Fields
    $found = $null
    try {
        for ($index = 1; $index -le $fields.Count; $index++) {
            $field = $fields.Item($index)
            if ($field.Code.Text -match '^\s*MACROBUTTON\s+MTPlaceRef\b') {
                if ($null -ne $found) {
                    Release-ComObject $field
                    Release-ComObject $found
                    throw 'Multiple native numbers share the target formula paragraph.'
                }
                $found = $field
            } else {
                Release-ComObject $field
            }
        }
        if ($null -eq $found) { throw 'The selected formula has no native number field.' }
        return $found
    } finally {
        Release-ComObject $fields
        Release-ComObject $paragraph
    }
}

function Add-ExistingEquationRightNumber($Shape) {
    $range = $Shape.Range
    $paragraph = $range.Paragraphs.Item(1)
    $page = $range.Sections.Item(1).PageSetup
    $columns = $page.TextColumns
    $format = $paragraph.Format
    $tabs = $paragraph.TabStops
    try {
        if ($columns.Count -ne 1 -or $range.Information($script:WdWithInTable)) {
            throw 'needs_confirmation: Right numbering needs a standalone formula in a single-column body paragraph.'
        }
        $right = [double]$columns.Item(1).Width - [double]$format.RightIndent
        $center = ([double]$format.LeftIndent + $right) / 2
        if ($right - $center -le [double]$Shape.Width / 2 + 18) {
            throw 'needs_confirmation: The formula is too wide for a right number on the same line.'
        }
        $beforeShape = $script:Document.Range($paragraph.Range.Start, $range.Start)
        $afterShape = $script:Document.Range($range.End, $paragraph.Range.End - 1)
        try {
            if (([string]$beforeShape.Text).Trim() -or ([string]$afterShape.Text).Trim()) {
                throw 'needs_confirmation: The formula paragraph contains other content.'
            }
            $afterShape.Text = [string][char]9
            $beforeShape.Text = [string][char]9
        } finally {
            Release-ComObject $afterShape
            Release-ComObject $beforeShape
        }
        $format.Alignment = 0
        $format.FirstLineIndent = 0
        $tabs.ClearAll()
        $null = $tabs.Add([single]$center, 1)
        $null = $tabs.Add([single]$right, 2)
        $end = $paragraph.Range.End - 1
        $script:Selection.SetRange($end, $end)
        $null = $script:Word.Run('MTCommand_InsertEqnNum')
        $number = Get-ExistingEquationNumber $Shape
        Release-ComObject $number
    } finally {
        foreach ($item in @($tabs, $format, $columns, $page, $paragraph, $range)) { Release-ComObject $item }
    }
}

function Update-ExistingMathTypeReferences([string[]]$Bookmarks) {
    if (-not $Bookmarks) { return }
    foreach ($root in $script:Document.StoryRanges) {
        $range = $root
        while ($null -ne $range) {
            $fields = $range.Fields
            try {
                for ($index = 1; $index -le $fields.Count; $index++) {
                    $field = $fields.Item($index)
                    try {
                        if ($field.Code.Text -match '^\s*GOTOBUTTON\s+(ZEqnNum\d+)\b' -and $Matches[1] -in $Bookmarks) {
                            $nested = $field.Code.Fields
                            try {
                                for ($childIndex = 1; $childIndex -le $nested.Count; $childIndex++) {
                                    $child = $nested.Item($childIndex)
                                    try { if ($child.Code.Text -match '^\s*REF\s+ZEqnNum\d+\b') { $null = $child.Update() } }
                                    finally { Release-ComObject $child }
                                }
                            } finally { Release-ComObject $nested }
                        }
                    } finally { Release-ComObject $field }
                }
                $next = $range.NextStoryRange
            } finally {
                Release-ComObject $fields
                Release-ComObject $range
            }
            $range = $next
        }
    }
}

function Assert-ExistingEquationBody($Shape, [string]$Id) {
    if ($Shape.OLEFormat.ProgID -ne 'Equation.DSMT4' -or $Shape.Width -le 0 -or $Shape.Height -le 0) {
        throw "Saved formula body is missing or invalid at $Id"
    }
    $file = Join-Path (Split-Path -Parent $OutputPath) 'body-check.png'
    Export-MathTypeEquationImage -Application 'word' -Shape $Shape -Destination $file -Dpi 96
    $bitmap = [Drawing.Bitmap]::new($file)
    try {
        for ($y = 0; $y -lt $bitmap.Height; $y++) {
            for ($x = 0; $x -lt $bitmap.Width; $x++) {
                $color = $bitmap.GetPixel($x, $y)
                if ([Math]::Min([Math]::Min($color.R, $color.G), $color.B) -lt 240) { return }
            }
        }
        throw "The saved formula body renders blank at $Id"
    } finally { $bitmap.Dispose() }
}

function Invoke-ApplyExistingWordNumbering {
    $plan = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $numbers = @($plan.numbers | ForEach-Object { [pscustomobject]@{id = $_; numbered = $true} })
    $anchors = @{}
    foreach ($property in $plan.anchors.PSObject.Properties) { $anchors[$property.Name] = [string]$property.Value }
    Set-TemporaryMathTypePreferences
    try {
        Start-Word -ReadOnly -DocumentPath (Resolve-ExistingFile -Path $InputPath -Label 'InputPath')
        if ($numbers.Count) {
            Initialize-WordLayout ([pscustomobject]@{equations=$numbers; word_options=$plan.word_options})
        }
        foreach ($number in $numbers) {
            if (@($script:WordLayoutOptions.boundaries | Where-Object before_equation -eq $number.id).Count) {
                $shape = Get-ExistingEquationShape $anchors[$number.id]
                try {
                    $paragraph = $shape.Range.Paragraphs.Item(1)
                    $start = [int]$paragraph.Range.Start
                    $prefix = $script:Document.Range($start, $start)
                    try {
                        $prefix.InsertBefore([string][char]13)
                        $prefix.SetRange($start, $start)
                        Add-WordNumberBoundary $number $prefix
                    } finally { Release-ComObject $prefix; Release-ComObject $paragraph }
                } finally { Release-ComObject $shape }
            }
            $shape = Get-ExistingEquationShape $anchors[$number.id]
            try { Add-ExistingEquationRightNumber $shape }
            finally { Release-ComObject $shape }
        }
        foreach ($reference in $plan.references) {
            $shape = Get-ExistingEquationShape $anchors[$reference.target]
            try {
                $field = Get-ExistingEquationNumber $shape
                try { Insert-NativeReference -Reference $reference -TargetField $field }
                finally { Release-ComObject $field }
            } finally { Release-ComObject $shape }
        }
        Update-ExistingMathTypeReferences $plan.refresh_bookmarks
        $positions = @{}
        foreach ($id in $anchors.Keys) {
            $shape = Get-ExistingEquationShape $anchors[$id]
            try { $positions[[int]$shape.Range.Start] = $id }
            finally { Release-ComObject $shape }
            $bookmark = $script:Document.Bookmarks.Item($anchors[$id])
            try { $bookmark.Delete() }
            finally { Release-ComObject $bookmark }
        }
        $indices = @{}
        for ($index = 1; $index -le $script:Document.InlineShapes.Count; $index++) {
            $shape = $script:Document.InlineShapes.Item($index)
            try {
                $position = [int]$shape.Range.Start
                if ($positions.ContainsKey($position)) { $indices[$index] = $positions[$position] }
            } finally { Release-ComObject $shape }
        }
        if ($indices.Count -ne $anchors.Count) { throw 'An approved formula body could not be located before save.' }
        $script:Document.SaveAs2($OutputPath, 16)
        Stop-Word
        Start-Word -ReadOnly -DocumentPath $OutputPath
        $script:Document.Repaginate()
        foreach ($index in $indices.Keys) {
            $shape = $script:Document.InlineShapes.Item($index)
            try {
                $id = $indices[$index]
                Assert-ExistingEquationBody $shape $id
                $field = Get-ExistingEquationNumber $shape
                Release-ComObject $field
            } finally { Release-ComObject $shape }
        }
    } catch {
        Write-Log -Level ERROR -Message $_.ScriptStackTrace
        throw
    } finally { Stop-Word }
    Write-JsonResult @{ok=$true; native_reopen=$true; formula_bodies_checked=$anchors.Count}
}
