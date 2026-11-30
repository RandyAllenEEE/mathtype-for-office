# Loaded by the guarded bridge. Only newly created OLE objects are activated.
function Invoke-RebuildVisioNative {
    $capability = Get-MathTypeNativeCapability 'visio'
    if (-not $capability.mtef_repair_qualified) {throw 'Native MTEF repair is not qualified for this MathType/Visio build; no Word or clipboard fallback is used.'}
    $request=Get-Content -LiteralPath $ManifestPath -Raw | ConvertFrom-Json
    $assets=[System.Collections.Generic.List[object]]::new()
    Connect-Visio
    $script:VisioDocument=$script:Visio.Documents.Add('')
    Start-MathTypeNative 'visio'
    foreach ($item in $request.equations) {
        $page=$null;$shape=$null;$nativeObject=$null
        try {
            $page=$script:VisioDocument.Pages.Item(1)
            $payload=[MathTypeOleData]::ExtractMtef([IO.File]::ReadAllBytes([string]$item.native_file))
            $shape=$page.InsertObject('Equation.DSMT4',0x1000)
            $shape.NameU=[string]$item.id
            Assert-MathTypeNativeSilent
            $nativeObject=$shape.Object
            $code=$script:NativeApi.WriteMtef($nativeObject,$payload)
            if ($code -ne 0) {throw "MTSetEqnFromLangBytes failed for $($item.id): $code"}
            $code=$script:NativeApi.Save($nativeObject)
            if ($code -ne 0) {throw "MTCloseOleObject failed for $($item.id): $code"}
            Release-ComObject $nativeObject;$nativeObject=$null
            $nativeObject=$shape.Object
            $size=[MathTypeNativeApi]::NaturalSize($nativeObject)
            Release-ComObject $nativeObject;$nativeObject=$null
            $width=[double]::Parse([string]$item.geometry.Width.V,[Globalization.CultureInfo]::InvariantCulture)
            $height=[double]::Parse([string]$item.geometry.Height.V,[Globalization.CultureInfo]::InvariantCulture)
            if ($width -le 0 -or $height -le 0 -or -not [double]::IsFinite($width+$height)) {throw "Invalid target dimensions: $($item.id)"}
            $ratio=($width/$height)/($size[0]/$size[1])
            if ([Math]::Abs($ratio-1) -gt 0.02) {throw "needs_confirmation: target frame aspect ratio differs from natural equation; confirm desired dimensions for $($item.id)."}
            $shape.CellsU('Width').ResultIU=$width
            $shape.CellsU('Height').ResultIU=$height
            foreach ($cell in @('Angle','FlipX','FlipY')) {
                $value=$item.geometry.PSObject.Properties[$cell]
                if ($null -ne $value) {$shape.CellsU($cell).ResultIU=[double]::Parse([string]$value.Value.V,[Globalization.CultureInfo]::InvariantCulture)}
            }
            Assert-MathTypeNativeSilent
            $native=[byte[]]$shape.ForeignData
            $parsed=[MathTypeOleData]::InspectEmbeddedEquation($native)
            if ($parsed.NativeSha256 -ne $item.native_sha256) {throw "Native payload changed while rebuilding $($item.id)."}
            [IO.File]::WriteAllBytes([string]$item.output_file,$native)
            $null=$script:VisioDocument.SaveAs([string]$item.drawing_path)
            Export-MathTypeEquationImage 'visio' $shape ([string]$item.reference_path)
            $assets.Add(@{id=[string]$item.id;path=[string]$item.reference_path;native_drawing=[string]$item.drawing_path;dpi=300;sha256=(Get-FileHash -LiteralPath $item.reference_path).Hash.ToLowerInvariant()})
            $shape.Delete()
        } finally {foreach($obj in @($nativeObject,$shape,$page)){Release-ComObject $obj}}
    }
    Write-JsonResult @{ok=$true;backend_used='native_mtef_rebuild';reference_assets=@($assets)}
}
