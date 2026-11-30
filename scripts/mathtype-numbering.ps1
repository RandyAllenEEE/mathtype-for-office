# Native Word numbering profiles; shared by render, inspect, update and validation.
$script:WordLayoutFormat=$null
$script:WordLayoutOptions=$null
if (-not ('MathTypeWordProperties' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Reflection;
public static class MathTypeWordProperties {
 public static object Get(object target,string name) {return target.GetType().InvokeMember(name,BindingFlags.GetProperty,null,target,null);}
 public static object Item(object target,object index) {return target.GetType().InvokeMember("Item",BindingFlags.GetProperty,null,target,new object[]{index});}
 public static void Set(object target,string name,object value) {target.GetType().InvokeMember(name,BindingFlags.SetProperty,null,target,new object[]{value});}
 public static void Add(object target,string name,string value) {target.GetType().InvokeMember("Add",BindingFlags.InvokeMethod,null,target,new object[]{name,false,4,value});}
}
'@
}

function Get-WordDocProperty([string]$Name) {
    $properties=$null;$property=$null
    try {
        $properties=[MathTypeWordProperties]::Get($script:Document,'CustomDocumentProperties')
        $property=[MathTypeWordProperties]::Item($properties,$Name)
        return [string][MathTypeWordProperties]::Get($property,'Value')
    } catch {return $null}
    finally {Release-ComObject $property;Release-ComObject $properties}
}

function Set-WordDocProperty([string]$Name,[string]$Value) {
    $properties=$null;$property=$null
    try {
        $properties=[MathTypeWordProperties]::Get($script:Document,'CustomDocumentProperties')
        try {$property=[MathTypeWordProperties]::Item($properties,$Name)} catch { }
        if ($null -eq $property) {[MathTypeWordProperties]::Add($properties,$Name,$Value)}
        else {[MathTypeWordProperties]::Set($property,'Value',$Value)}
    } finally {Release-ComObject $property;Release-ComObject $properties}
}

function Get-WordFieldDisplay($Field) {
    $range=$null
    try {$range=[MathTypeWordProperties]::Get($Field,'Result');return [string]$range.Text}
    finally {Release-ComObject $range}
}

function Get-NumberFormatFromCode([string]$Code) {
    $first=$Code.IndexOf([char]19)
    if ($first -lt 0) {return $null}
    $body=$Code.Substring($first)
    $evaluator=[Text.RegularExpressions.MatchEvaluator]{param($m)
        $fieldCode=$m.Groups[1].Value
        if ($fieldCode -match '\\c\b' -and $fieldCode -match '^\s*SEQ\s+(MTEqn|MTChap|MTSec)\b') {
            $token=switch($Matches[1]) {'MTEqn' {'E'} 'MTChap' {'C'} 'MTSec' {'S'}}
            $style='1'
            if ($fieldCode -cmatch '\\\*\s*(ROMAN|Roman)\b') {$style='I'}
            elseif ($fieldCode -cmatch '\\\*\s*roman\b') {$style='i'}
            elseif ($fieldCode -cmatch '\\\*\s*(ALPHABETIC|Alphabetic)\b') {$style='A'}
            elseif ($fieldCode -cmatch '\\\*\s*alphabetic\b') {$style='a'}
            return '#'+$token+$style
        }
        return ''
    }
    return ([regex]::Replace($body,"\x13([^\x15]*)\x15",$evaluator)).Trim()
}

function Get-WordFieldSnapshots {
    # Word's MACROBUTTON/GOTOBUTTON display lives inside its code, not Field.Result.
    # Flat OPC preserves nested field boundaries and cached results without activating OLE.
    if($script:DocumentLocalPath -and (Test-Path -LiteralPath $script:DocumentLocalPath -PathType Leaf)) {
        $xml=[xml]'<snapshot/>'
        $file=[IO.FileStream]::new($script:DocumentLocalPath,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
        $package=[IO.Compression.ZipArchive]::new($file,[IO.Compression.ZipArchiveMode]::Read)
        try {
            foreach($entry in $package.Entries) {
                if($entry.FullName -notmatch '^word/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$'){continue}
                $reader=[IO.StreamReader]::new($entry.Open())
                try{$partXml=[xml]$reader.ReadToEnd();$null=$xml.DocumentElement.AppendChild($xml.ImportNode($partXml.DocumentElement,$true))}
                finally{$reader.Dispose()}
            }
        } finally{$package.Dispose()}
    } else {$xml=[xml]$script:Document.WordOpenXML}
    $ns=[Xml.XmlNamespaceManager]::new($xml.NameTable)
    $ns.AddNamespace('w','http://schemas.openxmlformats.org/wordprocessingml/2006/main')
    $records=[System.Collections.Generic.List[object]]::new();$story=0;$position=0;$bookmarks=@{}
    foreach($part in $xml.SelectNodes('//w:document|//w:hdr|//w:ftr|//w:footnote|//w:endnote',$ns)) {
        $story++;$stack=[System.Collections.Generic.List[object]]::new()
        foreach($node in $part.SelectNodes('.//w:fldChar|.//w:fldSimple|.//w:instrText|.//w:t|.//w:bookmarkStart|.//w:bookmarkEnd',$ns)) {
            $parentNode=$node.ParentNode;$insideSimple=$false
            while($null -ne $parentNode -and $parentNode -ne $part){if($parentNode.LocalName -eq 'fldSimple'){$insideSimple=$true;break};$parentNode=$parentNode.ParentNode}
            if($insideSimple){continue}
            $position++
            if($node.LocalName -eq 'bookmarkStart') {
                $name=$node.GetAttribute('name',$ns.LookupNamespace('w'))
                if($name -match '^ZEqnNum\d+$'){$bookmarks["$story`:$($node.GetAttribute('id',$ns.LookupNamespace('w')))"]=@{name=$name;start=$position;end=$position;story=$story}}
            } elseif($node.LocalName -eq 'bookmarkEnd') {
                $key="$story`:$($node.GetAttribute('id',$ns.LookupNamespace('w')))"
                if($bookmarks.ContainsKey($key)){$bookmarks[$key].end=$position}
            } elseif($node.LocalName -eq 'fldSimple') {
                $code=$node.GetAttribute('instr',$ns.LookupNamespace('w'))
                $display=($node.SelectNodes('.//w:t|.//w:instrText',$ns) | ForEach-Object {$_.InnerText}) -join ''
                if($code -match '^\s*SEQ\b' -and $code -match '\\h\b'){$display=''}
                $records.Add([ordered]@{story=$story;position=$position;code=$code;display=$display})
                if($stack.Count) {
                    $record=$stack[$stack.Count-1]
                    if($record.in_result){$record.display+=$display}
                    else{$record.code+=([char]19+[string]$code+[char]21);$record.rendered_code+=$display}
                }
            } elseif($node.LocalName -eq 'fldChar') {
                $kind=$node.GetAttribute('fldCharType',$ns.LookupNamespace('w'))
                if($kind -eq 'begin') {$stack.Add([ordered]@{story=$story;position=$position;code='';display='';rendered_code='';in_result=$false})}
                elseif($kind -eq 'separate' -and $stack.Count) {$stack[$stack.Count-1].in_result=$true}
                elseif($kind -eq 'end' -and $stack.Count) {
                    $record=$stack[$stack.Count-1];$stack.RemoveAt($stack.Count-1)
                    $record.end_position=$position
                    if($record.code -match '^\s*(MACROBUTTON|GOTOBUTTON)\b') {
                        $record.display=($record.rendered_code -replace '^\s*(?:MACROBUTTON|GOTOBUTTON)\s+\S+\s*','' -replace '\\\*\s+MERGEFORMAT\b','').Trim()
                    } elseif($record.code -match '^\s*SEQ\b' -and $record.code -match '\\h\b') {$record.display=''}
                    if($record.code -match '^\s*MACROBUTTON\s+MTPlaceRef\b') {$record.format=Get-NumberFormatFromCode $record.code}
                    if($record.code -match '^\s*GOTOBUTTON\s+(ZEqnNum\d+)\b') {
                        $record.target=$Matches[1];$record.target_exists=$script:Document.Bookmarks.Exists($record.target)
                        if($record.target_exists) {
                            $bookmark=$script:Document.Bookmarks.Item($record.target)
                            try {$record.target_display=[string]$bookmark.Range.Text} finally {Release-ComObject $bookmark}
                        }
                    }
                    $records.Add($record)
                    if($stack.Count) {
                        $parent=$stack[$stack.Count-1]
                        if($parent.in_result){$parent.display+=$record.display}
                        else {$parent.code+=([char]19+[string]$record.code+[char]21);$parent.rendered_code+=$record.display}
                    }
                }
            } elseif($stack.Count) {
                $record=$stack[$stack.Count-1]
                if($node.LocalName -eq 'instrText' -and -not $record.in_result){$record.code+=$node.InnerText;$record.rendered_code+=$node.InnerText}
                elseif($record.in_result){$record.display+=$node.InnerText}
            }
        }
    }
    $nativeNumbers=@($records | Where-Object {$_.code -match '^\s*MACROBUTTON\s+MTPlaceRef\b'})
    $targets=@{}
    foreach($bookmark in $bookmarks.Values) {
        $matching=@($nativeNumbers | Where-Object {$_.story -eq $bookmark.story -and (($_.position -le $bookmark.start -and $_.end_position -ge $bookmark.end) -or ($_.position -ge $bookmark.start -and $_.end_position -le $bookmark.end))})
        if($matching.Count -eq 1){$targets[$bookmark.name]=$matching[0].display}
    }
    foreach($record in $records) {if($record.Contains('target') -and $targets.ContainsKey($record.target)){$record.target_display=$targets[$record.target]}}
    return ,@($records | Sort-Object @{Expression={[int]$_.story}},@{Expression={[int]$_.position}})
}

function Get-WordNumberingInspection {
    $records=Get-WordFieldSnapshots
    $numbers=@($records | Where-Object {$_.code -match '^\s*MACROBUTTON\s+MTPlaceRef\b'})
    $formats=@($numbers | ForEach-Object {$_.format} | Where-Object {$_} | Sort-Object -Unique)
    $property=Get-WordDocProperty 'MTEquationNumber2'
    $issues=[System.Collections.Generic.List[string]]::new()
    if ($numbers.Count -and $formats.Count -ne 1) {$issues.Add('Existing equation numbers use mixed or unrecognized formats; confirm the intended rules.')}
    if ($formats.Count -eq 1 -and $property -and $property -ne $formats[0]) {$issues.Add('Displayed native fields and MTEquationNumber2 disagree; confirm the intended format.')}
    $headings=@()
    for($i=1;$i -le $script:Document.Paragraphs.Count;$i++) {
        $paragraph=$script:Document.Paragraphs.Item($i)
        try {if ([int]$paragraph.OutlineLevel -le 9) {$headings+=@{paragraph=$i;outline_level=[int]$paragraph.OutlineLevel;text=([string]$paragraph.Range.Text).Trim()}}}
        finally {Release-ComObject $paragraph}
    }
    $styleReport=$null;$style=$null
    try {
        $style=$script:Document.Styles.Item('MTDisplayEquation')
        $styleReport=@{name='MTDisplayEquation';space_before_points=$style.ParagraphFormat.SpaceBefore;space_after_points=$style.ParagraphFormat.SpaceAfter}
    } catch { } finally {Release-ComObject $style}
    return [ordered]@{ok=($issues.Count -eq 0);status=$(if($issues.Count){'needs_confirmation'}else{'ready'});stored_format=$property
        actual_formats=$formats;effective_format=$(if($formats.Count -eq 1){$formats[0]}else{'(#E1)'})
        numbered_equations=$numbers;references=@($records | Where-Object {$_.code -match '^\s*GOTOBUTTON\s+ZEqnNum\d+\b'})
        boundaries=@($records | Where-Object {$_.code -match '^\s*MACROBUTTON\s+MTEditEquationSection'})
        heading_candidates=$headings;display_style=$styleReport;issues=@($issues)}
}

function Read-WordOptions($Manifest) {
    $options=if ($null -ne $Manifest -and $null -ne $Manifest.PSObject.Properties['word_options'] -and $null -ne $Manifest.word_options) {$Manifest.word_options} else {[pscustomobject]@{}}
    if ($options -isnot [pscustomobject]) {throw 'word_options must be an object.'}
    Add-MissingProperties $options @{number_format='auto';boundaries=@();display_style=$null;number_font=$null;apply_to='new'}
    foreach($key in $options.PSObject.Properties.Name) {if ($key -notin @('number_format','boundaries','display_style','number_font','apply_to')) {throw "Unknown word_options property: $key"}}
    if($options.apply_to -notin @('new','document')){throw 'word_options.apply_to must be new or document.'}
    if ($options.number_format -ne 'auto') {
        $format=[string]$options.number_format
        if ($format.Length -gt 100 -or $format -match '[\r\n\x00-\x1f{}]' -or ([regex]::Matches($format,'#E[1IiAa]')).Count -ne 1 -or ($format -replace '#[CSE][1IiAa]','') -match '#') {throw 'Invalid native MathType number_format.'}
    }
    if ($options.boundaries -isnot [array]) {throw 'word_options.boundaries must be an array.'}
    $anchors=@{}
    foreach($boundary in $options.boundaries) {
        if($boundary -isnot [pscustomobject]){throw 'Each numbering boundary must be an object.'}
        Add-MissingProperties $boundary @{before_equation=$null;chapter=$null;section=$null;equation_start=1}
        if ($boundary.before_equation -isnot [string] -or [string]::IsNullOrWhiteSpace($boundary.before_equation) -or $anchors.ContainsKey([string]$boundary.before_equation)) {throw 'Each boundary needs a unique before_equation id.'}
        $anchors[[string]$boundary.before_equation]=$true
        foreach($name in @('chapter','section','equation_start')) {
            $v=$boundary.$name
            if ($null -ne $v -and ($v -isnot [long] -and $v -isnot [int] -or $v -lt 1 -or $v -gt 32767)) {throw "Boundary $name must be an integer from 1 to 32767."}
        }
        if ($null -eq $boundary.chapter -and $null -eq $boundary.section) {throw 'A boundary needs a chapter or section value.'}
    }
    foreach($spec in @(@{object=$options.display_style;keys=@('space_before_points','space_after_points','line_spacing_points','center_tab_points','right_tab_points')},@{object=$options.number_font;keys=@('name','size_points','bold','italic')})) {
        if ($null -eq $spec.object) {continue}
        if ($spec.object -isnot [pscustomobject]) {throw 'Word style settings must be objects.'}
        foreach($property in $spec.object.PSObject.Properties) {
            if ($property.Name -notin $spec.keys) {throw "Unknown Word style property: $($property.Name)"}
            if ($property.Name -match '_points$' -and ($property.Value -is [bool] -or $property.Value -isnot [ValueType] -or -not [double]::IsFinite([double]$property.Value) -or $property.Value -lt 0 -or $property.Value -gt 1584)) {throw "Invalid style measurement: $($property.Name)"}
            if($property.Name -in @('size_points','line_spacing_points') -and $property.Value -le 0){throw "Style measurement must be positive: $($property.Name)"}
            if($property.Name -in @('bold','italic') -and $property.Value -isnot [bool]){throw "Style flag must be boolean: $($property.Name)"}
            if($property.Name -eq 'name' -and ($property.Value -isnot [string] -or [string]::IsNullOrWhiteSpace($property.Value))){throw 'Number font name must be a nonempty string.'}
        }
    }
    return $options
}

function Initialize-WordLayout($Manifest) {
    $script:WordLayoutOptions=Read-WordOptions $Manifest
    $inspection=Get-WordNumberingInspection
    $chosen=[string]$script:WordLayoutOptions.number_format
    $needsNumbering=@($Manifest.equations | Where-Object numbered).Count -gt 0 -or $script:WordLayoutOptions.apply_to -eq 'document'
    if ($chosen -eq 'auto') {
        if (-not $inspection.ok -and $needsNumbering) {throw ('needs_confirmation: '+($inspection.issues -join ' '))}
        $chosen=[string]$inspection.effective_format
    }
    $script:WordLayoutFormat=$chosen
    if($needsNumbering -and $chosen -match '#[CS]' -and -not $inspection.boundaries.Count -and -not $script:WordLayoutOptions.boundaries.Count){throw 'needs_confirmation: confirm chapter/section boundaries before using a chapter-aware format.'}
    if($needsNumbering -or $script:WordLayoutOptions.number_format -ne 'auto') {
        Set-WordDocProperty 'MTEquationNumber2' $chosen
        Set-WordDocProperty 'MTCustomEquationNumber' $(if($chosen -match '^\(?#[CSE][1IiAa](?:[.:-]#[CSE][1IiAa])*\)?$'){'0'}else{'1'})
    }
    if($script:WordLayoutOptions.apply_to -eq 'document'){Set-ExistingWordLayout}
}

function Set-ExistingWordLayout {
    foreach($shape in $script:Document.InlineShapes) {
        try {
            $progId='';try {$progId=[string]$shape.OLEFormat.ProgID} catch { }
            if($progId -eq 'Equation.DSMT4' -and [string]$shape.Range.Paragraphs.Item(1).Style.NameLocal -eq 'MTDisplayEquation'){Set-WordDisplayStyle $shape}
        } finally {Release-ComObject $shape}
    }
    # Reformat the display inside the native MTPlaceRef wrapper, retaining its increment field and bookmarks.
    for($index=1;$index -le $script:Document.Fields.Count;$index++) {
        $field=$script:Document.Fields.Item($index)
        try {
            if($field.Code.Text -notmatch '^\s*MACROBUTTON\s+MTPlaceRef\b'){continue}
            if($script:WordLayoutOptions.number_format -ne 'auto'){Set-ExistingNativeNumberFormat $field $script:WordLayoutFormat}
            Set-WordNumberFont $field
        } finally {Release-ComObject $field}
    }
}

function Set-ExistingNativeNumberFormat($Field,[string]$Format) {
    $increment=$null;$nested=$Field.Code.Fields
    try {
        for($i=1;$i -le $nested.Count;$i++) {
            $candidate=$nested.Item($i)
            if($candidate.Code.Text -match '^\s*SEQ\s+MTEqn\s+\\h\b'){$increment=$candidate;break}
            Release-ComObject $candidate
        }
        if($null -eq $increment){throw 'Cannot reformat a native number without its hidden increment.'}
        $start=$increment.Code.End+1
        $names=@()
        foreach($bookmark in $script:Document.Bookmarks) {
            try{if($bookmark.Range.Start -ge $start -and $bookmark.Range.End -le $Field.Code.End){$names+=[string]$bookmark.Name}}
            finally{Release-ComObject $bookmark}
        }
        $tail=$script:Document.Range($start,$Field.Code.End)
        try {$tail.Text=$Format} finally {Release-ComObject $tail}
        $matches=@([regex]::Matches($Format,'#([CSE])([1IiAa])') | Sort-Object Index -Descending)
        foreach($match in $matches) {
            $seq=switch($match.Groups[1].Value){'C'{'MTChap'}'S'{'MTSec'}'E'{'MTEqn'}}
            $style=switch -CaseSensitive ($match.Groups[2].Value){'1'{'Arabic'}'I'{'Roman'}'i'{'roman'}'A'{'Alphabetic'}'a'{'alphabetic'}}
            $range=$script:Document.Range($start+$match.Index,$start+$match.Index+$match.Length)
            try {$new=$script:Document.Fields.Add($range,12,"$seq \c \* $style \* MERGEFORMAT",$false);Release-ComObject $new}
            finally{Release-ComObject $range}
        }
        $tail=$script:Document.Range($start,$Field.Code.End)
        try{foreach($name in $names){$null=$script:Document.Bookmarks.Add($name,$tail)}}finally{Release-ComObject $tail}
    } finally {Release-ComObject $increment;Release-ComObject $nested}
}

function Add-WordNumberBoundary($Equation,$MarkerRange) {
    if ($null -eq $script:WordLayoutOptions) {return}
    foreach($boundary in $script:WordLayoutOptions.boundaries) {
        if ($boundary.before_equation -ne $Equation.id) {continue}
        if (-not $Equation.numbered) {throw 'A numbering boundary must precede a numbered display equation.'}
        $hash=(Get-AnchorName -Id ([string]$boundary.before_equation)).Substring($script:AnchorPrefix.Length,20).ToUpperInvariant()
        $bookmarkName='_MTBoundary_'+$hash
        if ($script:Document.Bookmarks.Exists($bookmarkName)) {continue}
        $position=$MarkerRange.Start
        $script:Selection.SetRange($position,$position)
        $macro=if($null -ne $boundary.chapter){'MTCommand_InsertNextChapter'}else{'MTCommand_InsertNextSection'}
        $null=$script:Word.Run($macro)
        $break=$null;$distance=[int]::MaxValue
        for($i=1;$i -le $script:Document.Fields.Count;$i++) {
            $field=$script:Document.Fields.Item($i)
            if ($field.Code.Text -match '^\s*MACROBUTTON\s+MTEditEquationSection') {
                $d=[Math]::Abs($field.Code.Start-$position)
                if($d -lt $distance){Release-ComObject $break;$break=$field;$distance=$d;continue}
            }
            Release-ComObject $field
        }
        if ($null -eq $break) {throw 'Native MathType chapter/section command did not create its field.'}
        try {
            $nested=$break.Code.Fields
            for($i=1;$i -le $nested.Count;$i++) {
                $field=$nested.Item($i)
                try {
                    if ($field.Code.Text -match '^\s*SEQ\s+(MTEqn|MTChap|MTSec)\b') {
                        $seq=$Matches[1]
                        $value=switch($seq){'MTEqn'{[int]$boundary.equation_start-1} 'MTChap'{$boundary.chapter} 'MTSec'{if($null -ne $boundary.section){$boundary.section}else{1}}}
                        if($null -ne $value){$field.Code.Text=" SEQ $seq \r $value \h \* MERGEFORMAT "}
                    }
                } finally {Release-ComObject $field}
            }
            Release-ComObject $nested
            $null=$script:Document.Bookmarks.Add($bookmarkName,$break.Code)
        } finally {Release-ComObject $break}
        $null=$script:Document.Fields.Update()
    }
}

function Set-WordDisplayStyle($Shape) {
    if ($null -eq $script:WordLayoutOptions -or $null -eq $script:WordLayoutOptions.display_style) {return}
    $range=$Shape.Range;$paragraph=$range.Paragraphs.Item(1)
    try {
        $settings=$script:WordLayoutOptions.display_style
        foreach($property in $settings.PSObject.Properties) {
            switch($property.Name) {
                'space_before_points' {$paragraph.Format.SpaceBefore=[single]$property.Value}
                'space_after_points' {$paragraph.Format.SpaceAfter=[single]$property.Value}
                'line_spacing_points' {$paragraph.Format.LineSpacingRule=3;$paragraph.Format.LineSpacing=[single]$property.Value}
                'center_tab_points' {$null=$paragraph.TabStops.Add([single]$property.Value,1)}
                'right_tab_points' {$null=$paragraph.TabStops.Add([single]$property.Value,2)}
            }
        }
    } finally {Release-ComObject $paragraph;Release-ComObject $range}
}

function Set-WordNumberFont($Field) {
    if ($null -eq $script:WordLayoutOptions -or $null -eq $script:WordLayoutOptions.number_font) {return}
    $range=$Field.Code
    try {
        foreach($property in $script:WordLayoutOptions.number_font.PSObject.Properties) {
            switch($property.Name){'name'{$range.Font.Name=[string]$property.Value} 'size_points'{$range.Font.Size=[single]$property.Value} 'bold'{$range.Font.Bold=if($property.Value){-1}else{0}} 'italic'{$range.Font.Italic=if($property.Value){-1}else{0}}}
        }
    } finally {Release-ComObject $range}
}

function Update-WordNativeFields {
    # Targets first, then references; repeat for references occurring before their targets.
    $updates=[System.Collections.Generic.List[object]]::new()
    for($pass=0;$pass -lt 2;$pass++) {
        foreach($root in $script:Document.StoryRanges) {
            $range=$root;$rangeIndex=0
            while($null -ne $range) {
                $rangeIndex++
                try {
                    $storyType=[int]$range.StoryType
                    $code=[int]$range.Fields.Update()
                    $updates.Add([ordered]@{pass=($pass+1);story_type=$storyType;range_index=$rangeIndex;result=$code})
                    $next=$range.NextStoryRange
                } finally {Release-ComObject $range}
                $range=$next
            }
        }
    }
    # First-pass forward-reference errors can be resolved by the second pass.
    # Keep both passes' raw diagnostics; only unresolved final-pass errors determine status.
    $errors=@($updates.ToArray() | Where-Object {$_.pass -eq 2 -and $_.result -ne 0})
    $script:WordFieldUpdateReport=[ordered]@{
        ok=($errors.Count -eq 0);result=$(if($errors.Count){[int]$errors[0].result}else{0})
        passes=2;updates=$updates.ToArray();errors=$errors
    }
    # No pipeline output: render/save callers retain their existing behavior.
}

function Get-WordNativeFieldIssues {
    $issues=[System.Collections.Generic.List[string]]::new()
    $records=Get-WordFieldSnapshots
    $counters=@{}
    foreach($record in $records) {
        if($record.code -match '^\s*SEQ\s+(MTEqn|MTChap|MTSec)\b') {
            $sequence=$Matches[1];$key="$($record.story):$sequence"
            if(-not $counters.ContainsKey($key)){$counters[$key]=0}
            if($record.code -match '\\r(?:\s+(\d+))?(?=\s|$)'){$counters[$key]=if($Matches[1]){[int]$Matches[1]}else{0}}
            elseif($record.code -match '\\c\b') {
                $expected=Format-WordNativeCounter $counters[$key] $record.code
                if($record.display.Trim() -cne $expected){$issues.Add("Native $sequence counter mismatch at $($record.position): expected $expected, found $($record.display).")}
            } else {$counters[$key]++}
        }
        if($record.Contains('target')) {
            if(-not $record.target_exists){$issues.Add("Reference target bookmark is missing: $($record.target)")}
            elseif(($record.display -replace '\s','') -ne ($record.target_display -replace '\s','')){$issues.Add("Reference and target displays differ: $($record.target)")}
        }
    }
    return ,@($issues)
}

function Format-WordNativeCounter([int]$Value,[string]$Code) {
    if($Code -cmatch '\\\*\s*(ROMAN|Roman|roman)\b') {
        $lower=$Matches[1] -ceq 'roman';$remaining=$Value;$text=''
        foreach($pair in @(@(1000,'M'),@(900,'CM'),@(500,'D'),@(400,'CD'),@(100,'C'),@(90,'XC'),@(50,'L'),@(40,'XL'),@(10,'X'),@(9,'IX'),@(5,'V'),@(4,'IV'),@(1,'I'))) {
            while($remaining -ge $pair[0]){$text+=$pair[1];$remaining-=$pair[0]}
        }
        if($lower){return $text.ToLowerInvariant()};return $text
    }
    if($Code -cmatch '\\\*\s*(ALPHABETIC|Alphabetic|alphabetic)\b') {
        # Word repeats a letter after Z: AA, BB, ... (not Excel column labels).
        $lower=$Matches[1] -ceq 'alphabetic';$text=''
        if($Value -gt 0){$text=([string][char](65+($Value-1)%26))*[int][Math]::Ceiling($Value/26.0)}
        if($lower){return $text.ToLowerInvariant()};return $text
    }
    return [string]$Value
}

function Invoke-InspectWordNumbering {
    $source=Resolve-ExistingFile -Path $InputPath -Label 'InputPath'
    $digest=(Get-FileHash -LiteralPath $source).Hash.ToLowerInvariant()
    try {Start-Word -DocumentPath $source -ReadOnly;$report=Get-WordNumberingInspection}
    finally {Stop-Word}
    if((Get-FileHash -LiteralPath $source).Hash.ToLowerInvariant() -ne $digest){throw 'Document changed during numbering inspection; inspect again after saving.'}
    $report.source_path=$source;$report.source_sha256=$digest
    Write-JsonResult $report
}
