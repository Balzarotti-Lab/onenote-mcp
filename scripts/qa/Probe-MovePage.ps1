# Probe-MovePage.ps1 -- READ/WRITE probe on a THROWAWAY notebook created in %TEMP%. Never touches existing notebooks.
# Goal: can OneNote COM move a page natively (UpdateHierarchy)? If not, how faithful is copy-via-XML, and does a
# non-permanent DeleteHierarchy land in the recycle bin? Run with Windows PowerShell 5.1 (powershell.exe).
$ErrorActionPreference = 'Continue'
$ns  = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
$XS  = 2          # xs2013
$on  = New-Object -ComObject OneNote.Application
$stamp = Get-Date -Format yyyyMMddHHmmss
$root  = Join-Path $env:TEMP "OneNoteMoveProbe_$stamp"
$rep   = Join-Path $env:TEMP "onenote-move-probe-report-$stamp.txt"
New-Item -ItemType Directory -Force $root | Out-Null
function Log($m){ Write-Host $m; Add-Content -Path $rep -Value $m }
function GH($id,$scope){ $x=''; $on.GetHierarchy($id,$scope,[ref]$x,$XS); return $x }
function Open-Node($path,$rel,$type){ $id=''; $on.OpenHierarchy($path,$rel,[ref]$id,$type); return $id }
function NewPage($sec,$title,$body){
  $pg=''; $on.CreateNewPage($sec,[ref]$pg,0)
  $xml = "<one:Page xmlns:one=`"$ns`" ID=`"$pg`"><one:Title><one:OE><one:T><![CDATA[$title]]></one:T></one:OE></one:Title>$body</one:Page>"
  $on.UpdatePageContent($xml,[datetime]::MinValue,$XS)
  return $pg
}
function PagesIn($id){ ([xml](GH $id 4)).DocumentElement.Page | ForEach-Object { "$($_.name)|$($_.ID)|lvl=$($_.pageLevel)" } }
$png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
$txt = Join-Path $root 'attach.txt'; Set-Content $txt 'probe attachment 12345'
$body = @"
<one:TagDef index="0" type="0" symbol="3" fontColor="automatic" highlightColor="none" name="To Do"/>
<one:Outline><one:OEChildren>
 <one:OE><one:Tag index="0" completed="false"/><one:T><![CDATA[Tagged line]]></one:T></one:OE>
 <one:OE><one:List><one:Bullet bullet="2"/></one:List><one:T><![CDATA[Bullet one]]></one:T>
   <one:OEChildren><one:OE><one:List><one:Bullet bullet="2"/></one:List><one:T><![CDATA[Nested bullet]]></one:T></one:OE></one:OEChildren></one:OE>
 <one:OE><one:Table bordersVisible="true" hasHeaderRow="true"><one:Columns><one:Column index="0" width="100"/><one:Column index="1" width="100"/></one:Columns>
   <one:Row><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[H1]]></one:T></one:OE></one:OEChildren></one:Cell><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[H2]]></one:T></one:OE></one:OEChildren></one:Cell></one:Row>
   <one:Row><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[a]]></one:T></one:OE></one:OEChildren></one:Cell><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[]]></one:T></one:OE></one:OEChildren></one:Cell></one:Row></one:Table></one:OE>
 <one:OE><one:Image format="png"><one:Size width="40" height="40"/><one:Data>$png</one:Data></one:Image></one:OE>
 <one:OE><one:InsertedFile pathSource="$txt" preferredName="attach.txt"/></one:OE>
</one:OEChildren></one:Outline>
"@
try {
  Log "=== setup: throwaway notebooks under $root"
  $nb1 = Open-Node (Join-Path $root 'ProbeNB1') '' 1
  $nb2 = Open-Node (Join-Path $root 'ProbeNB2') '' 1
  $secSrc = Open-Node 'Src.one' $nb1 3
  $secDst = Open-Node 'Dst.one' $nb1 3
  $grp    = Open-Node 'Grp' $nb1 2
  $secGrp = Open-Node 'InGrp.one' $grp 3
  $secNb2 = Open-Node 'Other.one' $nb2 3
  Log "ids: nb1=$nb1 nb2=$nb2 src=$secSrc dst=$secDst grp=$grp inGrp=$secGrp other=$secNb2"

  # ---- Part 1: native move attempts via UpdateHierarchy ----
  foreach ($t in @(@('same-notebook section',$secDst), @('section inside a section group',$secGrp), @('section in ANOTHER notebook',$secNb2))) {
    $label=$t[0]; $target=$t[1]
    $pg = NewPage $secSrc "Move me ($label)" $body
    Log "`n=== native move attempt -> $label (page $pg)"
    Log "before, source section: $((PagesIn $secSrc) -join ' ; ')"
    $upd = "<one:Section xmlns:one=`"$ns`" ID=`"$target`"><one:Page ID=`"$pg`" name=`"Move me ($label)`"/></one:Section>"
    try { $on.UpdateHierarchy($upd,$XS); Log "UpdateHierarchy returned without error" }
    catch { Log "UpdateHierarchy THREW: $($_.Exception.Message)" }
    Log "after, source section: $((PagesIn $secSrc) -join ' ; ')"
    Log "after, target section: $((PagesIn $target) -join ' ; ')"
    try { $null = GH $pg 0; Log "GetHierarchy(original id) still resolves" } catch { Log "GetHierarchy(original id) THREW (original id gone): $($_.Exception.Message)" }
  }

  # ---- Part 2: copy fidelity (what a fallback would have to do) ----
  Log "`n=== copy-via-XML fidelity probe (source -> section in another notebook)"
  $src = NewPage $secSrc 'Fidelity source' $body
  $full=''; $on.GetPageContent($src,[ref]$full,7,$XS)      # 7 = piAll (incl. binary data)
  Set-Content (Join-Path $root 'source-full.xml') $full -Encoding UTF8
  $dstPg=''; $on.CreateNewPage($secNb2,[ref]$dstPg,0)
  $x = [xml]$full
  $x.DocumentElement.SetAttribute('ID',$dstPg)
  foreach ($n in $x.SelectNodes('//*[@objectID]')) { [void]$n.RemoveAttribute('objectID') }
  foreach ($f in $x.SelectNodes("//*[local-name()='InsertedFile']")) { if ($f.pathCache) { $f.SetAttribute('pathSource',$f.pathCache) } }
  try { $on.UpdatePageContent($x.OuterXml,[datetime]::MinValue,$XS); Log "copy UpdatePageContent ok" }
  catch { Log "copy UpdatePageContent THREW: $($_.Exception.Message)" }
  $copy=''; $on.GetPageContent($dstPg,[ref]$copy,7,$XS)
  Set-Content (Join-Path $root 'copy-full.xml') $copy -Encoding UTF8
  function Cnt($xml,$name){ ([xml]$xml).SelectNodes("//*[local-name()='$name']").Count }
  foreach ($e in 'Outline','OE','T','Table','Row','Cell','Image','InsertedFile','TagDef','Tag','List','InkDrawing','InkWord') {
    Log ("{0,-13} source={1} copy={2}" -f $e,(Cnt $full $e),(Cnt $copy $e))
  }
  $imgS = ([xml]$full).SelectSingleNode("//*[local-name()='Image']/*[local-name()='Data']").InnerText.Length
  $imgC = ([xml]$copy).SelectSingleNode("//*[local-name()='Image']/*[local-name()='Data']").InnerText.Length
  Log "image base64 length source=$imgS copy=$imgC"
  $fS = ([xml]$full).SelectSingleNode("//*[local-name()='InsertedFile']"); $fC = ([xml]$copy).SelectSingleNode("//*[local-name()='InsertedFile']")
  Log "attachment source: name=$($fS.preferredName) cache=$($fS.pathCache)"
  Log "attachment copy:   name=$($fC.preferredName) cache=$($fC.pathCache)"
  if ($fS.pathCache -and $fC.pathCache -and (Test-Path $fS.pathCache) -and (Test-Path $fC.pathCache)) {
    Log "attachment bytes equal: $((Get-FileHash $fS.pathCache).Hash -eq (Get-FileHash $fC.pathCache).Hash)"
  }
  Log ("texts source: " + ((([xml]$full).SelectNodes("//*[local-name()='T']") | % { $_.InnerText }) -join ' | '))
  Log ("texts copy:   " + ((([xml]$copy).SelectNodes("//*[local-name()='T']") | % { $_.InnerText }) -join ' | '))
  Log "(full XML of both pages saved under $root as source-full.xml / copy-full.xml)"

  # ---- Part 3: is a NON-permanent delete recoverable? ----
  Log "`n=== non-permanent delete (deletePermanently=false) of the copy"
  try { $on.DeleteHierarchy($dstPg,[datetime]::MinValue,$false); Log "DeleteHierarchy(..., false) returned without error" }
  catch { Log "DeleteHierarchy THREW: $($_.Exception.Message)" }
  $h = [xml](GH $nb2 4)
  $bin = $h.SelectNodes("//*[@isRecycleBin='true']")
  Log "recycle-bin nodes in nb2: $($bin.Count)"
  $inBin = $h.SelectNodes("//*[@isRecycleBin='true']//*[local-name()='Page']")
  Log "pages inside recycle bin: $((($inBin | % { $_.name }) -join ' ; '))"
  Log "page still in 'Other' section: $((PagesIn $secNb2) -join ' ; ')"
}
catch { Log "PROBE ABORTED: $($_.Exception.Message)" }
finally {
  Log "`n=== cleanup"
  foreach ($n in @($nb1,$nb2)) { if ($n) { try { $on.CloseNotebook($n); Log "closed $n" } catch { Log "close failed: $($_.Exception.Message)" } } }
  Start-Sleep 2
  try { Remove-Item -Recurse -Force $root -ErrorAction Stop; Log "removed $root" } catch { Log "could not remove ${root}: $($_.Exception.Message)" }
  Log "report: $rep"
}
