param(
  [string]$DataDir = "C:\Users\user\Desktop\workspace\sim_labs\sim_data\data",
  [string]$OutDir  = "C:\Users\user\Desktop\workspace\sim_labs\simulator"
)
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Get-ColIndex([string]$ref) {
  $letters = ($ref -replace '\d', '')
  $n = 0
  foreach ($ch in $letters.ToCharArray()) { $n = $n * 26 + ([int][char]$ch - 64) }
  return $n - 1
}

function Read-Sheet([string]$path) {
  $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
  try {
    $entry = $zip.GetEntry('xl/worksheets/sheet1.xml')
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    $xml = [xml]$sr.ReadToEnd()
    $sr.Close()
  } finally { $zip.Dispose() }
  $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
  $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
  $rows = @()
  foreach ($r in $xml.SelectNodes('//m:sheetData/m:row', $ns)) {
    $cells = @{}
    foreach ($c in $r.SelectNodes('m:c', $ns)) {
      $idx = Get-ColIndex $c.GetAttribute('r')
      if ($c.GetAttribute('t') -eq 'inlineStr') {
        $cells[$idx] = ($c.SelectNodes('.//m:t', $ns) | ForEach-Object { $_.InnerText }) -join ''
      } else {
        $v = $c.SelectSingleNode('m:v', $ns)
        $cells[$idx] = if ($v) { $v.InnerText } else { $null }
      }
    }
    $rows += ,$cells
  }
  return $rows
}

$result = [ordered]@{}
foreach ($lot in @('W07', 'W21')) {
  $rows = Read-Sheet (Join-Path $DataDir "wafer_test_$lot.xlsx")
  $hdr = $rows[0]
  $names = 0..($hdr.Count - 1) | ForEach-Object { $hdr[$_] }
  $out = New-Object System.Collections.ArrayList
  for ($i = 1; $i -lt $rows.Count; $i++) {
    $o = [ordered]@{}
    for ($j = 0; $j -lt $names.Count; $j++) {
      $val = $rows[$i][$j]
      $num = 0.0
      if ($null -ne $val -and [double]::TryParse($val, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$num)) {
        $o[$names[$j]] = $num
      } else { $o[$names[$j]] = $val }
    }
    [void]$out.Add($o)
  }
  $result[$lot] = [ordered]@{ columns = $names; rows = $out }
  Write-Host "$lot : $($out.Count) rows; columns = $($names -join ', ')"
}
$json = $result | ConvertTo-Json -Depth 6 -Compress
[System.IO.File]::WriteAllText((Join-Path $OutDir 'wafer_data.json'), $json, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "wrote wafer_data.json ($([int]($json.Length/1024)) KB)"
