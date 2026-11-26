param([string]$Dir = "C:\Users\user\Desktop\workspace\sim_labs\simulator")
$utf8 = New-Object System.Text.UTF8Encoding($false)
$tpl  = [System.IO.File]::ReadAllText((Join-Path $Dir 'template.html'), $utf8)
$json = [System.IO.File]::ReadAllText((Join-Path $Dir 'wafer_data.json'), $utf8)
# </script> 방지
$json = $json -replace '</', '<\/'
$out = $tpl.Replace('__DATA__', $json)
[System.IO.File]::WriteAllText((Join-Path $Dir 'wafer_simulator.html'), $out, $utf8)
Write-Host "built wafer_simulator.html ($([int]($out.Length/1024)) KB)"
