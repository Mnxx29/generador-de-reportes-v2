<#
.SYNOPSIS
    Generador de Reportes Ejecutivos v2 - Omnifish (Camanchaca, Mowi, Cermaq)
.DESCRIPTION
    Lee todas las pestañas fechadas históricas del archivo Excel más reciente de cada empresa
    (sin abrir Excel COM, leyendo el XML del .xlsx directamente), calcula métricas semanales,
    acumulados anuales, evolución mensual y auditoría metodológica, actualiza la vista previa
    interactiva HTML (reporte_ejecutivo.html) y opcionalmente exporta PDFs de 4 páginas vía Edge.
.EXAMPLE
    .\generar_reporte.ps1
    .\generar_reporte.ps1 -GenerarPDF
    .\generar_reporte.ps1 -Empresa Camanchaca -GenerarPDF
#>

param (
    [Parameter(Mandatory = $false)]
    [ValidateSet("Camanchaca", "Cermaq", "Mowi", "Todas")]
    [string]$Empresa = "Todas",

    [Parameter(Mandatory = $false)]
    [switch]$GenerarPDF
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$workingDir = $PSScriptRoot
if (-not $workingDir) { $workingDir = (Get-Location).Path }

$templateHtmlPath = Join-Path $workingDir "reporte_ejecutivo.template.html"
$outputHtmlPath   = Join-Path $workingDir "reporte_ejecutivo.html"
$excelDir         = Join-Path $workingDir "Datos_Excel"
$logosDir         = Join-Path $workingDir "assets\logos"

if (-not (Test-Path -LiteralPath $templateHtmlPath)) {
    throw "No se encontró la plantilla maestra: $templateHtmlPath"
}

# ============================================================================
# Metadatos por empresa
# ============================================================================
$companyMeta = [ordered]@{
    Camanchaca = @{
        Key         = "camanchaca"
        Name        = "Camanchaca"
        DisplayName = "Salmones Camanchaca"
        FooterName  = "SALMONES CAMANCHACA"
        LogoFile    = "Camanchaca logo.png"
        LogoDarkBg  = $false
        Accent      = "#1d6f9e"
    }
    Mowi = @{
        Key         = "mowi"
        Name        = "Mowi"
        DisplayName = "Mowi Chile"
        FooterName  = "MOWI CHILE"
        LogoFile    = "Mowi logo.png"
        LogoDarkBg  = $true
        Accent      = "#1d6f9e"
    }
    Cermaq = @{
        Key         = "cermaq"
        Name        = "Cermaq"
        DisplayName = "Cermaq Chile"
        FooterName  = "CERMAQ CHILE"
        LogoFile    = "Cermaq logo.jpg"
        LogoDarkBg  = $false
        Accent      = "#007a78"
    }
}

$regionFullNames = @{
    "X"   = "X Los Lagos"
    "XI"  = "XI Aysén"
    "XII" = "XII Magallanes"
}
$regionShortNames = @{
    "X"   = "Los Lagos"
    "XI"  = "Aysén"
    "XII" = "Magallanes"
}
$regionOrder = @{ "X" = 1; "XI" = 2; "XII" = 3 }

$monthAbbr = @("", "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic")
$monthUpperAbbr = @("", "ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC")
$monthFull = @("", "enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre")

# ============================================================================
# Helpers de texto, números y fechas
# ============================================================================
function Remove-Diacritics([string]$s) {
    if ([string]::IsNullOrEmpty($s)) { return "" }
    $norm = $s.Normalize([Text.NormalizationForm]::FormD)
    return ([regex]::Replace($norm, '\p{Mn}', '')).ToLowerInvariant()
}

function Format-DateLong([datetime]$dt) {
    return ("{0:D2} de {1} de {2}" -f $dt.Day, $monthFull[$dt.Month], $dt.Year)
}

function Format-DateDayMonth([datetime]$dt) {
    return ("{0:D2} de {1}" -f $dt.Day, $monthFull[$dt.Month])
}

function Format-DateShortUpper([datetime]$dt) {
    return ("{0:D2} {1} {2}" -f $dt.Day, $monthUpperAbbr[$dt.Month], $dt.Year)
}

function Format-DateDmy([datetime]$dt) {
    return $dt.ToString("dd-MM-yyyy")
}

function Convert-ColRefToIndex([string]$cellRef) {
    $idx = 0
    for ($i = 0; $i -lt $cellRef.Length; $i++) {
        $ch = $cellRef[$i]
        if ($ch -ge 'A' -and $ch -le 'Z') {
            $idx = $idx * 26 + ([int]$ch - 64)
        } else {
            break
        }
    }
    return $idx
}

function Try-ParseNum([string]$raw, [ref]$outVal) {
    if ([string]::IsNullOrWhiteSpace($raw)) { return $false }
    $clean = $raw.Trim().Replace(',', '.')
    return [double]::TryParse($clean, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, $outVal)
}

function Parse-BackupField([string]$raw) {
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return @{ HasValue = $false; Num = 0; Display = "-"; Raw = "" }
    }
    $t = ($raw -replace '\s+', ' ').Trim()
    if ($t -eq "-" -or $t -match '^(?i)n/?a$') {
        return @{ HasValue = $false; Num = 0; Display = "-"; Raw = $t }
    }
    $d = 0.0
    if (Try-ParseNum $t ([ref]$d)) {
        $n = [int][Math]::Round($d)
        return @{ HasValue = $true; Num = $n; Display = "$n"; Raw = $t }
    }
    if ($t -match '(\d+)\s*\(([^)]+)\)') {
        $n = [int]$Matches[1]
        $detail = $Matches[2].Trim().ToLowerInvariant()
        return @{ HasValue = $true; Num = $n; Display = "$n $detail"; Raw = $t }
    }
    if ($t -match '(\d+)') {
        $n = [int]$Matches[1]
        return @{ HasValue = $true; Num = $n; Display = $t; Raw = $t }
    }
    return @{ HasValue = $false; Num = 0; Display = $t; Raw = $t }
}

function Normalize-CenterName([string]$raw, [hashtable]$aliasLog) {
    $t = ($raw -replace '\s+', ' ').Trim()
    $t = [regex]::Replace($t, '^(?i)centro\s+', '').Trim()
    # Correcciones de tipeo históricas conocidas
    if ($t -match '^(?i)hueihe$') {
        $aliasLog["$t -> Hueihue"] = $true
        $t = "Hueihue"
    }
    return $t
}

function Clean-Observation([string]$Value) {
    if ([string]::IsNullOrWhiteSpace($Value)) { return "Sin novedad." }
    $text = ($Value -replace '\s+', ' ').Trim()
    if ($text -eq "-" -or $text -match '^(?i)n/?a$') { return "Sin novedad." }
    $corrections = [ordered]@{
        '\bfianles\b'                                       = 'finales'
        '\baporx\b'                                         = 'aprox'
        '\bsegunada\b'                                      = 'segunda'
        '\bprimera de semana\b'                             = 'primera semana'
        '\bcocechadas\b'                                    = 'cosechadas'
        '(?<=\d\s+)cosechas\b'                              = 'cosechadas'
        '\baun\b'                                           = 'aún'
        '\bno esta\b'                                       = 'no está'
        '\bbuso\b'                                          = 'buzo'
        '\bbusos\b'                                         = 'buzos'
        '\bcheckeo\b'                                       = 'chequeo'
        '\bhe hicieron\b'                                   = 'e hicieron'
        '\bremplazar\b'                                     = 'reemplazar'
        '\bcaida\b'                                         = 'caída'
        '\bcaidas\b'                                        = 'caídas'
        '\bveian\b'                                         = 'veían'
        '\brevision\b'                                      = 'revisión'
        '\bultima\b'                                        = 'última'
        '\bproxima\b'                                       = 'próxima'
        '\bdemas\b'                                         = 'demás'
        '\bsolicitaran\b'                                   = 'solicitarán'
        '\bmas cámaras\b'                                   = 'más cámaras'
        '\bdejo de dar imagen\b'                            = 'dejó de dar imagen'
        '\btermino\b'                                       = 'término'
        '\bFecha de término aprox\.?\s+(?=\d|primera|segunda|tercera|cuarta|última|mediados|principios|finales)' = 'Término aprox.: '
        '\bTérmino de cosecha\s+(?=\d|primera|segunda|tercera|cuarta|última|mediados|principios|finales)' = 'Término: '
        '\bDiciembre\b'                                     = 'diciembre'
        '\bEnero\b'                                         = 'enero'
        '\bFebrero\b'                                       = 'febrero'
        '\bMarzo\b'                                         = 'marzo'
        '\bJaula(?=\s+\d+\s+y\s+\d+)'                       = 'Jaulas'
        '(?<=\s)Jaulas\b'                                   = 'jaulas'
        '\bCosechadas\b'                                    = 'cosechadas'
        '\btecnicos\b'                                      = 'técnicos'
        '\benergia\b'                                       = 'energía'
        '\bunica\b'                                         = 'única'
        '\bcamara\b'                                        = 'cámara'
        '\bcamaras\b'                                       = 'cámaras'
        '\bpc\b'                                            = 'PC'
        ',\s*el resto del monitoreo funcionando correctamente' = '; resto del monitoreo correcto'
        ',\s*fecha término'                                 = '. Término'
    }
    foreach ($pattern in $corrections.Keys) {
        $text = [regex]::Replace($text, $pattern, $corrections[$pattern], 'IgnoreCase')
    }
    $text = ($text -replace '\s+', ' ').Trim()
    $text = [regex]::Replace($text, '(?<=\.\s+)([a-zñáéíóú])', { param($m) $m.Value.ToUpperInvariant() })
    if ($text.Length -gt 0) {
        $text = $text.Substring(0, 1).ToUpperInvariant() + $text.Substring(1)
    }
    if ($text -and $text -notmatch '[.!?]$') { $text += '.' }
    return $text
}

function Classify-Sensor([string]$raw) {
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return @{ Label = "-"; Status = "muted"; Raw = "" }
    }
    $t = ($raw -replace '\s+', ' ').Trim()
    if ($t -eq "-" -or $t -match '^(?i)n/?a$') {
        return @{ Label = "-"; Status = "muted"; Raw = $t }
    }
    $n = Remove-Diacritics $t
    if ($n -match 'pendiente|dashboard|no esta actualizado|sin actualizar|por actualizar|no actualizado') {
        return @{ Label = "Pendiente"; Status = "warn"; Raw = $t }
    }
    if ($n -match 'falla|mal estado|error|sin senal|desconect|danad|problema|alerta') {
        return @{ Label = "Alerta"; Status = "alert"; Raw = $t }
    }
    if ($n -match 'buen|excelente|optimo') {
        return @{ Label = "Bueno"; Status = "ok"; Raw = $t }
    }
    if ($n -match 'normal|ok|operativ|correct') {
        return @{ Label = "Normal"; Status = "ok"; Raw = $t }
    }
    return @{ Label = $t; Status = "ok"; Raw = $t }
}

function Join-SpanishList([string[]]$items) {
    if (-not $items -or $items.Count -eq 0) { return "" }
    if ($items.Count -eq 1) { return $items[0] }
    $last = $items[$items.Count - 1]
    $conj = if ($last -match '^(?i)h?i') { "e" } else { "y" }
    if ($items.Count -eq 2) { return "$($items[0]) $conj $last" }
    $head = ($items[0..($items.Count - 2)] -join ", ")
    return "$head $conj $last"
}

function Get-LogoDataUri([string]$filePath) {
    if (-not (Test-Path -LiteralPath $filePath)) { return "" }
    $bytes = [System.IO.File]::ReadAllBytes($filePath)
    $b64 = [Convert]::ToBase64String($bytes)
    $ext = [System.IO.Path]::GetExtension($filePath).ToLowerInvariant()
    $mime = if ($ext -eq ".jpg" -or $ext -eq ".jpeg") { "image/jpeg" } else { "image/png" }
    return "data:$mime;base64,$b64"
}

# ============================================================================
# Lector rápido de Excel (.xlsx vía ZipFile + XmlReader)
# ============================================================================
function Read-CompanyWorkbook([string]$empresaName, [string]$excelPath, [hashtable]$meta) {
    $fileName = Split-Path -Path $excelPath -Leaf
    $fileStream = New-Object System.IO.FileStream($excelPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $zip = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        # 1. Leer workbook.xml y relaciones
        $sr = New-Object System.IO.StreamReader($zip.GetEntry("xl/workbook.xml").Open())
        [xml]$wbXml = $sr.ReadToEnd(); $sr.Close()

        $sr = New-Object System.IO.StreamReader($zip.GetEntry("xl/_rels/workbook.xml.rels").Open())
        [xml]$relsXml = $sr.ReadToEnd(); $sr.Close()
        $relMap = @{}
        foreach ($r in $relsXml.Relationships.Relationship) {
            $relMap[$r.Id] = $r.Target
        }

        # 2. Leer sharedStrings.xml
        $shared = New-Object System.Collections.Generic.List[string]
        $ssEntry = $zip.GetEntry("xl/sharedStrings.xml")
        if ($null -ne $ssEntry) {
            $xr = [System.Xml.XmlReader]::Create($ssEntry.Open())
            while ($xr.Read()) {
                if ($xr.NodeType -eq 'Element' -and $xr.LocalName -eq 'si') {
                    $sub = $xr.ReadSubtree()
                    $sb = New-Object System.Text.StringBuilder
                    while ($sub.Read()) {
                        if ($sub.NodeType -eq 'Element' -and $sub.LocalName -eq 't') {
                            [void]$sb.Append($sub.ReadElementContentAsString())
                        }
                    }
                    $sub.Close()
                    $shared.Add($sb.ToString())
                }
            }
            $xr.Close()
        }

        # 3. Extraer número de semana del nombre del archivo
        $weekNum = 0
        if ($fileName -match '(?i)semana\s*(\d+)') {
            $weekNum = [int]$Matches[1]
        }

        # 4. Recorrer todas las pestañas fechadas
        $sheetList = New-Object System.Collections.Generic.List[hashtable]
        $aliasLog = @{}
        $discrepantHeaders = New-Object System.Collections.Generic.List[hashtable]
        $excludedTotal = 0
        $excludedExamples = @{}
        $sheetOrderIdx = 0

        foreach ($sh in $wbXml.workbook.sheets.sheet) {
            $shName = $sh.name.Trim()
            if ($shName -match '^(?i)consolidado$') { continue }
            if ($shName -notmatch '^(\d{1,2})[-/\.](\d{1,2})[-/\.](\d{2,4})') { continue }

            $day = [int]$Matches[1]
            $mon = [int]$Matches[2]
            $yr  = [int]$Matches[3]
            if ($yr -lt 100) { $yr += 2000 }
            try {
                $tabDate = [datetime]::new($yr, $mon, $day)
            } catch {
                continue
            }

            $sheetOrderIdx++
            $target = $relMap[$sh.id].TrimStart('/')
            if (-not $target.StartsWith('xl/')) { $target = "xl/$target" }
            $entry = $zip.GetEntry($target)
            if ($null -eq $entry) { continue }

            # Parsear filas y celdas con XmlReader
            $rows = @{}
            $rowNums = New-Object System.Collections.Generic.List[int]
            $xr = [System.Xml.XmlReader]::Create($entry.Open())
            $curRow = -1; $curMap = $null
            while ($xr.Read()) {
                if ($xr.NodeType -eq 'Element' -and $xr.LocalName -eq 'row') {
                    $curRow = [int]$xr.GetAttribute('r')
                    $curMap = @{}
                    $rows[$curRow] = $curMap
                    $rowNums.Add($curRow)
                } elseif ($xr.NodeType -eq 'Element' -and $xr.LocalName -eq 'c' -and $null -ne $curMap) {
                    $cRef = $xr.GetAttribute('r')
                    $cType = $xr.GetAttribute('t')
                    if (-not $xr.IsEmptyElement) {
                        $sub = $xr.ReadSubtree()
                        $val = ""
                        while ($sub.Read()) {
                            if ($sub.NodeType -eq 'Element' -and $sub.LocalName -eq 'v') {
                                $val = $sub.ReadElementContentAsString()
                            } elseif ($sub.NodeType -eq 'Element' -and $sub.LocalName -eq 't' -and $cType -eq 'inlineStr') {
                                $val += $sub.ReadElementContentAsString()
                            }
                        }
                        $sub.Close()
                        if ($cType -eq 's' -and $val -ne "") {
                            $idxVal = [int]$val
                            if ($idxVal -ge 0 -and $idxVal -lt $shared.Count) {
                                $val = $shared[$idxVal]
                            }
                        }
                        $curMap[(Convert-ColRefToIndex $cRef)] = $val.Trim()
                    }
                }
            }
            $xr.Close()

            # Detectar fila de encabezados (columnas 1..5, filas 1..10)
            $headerRow = 0
            $colCentro = 1
            foreach ($rk in $rowNums) {
                if ($rk -gt 10) { break }
                $rm = $rows[$rk]
                for ($cTest = 1; $cTest -le 5; $cTest++) {
                    if ($rm.ContainsKey($cTest) -and (Remove-Diacritics $rm[$cTest]) -like '*centro*') {
                        $headerRow = $rk
                        $colCentro = $cTest
                        break
                    }
                }
                if ($headerRow -gt 0) { break }
            }
            if ($headerRow -eq 0) { continue }

            # Verificar discrepancia entre fecha de pestaña y encabezado interno
            foreach ($rk in $rowNums) {
                if ($rk -ge $headerRow) { break }
                foreach ($v in $rows[$rk].Values) {
                    if ($v -match '(\d{1,2})[-/\.](\d{1,2})[-/\.](\d{2,4})') {
                        $hd = [int]$Matches[1]; $hm = [int]$Matches[2]; $hy = [int]$Matches[3]
                        if ($hy -lt 100) { $hy += 2000 }
                        try {
                            $hdrDate = [datetime]::new($hy, $hm, $hd)
                            if ($hdrDate -ne $tabDate) {
                                $discrepantHeaders.Add(@{
                                    TabName    = $shName
                                    TabDate    = $tabDate
                                    HeaderDate = $hdrDate
                                })
                            }
                        } catch {}
                        break
                    }
                }
            }

            # Mapear columnas dinámicamente
            $hRow = $rows[$headerRow]
            $cRegion = 0; $cPonton = 0; $cJaulas = 0; $cCamsJaula = 0
            $cSinVis = 0; $cMortInv = 0; $cMortSinVis = 0
            $cRespCam = 0; $cTxResp = 0; $cRemoto = 0
            $cDomos = 0; $cSensores = 0; $cFunc = 0; $cObs = 0

            $maxCol = 1
            foreach ($ck in ($hRow.Keys | Sort-Object)) {
                if ($ck -gt $maxCol) { $maxCol = $ck }
                $ht = Remove-Diacritics $hRow[$ck]
                if ($ck -eq $colCentro) { continue }
                elseif ($ht -like '*region*') { $cRegion = $ck }
                elseif ($ht -like '*ponton*') { $cPonton = $ck }
                elseif ($ht -like '*total*jaula*') { $cJaulas = $ck }
                elseif ($ht -like '*camara*por*jaula*' -or $ht -like '*camara*jaula*') { $cCamsJaula = $ck }
                elseif ($ht -like '*mortalidad*sin visual*') { $cMortSinVis = $ck }
                elseif ($ht -like '*camara*mortalidad*') { $cMortInv = $ck }
                elseif ($ht -like '*sin visual*') { $cSinVis = $ck }
                elseif ($ht -like '*id*camara*respaldo*') { continue }
                elseif ($ht -like '*camara*respaldo*') { $cRespCam = $ck }
                elseif ($ht -like '*tx*respaldo*') { $cTxResp = $ck }
                elseif ($ht -like '*conectividad*' -or $ht -like '*remoto*') { $cRemoto = $ck }
                elseif ($ht -like '*domo*') { $cDomos = $ck }
                elseif ($ht -like '*sensor*') { $cSensores = $ck }
                elseif ($ht -like '*porcentaje*funcionamiento*' -or $ht -like '*funcionamiento*') { $cFunc = $ck }
                elseif ($ht -like '*observaci*') { $cObs = $ck }
            }

            # Fallback para Pontón sin encabezado (Mowi tiene Pontón en col 3 sin encabezado)
            if ($cPonton -eq 0 -and $cRegion -gt 0) {
                $candPonton = $cRegion + 1
                if (-not $hRow.ContainsKey($candPonton) -or [string]::IsNullOrWhiteSpace($hRow[$candPonton])) {
                    foreach ($rk in $rowNums) {
                        if ($rk -le $headerRow) { continue }
                        if ($rows[$rk].ContainsKey($candPonton) -and -not [string]::IsNullOrWhiteSpace($rows[$rk][$candPonton])) {
                            $cPonton = $candPonton
                            break
                        }
                    }
                }
            }

            # Fallback para Observaciones sin encabezado (justo después de Porcentaje de funcionamiento)
            if ($cObs -eq 0 -and $cFunc -gt 0) {
                $candObs = $cFunc + 1
                if (-not $hRow.ContainsKey($candObs) -or [string]::IsNullOrWhiteSpace($hRow[$candObs])) {
                    foreach ($rk in $rowNums) {
                        if ($rk -le $headerRow) { continue }
                        if ($rows[$rk].ContainsKey($candObs) -and -not [string]::IsNullOrWhiteSpace($rows[$rk][$candObs])) {
                            $cObs = $candObs
                            break
                        }
                    }
                }
            }

            # Leer registros de centros de esta pestaña
            $records = New-Object System.Collections.Generic.List[hashtable]
            $shObs = 0; $shFailStd = 0; $shFailMort = 0

            foreach ($rk in $rowNums) {
                if ($rk -le $headerRow) { continue }
                $rm = $rows[$rk]
                $rawCentro = if ($rm.ContainsKey($colCentro)) { $rm[$colCentro] } else { "" }
                if ([string]::IsNullOrWhiteSpace($rawCentro) -or $rawCentro -eq "-" -or $rawCentro -match '^(?i)(centro$|total\b|promedio\b)' -or $rawCentro -like '*Feed Center*') {
                    continue
                }

                $jRaw = if ($cJaulas -gt 0 -and $rm.ContainsKey($cJaulas)) { $rm[$cJaulas] } else { "" }
                $cpjRaw = if ($cCamsJaula -gt 0 -and $rm.ContainsKey($cCamsJaula)) { $rm[$cCamsJaula] } else { "" }
                $jVal = 0.0; $cpjVal = 0.0
                $okJ = Try-ParseNum $jRaw ([ref]$jVal)
                $okC = Try-ParseNum $cpjRaw ([ref]$cpjVal)

                if (-not $okJ -or -not $okC -or $jVal -le 0 -or $cpjVal -le 0) {
                    $excludedTotal++
                    if ($cpjRaw -match '(?i)camara' -and -not $okJ) {
                        $cKey = (Normalize-CenterName $rawCentro $aliasLog)
                        if (-not $excludedExamples.ContainsKey($cKey)) { $excludedExamples[$cKey] = 0 }
                        $excludedExamples[$cKey]++
                    }
                    continue
                }

                $centroNorm = Normalize-CenterName $rawCentro $aliasLog
                $regRaw = if ($cRegion -gt 0 -and $rm.ContainsKey($cRegion)) { $rm[$cRegion].Trim().ToUpperInvariant() } else { "" }
                $pontonRaw = if ($cPonton -gt 0 -and $rm.ContainsKey($cPonton)) { $rm[$cPonton].Trim() } else { "" }
                $jaulas = [int][Math]::Round($jVal)
                $cpj = [int][Math]::Round($cpjVal)
                $camBase = $jaulas * $cpj

                $fsVal = 0.0; $fmVal = 0.0; $mortInvVal = 0.0
                if ($cSinVis -gt 0 -and $rm.ContainsKey($cSinVis)) { Try-ParseNum $rm[$cSinVis] ([ref]$fsVal) | Out-Null }
                if ($cMortSinVis -gt 0 -and $rm.ContainsKey($cMortSinVis)) { Try-ParseNum $rm[$cMortSinVis] ([ref]$fmVal) | Out-Null }
                $hasMortInv = $false
                if ($cMortInv -gt 0 -and $rm.ContainsKey($cMortInv) -and (Try-ParseNum $rm[$cMortInv] ([ref]$mortInvVal))) { $hasMortInv = $true }

                $fs = [int][Math]::Round($fsVal)
                $fm = [int][Math]::Round($fmVal)
                $ft = $fs + $fm

                $respRawVal = if ($cRespCam -gt 0 -and $rm.ContainsKey($cRespCam)) { $rm[$cRespCam] } else { "" }
                $respInfo = Parse-BackupField $respRawVal
                $txVal = 0.0; $hasTx = $false
                if ($cTxResp -gt 0 -and $rm.ContainsKey($cTxResp) -and (Try-ParseNum $rm[$cTxResp] ([ref]$txVal))) { $hasTx = $true }

                $remRaw = if ($cRemoto -gt 0 -and $rm.ContainsKey($cRemoto)) { $rm[$cRemoto].Trim() } else { "" }
                $remNorm = Remove-Diacritics $remRaw
                $remVal = $null
                if ($remNorm -match '^si\b') { $remVal = "Sí" }
                elseif ($remNorm -match '^no\b') { $remVal = "No" }

                $domoPct = $null
                if ($cDomos -gt 0 -and $rm.ContainsKey($cDomos)) {
                    $dRaw = $rm[$cDomos].Trim().Replace('%', '')
                    $dNum = 0.0
                    if (Try-ParseNum $dRaw ([ref]$dNum)) {
                        if ($dNum -le 1.0 -and $rm[$cDomos] -notlike '*%*') { $dNum = $dNum * 100.0 }
                        $domoPct = [Math]::Round($dNum, 2)
                    }
                }

                $sensorRaw = if ($cSensores -gt 0 -and $rm.ContainsKey($cSensores)) { $rm[$cSensores] } else { "" }
                $sensorInfo = Classify-Sensor $sensorRaw

                $obsRaw = if ($cObs -gt 0 -and $rm.ContainsKey($cObs)) { $rm[$cObs] } else { "" }
                $obsClean = Clean-Observation $obsRaw

                $funcPct = if ($camBase -gt 0) { [Math]::Round((($camBase - $ft) / $camBase) * 100.0, 2) } else { 100.0 }

                $records.Add(@{
                    Centro       = $centroNorm
                    Region       = $regRaw
                    Ponton       = $pontonRaw
                    Jaulas       = $jaulas
                    CamsPorJaula = $cpj
                    CamBase      = $camBase
                    MortInv      = if ($hasMortInv) { [int][Math]::Round($mortInvVal) } else { $null }
                    SinVisStd    = $fs
                    SinVisMort   = $fm
                    SinVisTotal  = $ft
                    RespHasVal   = $respInfo.HasValue
                    RespNum      = $respInfo.Num
                    RespDisplay  = $respInfo.Display
                    TxHasVal     = $hasTx
                    TxNum        = if ($hasTx) { [int][Math]::Round($txVal) } else { 0 }
                    AccesoRemoto = $remVal
                    DomoPct      = $domoPct
                    SensorLabel  = $sensorInfo.Label
                    SensorStatus = $sensorInfo.Status
                    SensorRaw    = $sensorInfo.Raw
                    FuncPct      = $funcPct
                    ObsRaw       = $obsRaw
                    ObsClean     = $obsClean
                })

                $shObs += $camBase
                $shFailStd += $fs
                $shFailMort += $fm
            }

            if ($records.Count -eq 0) { continue }

            $sheetList.Add(@{
                OrderIdx     = $sheetOrderIdx
                TabName      = $shName
                Date         = $tabDate
                Year         = $yr
                Month        = $mon
                Day          = $day
                HasSensores  = ($cSensores -gt 0)
                HasDomos     = ($cDomos -gt 0)
                HasMortInv   = ($cMortInv -gt 0)
                HasMortCol   = ($cMortSinVis -gt 0)
                Obs          = $shObs
                FailStd      = $shFailStd
                FailMort     = $shFailMort
                FailTotal    = ($shFailStd + $shFailMort)
                Records      = $records
            })
        }

        if ($sheetList.Count -eq 0) {
            throw "No se encontraron pestañas fechadas con datos válidos en $fileName"
        }

        # Ordenar cronológicamente (más antiguo -> más reciente)
        $sortedSheets = @($sheetList | Sort-Object @{Expression = { $_.Date }; Ascending = $true }, @{Expression = { $_.OrderIdx }; Descending = $true })
        $firstSheet   = $sortedSheets[0]
        $latestSheet  = $sortedSheets[$sortedSheets.Count - 1]
        $currentYear  = $latestSheet.Year
        $latestMonth  = $latestSheet.Month

        if ($weekNum -le 0) {
            $cal = [System.Globalization.CultureInfo]::InvariantCulture.Calendar
            $weekNum = $cal.GetWeekOfYear($latestSheet.Date, [System.Globalization.CalendarWeekRule]::FirstFourDayWeek, [System.DayOfWeek]::Monday)
        }

        # ====================================================================
        # MÉTRICAS SEMANALES (Última pestaña)
        # ====================================================================
        $curRecs = $latestSheet.Records
        $curCentrosCount = $curRecs.Count
        $curJaulas = 0; $curCamBase = 0; $curMortInv = 0
        $curFailStd = 0; $curFailMort = 0; $curFailTotal = 0
        $curRespTotal = 0; $curRespWithStock = 0; $curTxTotal = 0
        $zeroBackupCenters = New-Object System.Collections.Generic.List[string]
        $remYes = 0; $remNoCenters = New-Object System.Collections.Generic.List[string]
        $sensorOk = 0; $sensorPendingCenters = New-Object System.Collections.Generic.List[string]; $sensorAlertCenters = New-Object System.Collections.Generic.List[string]
        $domoSum = 0.0; $domoCount = 0; $domoBelow100 = New-Object System.Collections.Generic.List[string]
        $regMap = @{}
        $latestCentersOut = New-Object System.Collections.Generic.List[hashtable]

        foreach ($rec in $curRecs) {
            $curJaulas += $rec.Jaulas
            $curCamBase += $rec.CamBase
            if ($null -ne $rec.MortInv) { $curMortInv += $rec.MortInv }
            $curFailStd += $rec.SinVisStd
            $curFailMort += $rec.SinVisMort
            $curFailTotal += $rec.SinVisTotal

            $obsNormRec = Remove-Diacritics $rec.ObsRaw
            $isHarvestOrOff = ($obsNormRec -match 'cosech|monitoreo apagado|sin alimentaci')

            if ($rec.RespHasVal) {
                $curRespTotal += $rec.RespNum
                if ($rec.RespNum -gt 0) { $curRespWithStock++ }
                elseif (-not $isHarvestOrOff) { $zeroBackupCenters.Add($rec.Centro) }
            }
            if ($rec.TxHasVal) { $curTxTotal += $rec.TxNum }

            if ($rec.AccesoRemoto -eq "Sí") { $remYes++ }
            elseif ($rec.AccesoRemoto -eq "No") { $remNoCenters.Add($rec.Centro) }

            if ($latestSheet.HasSensores) {
                if ($rec.SensorStatus -eq "ok") { $sensorOk++ }
                elseif ($rec.SensorStatus -eq "warn") { $sensorPendingCenters.Add($rec.Centro) }
                elseif ($rec.SensorStatus -eq "alert") { $sensorAlertCenters.Add($rec.Centro) }
            }

            if ($null -ne $rec.DomoPct) {
                $domoSum += $rec.DomoPct
                $domoCount++
                if ($rec.DomoPct -lt 100.0) { $domoBelow100.Add($rec.Centro) }
            }

            # Observación enriquecida para tabla Página 2
            $displayObs = $rec.ObsClean
            if ($latestSheet.HasSensores -and $rec.SensorStatus -eq "warn") {
                if ($displayObs -eq "Sin novedad.") {
                    $displayObs = "Sensor aún no actualizado en el dashboard."
                } elseif ((Remove-Diacritics $displayObs) -notmatch 'dashboard|sensor') {
                    $displayObs = "$displayObs Sensor aún no actualizado en el dashboard."
                }
            } elseif ($latestSheet.HasSensores -and $rec.SensorStatus -eq "alert") {
                if ($displayObs -eq "Sin novedad.") {
                    $displayObs = "Sensor con alerta reportada ($($rec.SensorRaw))."
                } else {
                    $displayObs = "$displayObs Sensor: $($rec.SensorRaw)."
                }
            }

            $latestCentersOut.Add([ordered]@{
                centro        = $rec.Centro
                region        = $rec.Region
                ponton        = if ($rec.Ponton) { $rec.Ponton } else { "-" }
                jaulas        = $rec.Jaulas
                camsPorJaula  = $rec.CamsPorJaula
                camBase       = $rec.CamBase
                mortInv       = $rec.MortInv
                sinVisStd     = $rec.SinVisStd
                sinVisMort    = $rec.SinVisMort
                sinVisTotal   = $rec.SinVisTotal
                respDisplay    = $rec.RespDisplay
                respNum        = $rec.RespNum
                respHasVal     = $rec.RespHasVal
                isHarvestOrOff = $isHarvestOrOff
                txNum          = $rec.TxNum
                accesoRemoto  = if ($rec.AccesoRemoto) { $rec.AccesoRemoto } else { "-" }
                domoPct       = $rec.DomoPct
                sensorLabel   = $rec.SensorLabel
                sensorStatus  = $rec.SensorStatus
                funcPct       = $rec.FuncPct
                obs           = $displayObs
            })

            $rKey = if ($rec.Region) { $rec.Region } else { "S/R" }
            if (-not $regMap.ContainsKey($rKey)) {
                $regMap[$rKey] = @{
                    Code = $rKey
                    Name = if ($regionFullNames.ContainsKey($rKey)) { $regionFullNames[$rKey] } else { $rKey }
                    ShortName = if ($regionShortNames.ContainsKey($rKey)) { $regionShortNames[$rKey] } else { $rKey }
                    Centros = 0; Jaulas = 0; CamBase = 0; SinVisStd = 0; SinVisMort = 0; SinVisTotal = 0; RemYes = 0
                }
            }
            $regMap[$rKey].Centros++
            $regMap[$rKey].Jaulas += $rec.Jaulas
            $regMap[$rKey].CamBase += $rec.CamBase
            $regMap[$rKey].SinVisStd += $rec.SinVisStd
            $regMap[$rKey].SinVisMort += $rec.SinVisMort
            $regMap[$rKey].SinVisTotal += $rec.SinVisTotal
            if ($rec.AccesoRemoto -eq "Sí") { $regMap[$rKey].RemYes++ }
        }

        $regionsSorted = @($regMap.Values | Sort-Object @{Expression = { if ($regionOrder.ContainsKey($_.Code)) { $regionOrder[$_.Code] } else { 99 } }}, Name)
        $regionsOut = New-Object System.Collections.Generic.List[hashtable]
        foreach ($rg in $regionsSorted) {
            $rFunc = if ($rg.CamBase -gt 0) { [Math]::Round((($rg.CamBase - $rg.SinVisTotal) / $rg.CamBase) * 100.0, 2) } else { 100.0 }
            $regionsOut.Add([ordered]@{
                code        = $rg.Code
                name        = $rg.Name
                shortName   = $rg.ShortName
                centros     = $rg.Centros
                jaulas      = $rg.Jaulas
                camBase     = $rg.CamBase
                sinVisStd   = $rg.SinVisStd
                sinVisMort  = $rg.SinVisMort
                sinVisTotal = $rg.SinVisTotal
                funcPct     = $rFunc
                remYes      = $rg.RemYes
            })
        }

        $curFuncPct = if ($curCamBase -gt 0) { [Math]::Round((($curCamBase - $curFailTotal) / $curCamBase) * 100.0, 2) } else { 100.0 }
        $curFuncPctStd = if ($curCamBase -gt 0) { [Math]::Round((($curCamBase - $curFailStd) / $curCamBase) * 100.0, 2) } else { 100.0 }
        $remPct = if ($curCentrosCount -gt 0) { [Math]::Round(($remYes / $curCentrosCount) * 100.0, 2) } else { 0.0 }

        # Subtítulo de KPI Centros
        $centrosSub = ""
        if ($regionsSorted.Count -gt 1) {
            $parts = $regionsSorted | ForEach-Object { "$($_.Centros) en $($_.ShortName)" }
            $centrosSub = $parts -join " / "
        } elseif ($curCentrosCount -le 3) {
            $namesStr = Join-SpanishList ($curRecs | ForEach-Object { $_.Centro })
            $centrosSub = "$namesStr en $($regionsSorted[0].ShortName)"
        } else {
            $centrosSub = "$curCentrosCount en $($regionsSorted[0].ShortName)"
        }

        # Tarjetas de servicios complementarios (3 tarjetas orientadas al cliente)
        $txWithStock = @($curRecs | Where-Object { $_.TxHasVal -and $_.TxNum -gt 0 }).Count
        $txSub = if ($curCentrosCount -le 3) {
            $txParts = @($curRecs | Where-Object { $_.TxNum -gt 0 } | ForEach-Object { "$($_.TxNum) en $($_.Centro)" })
            if ($txParts.Count -gt 0) { "$(Join-SpanishList $txParts)." } else { "Sin TX de respaldo informados al corte." }
        } else {
            "$txWithStock de $curCentrosCount centros informan TX de respaldo."
        }

        $respSub = ""
        if ($curCentrosCount -le 3) {
            $detailParts = $curRecs | ForEach-Object { "$($_.RespDisplay) en $($_.Centro)" }
            $respSub = ($detailParts -join ", ") + "."
        } else {
            $respSub = "$curRespWithStock de $curCentrosCount centros informan stock disponible."
        }

        $thirdServiceCard = $null
        if ($latestSheet.HasSensores) {
            $sParts = @()
            $sParts += "$sensorOk en estado normal/bueno"
            if ($sensorPendingCenters.Count -gt 0) {
                $sParts += "$($sensorPendingCenters.Count) pendiente$(if ($sensorPendingCenters.Count -ne 1) {'s'}) de actualización en dashboard"
            }
            if ($sensorAlertCenters.Count -gt 0) {
                $sParts += "$($sensorAlertCenters.Count) con alerta"
            }
            $thirdServiceCard = [ordered]@{
                type    = "sensores"
                value   = "$sensorOk/$curCentrosCount"
                title   = "Sensores informados"
                sub     = ($sParts -join "; ") + "."
                tone    = if ($sensorAlertCenters.Count -gt 0) { "alert" } elseif ($sensorPendingCenters.Count -gt 0) { "blue" } else { "teal" }
            }
        } elseif ($domoCount -gt 0) {
            $avgDomo = [Math]::Round($domoSum / $domoCount, 2)
            $domoValStr = if ($avgDomo -eq 100) { "100%" } else { ("{0:N2}%" -f $avgDomo).Replace('.', ',') }
            $domoSub = if ($domoBelow100.Count -eq 0) {
                if ($domoCount -eq 2) { "Ambos centros informan 100% de funcionamiento de domos." }
                else { "Los $domoCount centros informados reportan 100% de funcionamiento de domos." }
            } else {
                "$($domoCount - $domoBelow100.Count) de $domoCount centros al 100%; revisar $(Join-SpanishList $domoBelow100.ToArray())."
            }
            $thirdServiceCard = [ordered]@{
                type    = "domos"
                value   = $domoValStr
                title   = "Estado de domos"
                sub     = $domoSub
                tone    = if ($domoBelow100.Count -gt 0) { "warn" } else { "teal" }
            }
        } else {
            $thirdServiceCard = [ordered]@{
                type    = "tx"
                value   = "$curTxTotal"
                title   = "TX de respaldo"
                sub     = "Unidades de transmisión de respaldo informadas al corte."
                tone    = "blue"
            }
        }

        # ====================================================================
        # RACHA CONSECUTIVA SIN PÉRDIDAS DE VISUAL
        # ====================================================================
        $streakCount = 0; $streakObs = 0
        $streakStart = $null; $streakEnd = $latestSheet.Date
        for ($i = $sortedSheets.Count - 1; $i -ge 0; $i--) {
            if ($sortedSheets[$i].FailTotal -eq 0) {
                $streakCount++
                $streakObs += $sortedSheets[$i].Obs
                $streakStart = $sortedSheets[$i].Date
            } else {
                break
            }
        }

        # ====================================================================
        # AGREGADOS HISTÓRICOS POR AÑO, MES, REGIÓN Y CENTRO
        # ====================================================================
        $yearMap = @{}
        $yearMonthMap = @{} # "yyyy-MM" -> stats
        $curYearRegMap = @{}
        $curYearCenterMap = @{}
        $allValidRows = 0
        $histObs = 0; $histFailStd = 0; $histFailMort = 0; $histReports = $sortedSheets.Count
        $curYearZeroFailReports = 0
        $curYearReportsCount = 0

        # Para mayor concentración histórica y excepciones de cosecha
        $peakEvent = $null # registro de mayor failTotal en una sola pestaña
        $harvestExceptions = New-Object System.Collections.Generic.List[hashtable]
        $centerMonthlyFails = @{} # "Centro|yyyy-MM" -> { Fail, ObsTexts }

        foreach ($sh in $sortedSheets) {
            $y = $sh.Year; $m = $sh.Month
            if (-not $yearMap.ContainsKey($y)) {
                $yearMap[$y] = @{ Year = $y; Reports = 0; Obs = 0; FailStd = 0; FailMort = 0; FirstMonth = $m; LastMonth = $m }
            }
            $yearMap[$y].Reports++
            $yearMap[$y].Obs += $sh.Obs
            $yearMap[$y].FailStd += $sh.FailStd
            $yearMap[$y].FailMort += $sh.FailMort
            if ($m -lt $yearMap[$y].FirstMonth) { $yearMap[$y].FirstMonth = $m }
            if ($m -gt $yearMap[$y].LastMonth) { $yearMap[$y].LastMonth = $m }

            $ymKey = "{0:D4}-{1:D2}" -f $y, $m
            if (-not $yearMonthMap.ContainsKey($ymKey)) {
                $yearMonthMap[$ymKey] = @{ Year = $y; Month = $m; Reports = 0; Obs = 0; FailStd = 0; FailMort = 0; Days = (New-Object System.Collections.Generic.List[int]) }
            }
            $yearMonthMap[$ymKey].Reports++
            $yearMonthMap[$ymKey].Obs += $sh.Obs
            $yearMonthMap[$ymKey].FailStd += $sh.FailStd
            $yearMonthMap[$ymKey].FailMort += $sh.FailMort
            $yearMonthMap[$ymKey].Days.Add($sh.Day)

            $histObs += $sh.Obs
            $histFailStd += $sh.FailStd
            $histFailMort += $sh.FailMort

            if ($y -eq $currentYear) {
                $curYearReportsCount++
                if ($sh.FailTotal -eq 0) { $curYearZeroFailReports++ }
            }

            foreach ($rec in $sh.Records) {
                $allValidRows++
                if ($rec.SinVisTotal -gt 0) {
                    if ($null -eq $peakEvent -or $rec.SinVisTotal -gt $peakEvent.SinVis) {
                        $peakEvent = @{
                            Date   = $sh.Date
                            Year   = $y
                            Month  = $m
                            Centro = $rec.Centro
                            SinVis = $rec.SinVisTotal
                            Obs    = $rec.ObsRaw
                        }
                    }
                    # Detectar excepción de cosecha (cámaras sin visual corresponden explícitamente a jaulas cosechadas)
                    $obsNorm = Remove-Diacritics $rec.ObsRaw
                    if ($obsNorm -match 'sin visual.*cosechad|cosechad.*sin visual|ya fueron cosechad') {
                        $harvestExceptions.Add(@{
                            Date   = $sh.Date
                            Centro = $rec.Centro
                            SinVis = $rec.SinVisTotal
                            Obs    = $rec.ObsRaw
                        })
                    }
                }

                if ($y -eq $currentYear) {
                    $rKey = if ($rec.Region) { $rec.Region } else { "S/R" }
                    if (-not $curYearRegMap.ContainsKey($rKey)) {
                        $curYearRegMap[$rKey] = @{ Code = $rKey; Obs = 0; FailStd = 0; FailMort = 0 }
                    }
                    $curYearRegMap[$rKey].Obs += $rec.CamBase
                    $curYearRegMap[$rKey].FailStd += $rec.SinVisStd
                    $curYearRegMap[$rKey].FailMort += $rec.SinVisMort

                    $cKey = $rec.Centro
                    if (-not $curYearCenterMap.ContainsKey($cKey)) {
                        $curYearCenterMap[$cKey] = @{ Centro = $cKey; Reports = 0; Obs = 0; FailStd = 0; FailMort = 0 }
                    }
                    $curYearCenterMap[$cKey].Reports++
                    $curYearCenterMap[$cKey].Obs += $rec.CamBase
                    $curYearCenterMap[$cKey].FailStd += $rec.SinVisStd
                    $curYearCenterMap[$cKey].FailMort += $rec.SinVisMort

                    # Seguimiento mensual de fallas/observaciones por centro para tabla Página 5 (casos como Mowi)
                    $cmKey = "$cKey|$ymKey"
                    if (-not $centerMonthlyFails.ContainsKey($cmKey)) {
                        $centerMonthlyFails[$cmKey] = @{ Centro = $cKey; Year = $y; Month = $m; Fail = 0; ObsList = (New-Object System.Collections.Generic.List[string]) }
                    }
                    $centerMonthlyFails[$cmKey].Fail += $rec.SinVisTotal
                    if (-not [string]::IsNullOrWhiteSpace($rec.ObsRaw) -and (Remove-Diacritics $rec.ObsRaw) -notmatch '^sin novedad') {
                        if ($rec.SinVisTotal -gt 0 -or (Remove-Diacritics $rec.ObsRaw) -match 'cambio|revision|repar|reemplaz') {
                            $centerMonthlyFails[$cmKey].ObsList.Add($rec.ObsClean)
                        }
                    }
                }
            }
        }

        $yearsSorted = @($yearMap.Keys | Sort-Object)
        $annualRows = New-Object System.Collections.Generic.List[hashtable]
        foreach ($yk in $yearsSorted) {
            $yd = $yearMap[$yk]
            $ft = $yd.FailStd + $yd.FailMort
            $rate = if ($yd.Obs -gt 0) { [Math]::Round(($ft / $yd.Obs) * 100.0, 2) } else { 0.0 }
            $rateStd = if ($yd.Obs -gt 0) { [Math]::Round(($yd.FailStd / $yd.Obs) * 100.0, 2) } else { 0.0 }
            $rateMort = if ($yd.Obs -gt 0) { [Math]::Round(($yd.FailMort / $yd.Obs) * 100.0, 2) } else { 0.0 }
            $func = [Math]::Round(100.0 - $rate, 2)
            $funcStd = [Math]::Round(100.0 - $rateStd, 2)
            $mortShare = if ($ft -gt 0) { [int][Math]::Round(($yd.FailMort / [double]$ft) * 100.0, 0) } else { 0 }
            $isCur = ($yk -eq $currentYear)
            $isPartialPrior = (-not $isCur -and $yd.FirstMonth -ge 9)
            $label = if ($isCur) {
                if ($yearsSorted.Count -eq 2 -and $yearMap[$yearsSorted[0]].FirstMonth -ge 9) { "$yk al corte" } else { "$yk *" }
            } elseif ($isPartialPrior) {
                "$yk parcial"
            } else {
                "$yk"
            }
            $annualRows.Add([ordered]@{
                year          = $yk
                label         = $label
                isCurrent     = $isCur
                isPartial     = ($isCur -or $isPartialPrior)
                reports       = $yd.Reports
                obs           = $yd.Obs
                sinVisStd     = $yd.FailStd
                sinVisMort    = $yd.FailMort
                sinVis        = $ft
                failRate      = $rate
                failRateStd   = $rateStd
                failRateMort  = $rateMort
                funcRate      = $func
                funcRateStd   = $funcStd
                mortSharePct  = $mortShare
                firstMonth    = $yd.FirstMonth
                lastMonth     = $yd.LastMonth
            })
        }

        $histFailTotal   = $histFailStd + $histFailMort
        $histFailRate    = if ($histObs -gt 0) { [Math]::Round(($histFailTotal / $histObs) * 100.0, 2) } else { 0.0 }
        $histFailRateStd = if ($histObs -gt 0) { [Math]::Round(($histFailStd / $histObs) * 100.0, 2) } else { 0.0 }
        $histFuncRate    = [Math]::Round(100.0 - $histFailRate, 2)
        $histFuncRateStd = [Math]::Round(100.0 - $histFailRateStd, 2)

        $curYearData = $annualRows | Where-Object { $_.year -eq $currentYear } | Select-Object -First 1
        $prevYearData = $annualRows | Where-Object { $_.year -eq ($currentYear - 1) } | Select-Object -First 1

        # Reducción relativa vs año anterior (solo cuando hay mejora respecto a año previo completo)
        $hasReductionVsPrev = $false
        $reductionPct = 0.0
        $reductionIsImprovement = $true
        $reductionLabel = ""
        $reductionSub = ""
        if ($null -ne $prevYearData -and -not $prevYearData.isPartial -and $prevYearData.obs -gt 0 -and $prevYearData.sinVis -gt 0) {
            $prevExact = $prevYearData.sinVis / [double]$prevYearData.obs
            $curExact  = $curYearData.sinVis / [double]$curYearData.obs
            $relDiff = (($prevExact - $curExact) / $prevExact) * 100.0
            if ($relDiff -gt 0) {
                $hasReductionVsPrev = $true
                $reductionIsImprovement = $true
                $reductionPct = [Math]::Round($relDiff, 1)
                $reductionLabel = "REDUCCIÓN VS. $($currentYear - 1)"
                $reductionSub   = "Reducción relativa de la tasa observada"
            }
        }

        # Serie mensual del año actual (Ene..Dic)
        $monthlyCurrent = New-Object System.Collections.Generic.List[hashtable]
        $cumObs = 0; $cumFail = 0
        $lastMonthDaysText = ""
        for ($m = 1; $m -le 12; $m++) {
            $ymKey = "{0:D4}-{1:D2}" -f $currentYear, $m
            if ($yearMonthMap.ContainsKey($ymKey)) {
                $md = $yearMonthMap[$ymKey]
                $ft = $md.FailStd + $md.FailMort
                $cumObs += $md.Obs
                $cumFail += $ft
                $mRate     = if ($md.Obs -gt 0) { [Math]::Round(($ft / $md.Obs) * 100.0, 2) } else { 0.0 }
                $mRateStd  = if ($md.Obs -gt 0) { [Math]::Round(($md.FailStd / $md.Obs) * 100.0, 2) } else { 0.0 }
                $mRateMort = if ($md.Obs -gt 0) { [Math]::Round(($md.FailMort / $md.Obs) * 100.0, 2) } else { 0.0 }
                $cRate     = if ($cumObs -gt 0) { [Math]::Round(($cumFail / $cumObs) * 100.0, 2) } else { 0.0 }
                $isPartialM = ($m -eq $latestMonth -and $latestSheet.Day -lt 28)
                if ($isPartialM) {
                    $daysSorted = @($md.Days | Sort-Object | ForEach-Object { "{0:D2}" -f $_ })
                    $lastMonthDaysText = "$(Join-SpanishList $daysSorted) de $($monthFull[$m])"
                }
                $monthlyCurrent.Add([ordered]@{
                    month           = $m
                    label           = if ($isPartialM) { "$($monthAbbr[$m]) *" } else { $monthAbbr[$m] }
                    shortLabel      = $monthAbbr[$m]
                    hasData         = $true
                    isPartial       = $isPartialM
                    reports         = $md.Reports
                    obs             = $md.Obs
                    sinVisStd       = $md.FailStd
                    sinVisMort      = $md.FailMort
                    sinVis          = $ft
                    monthlyRate     = $mRate
                    monthlyRateStd  = $mRateStd
                    monthlyRateMort = $mRateMort
                    monthlyFuncRate = [Math]::Round(100.0 - $mRate, 2)
                    cumRate         = $cRate
                    cumFuncRate     = [Math]::Round(100.0 - $cRate, 2)
                })
            } elseif ($m -le $latestMonth) {
                $cRate = if ($cumObs -gt 0) { [Math]::Round(($cumFail / $cumObs) * 100.0, 2) } else { 0.0 }
                $monthlyCurrent.Add([ordered]@{
                    month = $m; label = $monthAbbr[$m]; shortLabel = $monthAbbr[$m]
                    hasData = $false; isPartial = $false; reports = 0; obs = 0
                    sinVisStd = 0; sinVisMort = 0; sinVis = 0
                    monthlyRate = 0.0; monthlyRateStd = 0.0; monthlyRateMort = 0.0; monthlyFuncRate = 100.0
                    cumRate = $cRate; cumFuncRate = [Math]::Round(100.0 - $cRate, 2)
                })
            }
        }

        # Serie mensual de años previos (para Página 5)
        $priorYears = @($yearsSorted | Where-Object { $_ -lt $currentYear })
        $priorMonthlyMatrix = New-Object System.Collections.Generic.List[hashtable]
        if ($priorYears.Count -ge 2) {
            $yA = $priorYears[$priorYears.Count - 2]
            $yB = $priorYears[$priorYears.Count - 1]
            for ($m = 1; $m -le 12; $m++) {
                $kA = "{0:D4}-{1:D2}" -f $yA, $m
                $kB = "{0:D4}-{1:D2}" -f $yB, $m
                $dA = if ($yearMonthMap.ContainsKey($kA)) { $yearMonthMap[$kA] } else { @{ Reports=0; Obs=0; FailStd=0; FailMort=0 } }
                $dB = if ($yearMonthMap.ContainsKey($kB)) { $yearMonthMap[$kB] } else { @{ Reports=0; Obs=0; FailStd=0; FailMort=0 } }
                $fA = $dA.FailStd + $dA.FailMort
                $fB = $dB.FailStd + $dB.FailMort
                $rA = if ($dA.Obs -gt 0) { [Math]::Round(($fA / $dA.Obs) * 100.0, 2) } else { 0.0 }
                $rB = if ($dB.Obs -gt 0) { [Math]::Round(($fB / $dB.Obs) * 100.0, 2) } else { 0.0 }
                $priorMonthlyMatrix.Add([ordered]@{
                    month = $m; label = $monthAbbr[$m]
                    yARep = $dA.Reports; yAObs = $dA.Obs; yAFail = $fA; yARate = $rA
                    yBRep = $dB.Reports; yBObs = $dB.Obs; yBFail = $fB; yBRate = $rB
                })
            }
        } elseif ($priorYears.Count -eq 1) {
            $yA = $priorYears[0]
            for ($m = 1; $m -le 12; $m++) {
                $kA = "{0:D4}-{1:D2}" -f $yA, $m
                if ($yearMonthMap.ContainsKey($kA)) {
                    $dA = $yearMonthMap[$kA]
                    $fA = $dA.FailStd + $dA.FailMort
                    $rA = if ($dA.Obs -gt 0) { [Math]::Round(($fA / $dA.Obs) * 100.0, 2) } else { 0.0 }
                    $priorMonthlyMatrix.Add([ordered]@{
                        month = $m; label = $monthAbbr[$m]
                        reports = $dA.Reports; obs = $dA.Obs; sinVis = $fA
                        failRate = $rA; funcRate = [Math]::Round(100.0 - $rA, 2)
                    })
                }
            }
        }

        # Desglose año actual por región y por centro
        $curYearByReg = New-Object System.Collections.Generic.List[hashtable]
        foreach ($rg in ($curYearRegMap.Values | Sort-Object @{Expression = { if ($regionOrder.ContainsKey($_.Code)) { $regionOrder[$_.Code] } else { 99 } }}, Code)) {
            $ft = $rg.FailStd + $rg.FailMort
            $rate = if ($rg.Obs -gt 0) { [Math]::Round(($ft / $rg.Obs) * 100.0, 2) } else { 0.0 }
            $curYearByReg.Add([ordered]@{
                code = $rg.Code; obs = $rg.Obs; sinVisStd = $rg.FailStd; sinVisMort = $rg.FailMort
                sinVis = $ft; failRate = $rate; funcRate = [Math]::Round(100.0 - $rate, 2)
            })
        }

        $curYearByCenter = New-Object System.Collections.Generic.List[hashtable]
        $curCentersOrder = @($curRecs | ForEach-Object { $_.Centro })
        foreach ($ct in ($curYearCenterMap.Values | Sort-Object @{Expression = { $idx = $curCentersOrder.IndexOf($_.Centro); if ($idx -ge 0) { $idx } else { 999 } }}, @{Expression = { $_.FailStd + $_.FailMort }; Descending = $true })) {
            $ft = $ct.FailStd + $ct.FailMort
            $rate = if ($ct.Obs -gt 0) { [Math]::Round(($ft / $ct.Obs) * 100.0, 2) } else { 0.0 }
            $curYearByCenter.Add([ordered]@{
                centro     = $ct.Centro
                reports    = $ct.Reports
                obs        = $ct.Obs
                sinVisStd  = $ct.FailStd
                sinVisMort = $ct.FailMort
                sinVis     = $ft
                failRate   = $rate
                funcRate   = [Math]::Round(100.0 - $rate, 2)
            })
        }

        # Mes pico histórico y centro con mayor concentración en año actual
        $peakMonth = $null
        foreach ($ym in $yearMonthMap.Values) {
            $ft = $ym.FailStd + $ym.FailMort
            if ($ym.Obs -le 0 -or $ft -le 0) { continue }
            $rate = [Math]::Round(($ft / $ym.Obs) * 100.0, 2)
            if ($null -eq $peakMonth -or $rate -gt $peakMonth.Rate) {
                $peakMonth = @{ Year = $ym.Year; Month = $ym.Month; Rate = $rate; Fail = $ft; Obs = $ym.Obs }
            }
        }
        $topCenterCurYear = $curYearByCenter | Sort-Object @{Expression = { $_.sinVis }; Descending = $true } | Select-Object -First 1

        # Principales registros de pérdida de visual (para empresas con 1 año previo parcial como Mowi)
        $topCenterFailLog = New-Object System.Collections.Generic.List[hashtable]
        if ($priorYears.Count -eq 1 -and $null -ne $topCenterCurYear -and $topCenterCurYear.sinVis -gt 0) {
            $targetC = $topCenterCurYear.centro
            for ($m = 1; $m -le $latestMonth; $m++) {
                $cmKey = "$targetC|{0:D4}-{1:D2}" -f $currentYear, $m
                if ($centerMonthlyFails.ContainsKey($cmKey)) {
                    $cm = $centerMonthlyFails[$cmKey]
                    if ($cm.Fail -gt 0) {
                        $uniqueObs = @($cm.ObsList | Select-Object -Unique)
                        $obsSummary = if ($uniqueObs.Count -gt 0) { ($uniqueObs | Select-Object -First 2) -join " " } else { "Pérdida de visual registrada en planilla." }
                        if ($obsSummary.Length -gt 135) { $obsSummary = $obsSummary.Substring(0, 132).TrimEnd() + "..." }
                        $topCenterFailLog.Add([ordered]@{
                            periodo = "$($monthAbbr[$m]) $currentYear"
                            sinVis  = $cm.Fail
                            obs     = $obsSummary
                        })
                    }
                }
            }
            if ($streakCount -ge 2) {
                $topCenterFailLog.Add([ordered]@{
                    periodo = "$($monthAbbr[$streakStart.Month])-$($monthAbbr[$streakEnd.Month]) $currentYear"
                    sinVis  = 0
                    obs     = "Sin registros de pérdida de visual desde el $(Format-DateDayMonth $streakStart) ($streakCount reportes consecutivos)."
                })
            }
        }

        # ====================================================================
        # TEXTOS EJECUTIVOS AUTOMÁTICOS (editables luego en la vista HTML)
        # ====================================================================
        $clCulture = [System.Globalization.CultureInfo]::GetCultureInfo('es-CL')

        # 1. Página 1 — Callout Principal (Continuidad operacional y desempeño al corte)
        if ($curFailTotal -eq 0 -and $streakCount -ge 2) {
            $p1BlueTitle = "$streakCount reportes consecutivos al 100% de disponibilidad"
            $p1BlueBody  = "Desde el $(Format-DateDayMonth $streakStart) hasta el $(Format-DateDayMonth $streakEnd): $($streakObs.ToString('N0', $clCulture)) observaciones de cámara evaluadas con cero pérdidas de visual reportadas."
        } elseif ($curFailTotal -eq 0) {
            $p1BlueTitle = "Semana al 100,00% de disponibilidad operacional"
            $p1BlueBody  = "Al corte del $(Format-DateLong $latestSheet.Date) se evalúan $curCamBase cámaras base en $curCentrosCount centros sin registros de pérdida de visual."
        } elseif ($curFailStd -eq 0 -and $curFailMort -gt 0) {
            $affectedCenters = @($curRecs | Where-Object { $_.SinVisTotal -gt 0 } | ForEach-Object { "$($_.Centro) ($($_.SinVisTotal))" })
            $p1BlueTitle = "100,00% en cámaras estándar; $curFailMort incidencias solo en mortalidad"
            $p1BlueBody  = "Disponibilidad global semanal de $(('{0:N2}%' -f $curFuncPct).Replace('.', ',')) sobre $curCamBase cámaras base, con 100% de operatividad en monitoreo de alimentación. Las $curFailMort pérdidas al corte corresponden exclusivamente a cámaras de mortalidad en $(Join-SpanishList $affectedCenters)."
        } else {
            $affectedCenters = @($curRecs | Where-Object { $_.SinVisTotal -gt 0 } | ForEach-Object { "$($_.Centro) ($($_.SinVisTotal))" })
            $p1BlueTitle = "Disponibilidad semanal de $(('{0:N2}%' -f $curFuncPct).Replace('.', ',')) ($curFailTotal cámaras sin visual)"
            $p1BlueBody  = "Sobre $curCamBase cámaras base al corte: $curFailStd en cámaras estándar y $curFailMort en mortalidad. Pérdidas concentradas en $(Join-SpanishList $affectedCenters)."
        }

        # 2. Página 1 — Callout Ámbar (Consideración operacional)
        $opNotes = New-Object System.Collections.Generic.List[string]
        $monOffCenters = @($curRecs | Where-Object { (Remove-Diacritics $_.ObsRaw) -match 'monitoreo apagado|sin alimentaci' })
        $harvestCenters = @($curRecs | Where-Object { (Remove-Diacritics $_.ObsRaw) -match 'cosech' -and (Remove-Diacritics $_.ObsRaw) -notmatch 'monitoreo apagado' })
        $activeFailCenters = @($curRecs | Where-Object { $_.SinVisTotal -gt 0 })
        $diveCenters = @($curRecs | Where-Object { (Remove-Diacritics $_.ObsRaw) -match 'buzo' })

        if ($monOffCenters.Count -gt 0) {
            $c = $monOffCenters[0]
            $opNotes.Add("$($c.Centro) mantiene el monitoreo apagado por término de alimentación en etapa de cierre de cosecha. El resto de la flota activa opera con monitoreo normal al corte.")
        } elseif ($curFailStd -eq 0 -and $curFailMort -gt 0) {
            if ($diveCenters.Count -gt 0) {
                $dNames = Join-SpanishList ($diveCenters | ForEach-Object { $_.Centro })
                $opNotes.Add("El recambio de cámaras de mortalidad/cono requiere ventana de buceo programada ($dNames ya cuenta con cámaras de respaldo en sitio a la espera de buzos).")
            } else {
                $opNotes.Add("Las incidencias activas corresponden exclusivamente a cámaras de mortalidad/cono, cuyo recambio requiere coordinación de ventana de buceo.")
            }
        } elseif ($activeFailCenters.Count -gt 0) {
            $fNames = Join-SpanishList ($activeFailCenters | ForEach-Object { "$($_.Centro) ($($_.SinVisTotal))" })
            $opNotes.Add("Centros con pérdida de visual activa: $fNames ($curFailStd estándar y $curFailMort de mortalidad sin visual).")
        }
        if ($harvestCenters.Count -gt 0 -and $monOffCenters.Count -eq 0) {
            if ($harvestCenters.Count -eq 1) {
                $hc = $harvestCenters[0]
                $opNotes.Add("$($hc.Centro) informa: $($hc.ObsClean) La base de cálculo se mantiene según la planilla.")
            } else {
                $hNames = Join-SpanishList ($harvestCenters | ForEach-Object { $_.Centro })
                $opNotes.Add("$($harvestCenters.Count) centros informan proceso de cosecha activa ($hNames). La base de cálculo se mantiene según la planilla.")
            }
        }
        if ($opNotes.Count -eq 0) {
            $opNotes.Add("Todos los centros activos operan sin novedades críticas reportadas al corte. La base de cálculo corresponde a las cámaras informadas en planilla.")
        }
        $p1AmberBody = $opNotes -join " "

        # 3. Página 2 — Seguimiento recomendado (solo foco operacional del cliente)
        $followItems = New-Object System.Collections.Generic.List[string]
        if ($activeFailCenters.Count -gt 0) {
            $fList = Join-SpanishList ($activeFailCenters | ForEach-Object { $_.Centro })
            if ($curFailStd -eq 0 -and $curFailMort -gt 0) {
                $followItems.Add("coordinar ventana de buceo para reposición de cámaras de mortalidad en $fList")
            } else {
                $followItems.Add("gestionar reposición de cámaras sin visual en $fList")
            }
        }
        if ($sensorPendingCenters.Count -gt 0) {
            $followItems.Add("actualizar sensores en dashboard de $(Join-SpanishList $sensorPendingCenters.ToArray())")
        }
        if ($sensorAlertCenters.Count -gt 0) {
            $followItems.Add("revisar alerta de sensores en $(Join-SpanishList $sensorAlertCenters.ToArray())")
        }
        if ($zeroBackupCenters.Count -gt 0) {
            if ($zeroBackupCenters.Count -le 4) {
                $followItems.Add("revisar cobertura de repuestos en los centros sin cámaras de respaldo ($(Join-SpanishList $zeroBackupCenters.ToArray()))")
            } else {
                $followItems.Add("revisar cobertura de repuestos en los $($zeroBackupCenters.Count) centros sin cámaras de respaldo")
            }
        }
        if ($harvestCenters.Count -gt 0 -and $curCentrosCount -le 4) {
            $followItems.Add("coordinar el cierre de cosecha de $(Join-SpanishList ($harvestCenters | ForEach-Object { $_.Centro }))")
        }
        $p2FollowBody = if ($followItems.Count -gt 0) {
            $joined = Join-SpanishList $followItems.ToArray()
            $joined.Substring(0, 1).ToUpperInvariant() + $joined.Substring(1) + "."
        } else {
            "Mantener monitoreo rutinario y verificación semanal de equipos de respaldo."
        }

        # 4. Página 3 — Callout de lectura histórica y continuidad operacional
        $p3CalloutTitle = "Lectura del desempeño histórico"
        $p3Parts = New-Object System.Collections.Generic.List[string]
        if ($curYearData.sinVisMort -gt 0 -and $curYearData.sinVisStd -eq 0) {
            # Caso como Mowi: 100% estándar operativo en todo el año, solo mortalidad
            $p3CalloutTitle = "100% de disponibilidad en cámaras estándar"
            $streakNote = if ($streakCount -ge 2) { ", sin nuevos registros desde el $(Format-DateDayMonth $streakStart) ($streakCount reportes consecutivos)" } else { "" }
            $p3Parts.Add("En $currentYear el monitoreo estándar registra 0 incidencias en $($curYearData.obs.ToString('N0', $clCulture)) observaciones (100,00% operativo). El 100% de las $($curYearData.sinVis) pérdidas del año corresponde a cámaras de mortalidad en $($topCenterCurYear.centro)$streakNote.")
            if ($priorYears.Count -eq 1 -and $yearMap[$priorYears[0]].FirstMonth -ge 9) {
                $p3Parts.Add("La serie de $($priorYears[0]) corresponde a período parcial.")
            }
        } elseif ($curYearData.sinVisMort -gt 0 -and $curYearData.sinVis -gt 0) {
            # Caso como Cermaq: separar monitoreo estándar vs cámaras de mortalidad/cono
            $p3CalloutTitle = "Desempeño por tipo de cámara en $currentYear"
            $stdFuncStr = ("{0:N2}%" -f $curYearData.funcRateStd).Replace('.', ',')
            $priorFull = @($annualRows | Where-Object { -not $_.isCurrent -and -not $_.isPartial } | Sort-Object year -Descending)
            $stdTrendText = ""
            if ($priorFull.Count -gt 0) {
                $allBetterOrEq = $true
                foreach ($pf in $priorFull) {
                    if ($curYearData.failRateStd -gt $pf.failRateStd) { $allBetterOrEq = $false; break }
                }
                if ($allBetterOrEq) {
                    $priorRefs = ($priorFull | ForEach-Object { "$($_.year) ($(('{0:N2}%' -f $_.funcRateStd).Replace('.', ',')))" }) -join " y "
                    $stdTrendText = ", mejorando frente a $priorRefs"
                }
            }
            $p3Parts.Add("En $currentYear el monitoreo estándar alcanzó $stdFuncStr de disponibilidad ($($curYearData.sinVisStd) incidencias en $($curYearData.obs.ToString('N0', $clCulture)) observaciones)$stdTrendText.")
            $p3Parts.Add("El $($curYearData.mortSharePct)% de las pérdidas anuales ($($curYearData.sinVisMort) de $($curYearData.sinVis)) corresponde a cámaras de mortalidad/cono, cuyo recambio depende de ventanas de buceo.")
            if ($null -ne $peakMonth) {
                $mNameCap = $monthFull[$peakMonth.Month].Substring(0,1).ToUpperInvariant() + $monthFull[$peakMonth.Month].Substring(1)
                $rateStr = ("{0:N2}%" -f $peakMonth.Rate).Replace('.', ',')
                $p3Parts.Add("$mNameCap $($peakMonth.Year) concentró el mayor pico mensual ($rateStr).")
            }
        } else {
            # Caso sin mortalidad (Camanchaca): destacar tendencia de mejora y referencia histórica
            $p3CalloutTitle = if ($hasReductionVsPrev) { "Mejora sostenida y control operacional" } else { "Mayor concentración histórica" }
            if ($hasReductionVsPrev) {
                $curFuncStr = ("{0:N2}%" -f $curYearData.funcRate).Replace('.', ',')
                $redStr = ("{0:N1}%" -f $reductionPct).Replace('.', ',')
                $p3Parts.Add("En $currentYear la disponibilidad acumulada subió a $curFuncStr (reducción relativa de $redStr en la tasa de falla frente a $($currentYear - 1)).")
            }
            if ($null -ne $peakMonth) {
                $mNameLower = $monthFull[$peakMonth.Month]
                $rateStr = ("{0:N2}%" -f $peakMonth.Rate).Replace('.', ',')
                if ($null -ne $peakEvent -and $peakEvent.Year -eq $peakMonth.Year -and $peakEvent.Month -eq $peakMonth.Month) {
                    $evObs = Clean-Observation $peakEvent.Obs
                    if ($evObs -eq "Sin novedad.") {
                        $p3Parts.Add("Como referencia histórica, el pico máximo ocurrió en $mNameLower $($peakMonth.Year) ($rateStr; $($peakEvent.SinVis) cámaras en $($peakEvent.Centro)).")
                    } else {
                        $shortEv = $evObs.TrimEnd('.')
                        if ($shortEv.Length -gt 75) { $shortEv = $shortEv.Substring(0, 72).TrimEnd() + "..." }
                        $p3Parts.Add("Como referencia histórica, el pico máximo ocurrió en $mNameLower $($peakMonth.Year) ($rateStr en $($peakEvent.Centro): $shortEv).")
                    }
                } else {
                    $p3Parts.Add("Como referencia histórica, $mNameLower $($peakMonth.Year) registró el mayor pico mensual con $rateStr ($($peakMonth.Fail) cámaras sin visual).")
                }
            }
        }
        $p3CalloutBody = $p3Parts -join " "

        # 5. Página 3 — Nota al pie
        $failColNote = if ($histFailMort -eq 0) {
            "Todas las incidencias registradas corresponden a cámaras estándar (mortalidad sin visual: 0)."
        } elseif ($histFailStd -eq 0) {
            "El 100% de las incidencias registradas corresponde a cámaras de mortalidad sin visual (estándar sin visual: 0)."
        } else {
            "En la serie histórica ($histReports reportes) se contabilizan $histFailStd pérdidas estándar y $histFailMort de mortalidad sin visual."
        }
        $p3Footnote = "* Año $currentYear en curso. Los años se comparan según los reportes semanales disponibles. $failColNote"

        # 6. Nota metodológica compacta para pie de Página 4 (reemplaza la antigua Página 5)
        $yearBreakdownStr = ($annualRows | ForEach-Object { "$($_.reports) en $($_.year)" }) -join ", "
        $mortBaseNote = if ($latestSheet.HasMortInv) {
            " El inventario separado de cámaras de mortalidad no se suma a la base operativa."
        } else { "" }

        $methodSummary = "Serie consolidada de $histReports reportes semanales ($yearBreakdownStr; $($allValidRows.ToString('N0', $clCulture)) evaluaciones centro-semana del $(Format-DateDmy $firstSheet.Date) al $(Format-DateDmy $latestSheet.Date)). Base: jaulas × cámaras por jaula.$mortBaseNote"

        $methodBullets = New-Object System.Collections.Generic.List[hashtable]
        $methodBullets.Add([ordered]@{
            lead = "Cobertura de la serie."
            text = "Se consolidaron $histReports reportes semanales ($yearBreakdownStr), equivalentes a $($allValidRows.ToString('N0', $clCulture)) evaluaciones centro-semana con base operativa activa en el período $(Format-DateDmy $firstSheet.Date) al $(Format-DateDmy $latestSheet.Date)."
        })
        $methodBullets.Add([ordered]@{
            lead = "Base del indicador."
            text = "El denominador corresponde al total de cámaras operativas configuradas (jaulas × cámaras por jaula) y el numerador agrupa los registros sin visual informados en cada corte semanal.$mortBaseNote"
        })
        $methodBullets.Add([ordered]@{
            lead = "Interpretación."
            text = "Cada cámara en cada reporte semanal cuenta como una observación al corte, permitiendo seguir la evolución mensual y comparar el desempeño acumulado entre temporadas."
        })

        # ====================================================================
        # Construir objeto final de empresa
        # ====================================================================
        $layoutMode = if ($curCentrosCount -le 4) { "compact" } else { "fleet" }
        $priorMode  = if ($priorYears.Count -ge 2) { "two_years" } elseif ($priorYears.Count -eq 1) { "one_year" } else { "none" }

        return [ordered]@{
            key              = $meta.Key
            name             = $meta.Name
            displayName      = $meta.DisplayName
            footerName       = $meta.FooterName
            logoFile         = $meta.LogoFile
            logoDataUri      = Get-LogoDataUri (Join-Path $logosDir $meta.LogoFile)
            logoDarkBg       = $meta.LogoDarkBg
            accent           = $meta.Accent
            fileName         = $fileName
            weekNum          = $weekNum
            year             = $currentYear
            cutDateLong      = Format-DateLong $latestSheet.Date
            cutDateShort     = Format-DateShortUpper $latestSheet.Date
            firstDateDmy     = Format-DateDmy $firstSheet.Date
            lastDateDmy      = Format-DateDmy $latestSheet.Date
            firstCurYearLong = Format-DateDayMonth ($sortedSheets | Where-Object { $_.Year -eq $currentYear } | Select-Object -First 1).Date
            layoutMode       = $layoutMode
            priorMode        = $priorMode
            hasSensores      = $latestSheet.HasSensores
            hasDomos         = $latestSheet.HasDomos
            hasMortInv       = $latestSheet.HasMortInv
            hasMortFails     = ($curFailMort -gt 0 -or $histFailMort -gt 0)
            weekly = [ordered]@{
                funcPct         = $curFuncPct
                funcPctStd      = $curFuncPctStd
                centrosCount    = $curCentrosCount
                centrosSub      = $centrosSub
                jaulas          = $curJaulas
                camBase         = $curCamBase
                mortInv         = $curMortInv
                sinVisStd       = $curFailStd
                sinVisMort      = $curFailMort
                sinVisTotal     = $curFailTotal
                respTotal       = $curRespTotal
                respSub         = $respSub
                txTotal         = $curTxTotal
                txSub           = $txSub
                thirdService    = $thirdServiceCard
                regions         = $regionsOut
                centers         = $latestCentersOut
                p1BlueTitle     = $p1BlueTitle
                p1BlueBody      = $p1BlueBody
                p1AmberBody     = $p1AmberBody
                p2FollowBody    = $p2FollowBody
            }
            history = [ordered]@{
                minYear             = $yearsSorted[0]
                maxYear             = $currentYear
                priorYears          = $priorYears
                curYearFailRate     = $curYearData.failRate
                curYearFailRateStd  = $curYearData.failRateStd
                curYearFuncRate     = $curYearData.funcRate
                curYearFuncRateStd  = $curYearData.funcRateStd
                curYearMortSharePct = $curYearData.mortSharePct
                curYearObs          = $curYearData.obs
                curYearSinVis       = $curYearData.sinVis
                curYearSinVisStd    = $curYearData.sinVisStd
                curYearSinVisMort   = $curYearData.sinVisMort
                curYearReports      = $curYearReportsCount
                curYearZeroReports  = $curYearZeroFailReports
                hasReductionVsPrev     = $hasReductionVsPrev
                reductionPct           = $reductionPct
                reductionIsImprovement = $reductionIsImprovement
                reductionLabel         = $reductionLabel
                reductionSub           = $reductionSub
                histReports         = $histReports
                histObs             = $histObs
                histSinVis          = $histFailTotal
                histSinVisStd       = $histFailStd
                histSinVisMort      = $histFailMort
                histFailRate        = $histFailRate
                histFailRateStd     = $histFailRateStd
                histFuncRate        = $histFuncRate
                histFuncRateStd     = $histFuncRateStd
                annual              = $annualRows
                curYearByRegion     = $curYearByReg
                curYearByCenter     = $curYearByCenter
                monthlyCurrent      = $monthlyCurrent
                lastMonthDaysText   = $lastMonthDaysText
                lastMonthNameCap    = ($monthFull[$latestMonth].Substring(0,1).ToUpperInvariant() + $monthFull[$latestMonth].Substring(1))
                priorMonthly        = $priorMonthlyMatrix
                topCenterName       = if ($null -ne $topCenterCurYear) { $topCenterCurYear.centro } else { "" }
                topCenterFailLog    = $topCenterFailLog
                p3CalloutTitle      = $p3CalloutTitle
                p3CalloutBody       = $p3CalloutBody
                p3Footnote          = $p3Footnote
                methodSummary       = $methodSummary
                methodBullets       = $methodBullets
            }
        }
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
        if ($null -ne $fileStream) { $fileStream.Dispose() }
    }
}

# ============================================================================
# Flujo principal
# ============================================================================
$empresasToProcess = if ($Empresa -eq "Todas") { @("Camanchaca", "Mowi", "Cermaq") } else { @($Empresa) }
$payloadCompanies = [ordered]@{}
$omniLogoUri = Get-LogoDataUri (Join-Path $logosDir "Omnifish logo.png")

foreach ($emp in $empresasToProcess) {
    Write-Host "=================================================="
    Write-Host "PROCESANDO EMPRESA: $emp"
    Write-Host "=================================================="

    $files = Get-ChildItem -Path $excelDir -Filter "*$emp*.xlsx" -File -ErrorAction SilentlyContinue |
        Where-Object { -not $_.Name.StartsWith('~$') } |
        Sort-Object LastWriteTime -Descending

    if (-not $files -or $files.Count -eq 0) {
        Write-Warning "No se encontró archivo Excel para $emp en $excelDir"
        continue
    }

    $selectedFile = $files[0]
    Write-Host "Archivo detectado: $($selectedFile.Name)"
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $compData = Read-CompanyWorkbook -empresaName $emp -excelPath $selectedFile.FullName -meta $companyMeta[$emp]
    $sw.Stop()

    Write-Host ("  -> Semana {0} ({1}) | {2} pestañas históricas | Falla {3}: {4:N2}% | Tiempo: {5:N2}s" -f `
        $compData.weekNum, $compData.cutDateShort, $compData.history.histReports, $compData.year, $compData.history.curYearFailRate, $sw.Elapsed.TotalSeconds)

    $payloadCompanies[$compData.key] = $compData
}

if ($payloadCompanies.Count -eq 0) {
    throw "No se procesó ninguna empresa. Verifica los archivos en $excelDir"
}

# Construir payload completo y escribir reporte_ejecutivo.html desde plantilla limpia
$fullPayload = [ordered]@{
    generatedAt  = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    omnifishLogo = $omniLogoUri
    defaultKey   = @($payloadCompanies.Keys)[0]
    companies    = $payloadCompanies
}

$jsonPayload = $fullPayload | ConvertTo-Json -Depth 12 -Compress
$jsonPayload = $jsonPayload.Replace('</script>', '<\/script>')

$templateContent = [System.IO.File]::ReadAllText($templateHtmlPath, [System.Text.Encoding]::UTF8)
$placeholder = "/*__REPORT_DATA_JSON__*/"
if ($templateContent.IndexOf($placeholder) -lt 0) {
    throw "La plantilla no contiene el marcador $placeholder"
}

$finalHtml = $templateContent.Replace($placeholder, "window.REPORT_DATA = $jsonPayload;")
[System.IO.File]::WriteAllText($outputHtmlPath, $finalHtml, [System.Text.UTF8Encoding]::new($false))

Write-Host ""
Write-Host "Vista previa interactiva actualizada: $outputHtmlPath"

# ============================================================================
# Exportación directa a PDF vía Microsoft Edge (si se pasa -GenerarPDF)
# ============================================================================
if ($GenerarPDF) {
    $edgeCandidates = @(
        (Join-Path ${env:ProgramFiles(x86)} "Microsoft\Edge\Application\msedge.exe"),
        (Join-Path $env:ProgramFiles "Microsoft\Edge\Application\msedge.exe")
    )
    $edgeFromPath = Get-Command msedge.exe -ErrorAction SilentlyContinue
    if ($edgeFromPath) { $edgeCandidates += $edgeFromPath.Source }
    $edgePath = $edgeCandidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1

    if (-not $edgePath) {
        throw "No se encontró Microsoft Edge para exportar PDFs."
    }

    foreach ($cKey in $payloadCompanies.Keys) {
        $cObj = $payloadCompanies[$cKey]
        $outDir = Join-Path $workingDir ("Reportes_PDF\Semana_{0}" -f $cObj.weekNum)
        if (-not (Test-Path -LiteralPath $outDir)) {
            New-Item -ItemType Directory -Force -Path $outDir | Out-Null
        }

        $outPdf = Join-Path $outDir ("Reporte Ejecutivo {0} {1} Semana {2}.pdf" -f $cObj.name, $cObj.year, $cObj.weekNum)
        $singlePayload = [ordered]@{
            generatedAt  = $fullPayload.generatedAt
            omnifishLogo = $omniLogoUri
            defaultKey   = $cKey
            pdfMode      = $true
            companies    = [ordered]@{ $cKey = $cObj }
        }
        $singleJson = ($singlePayload | ConvertTo-Json -Depth 12 -Compress).Replace('</script>', '<\/script>')
        $singleHtml = $templateContent.Replace($placeholder, "window.REPORT_DATA = $singleJson;")

        $tmpHtml = Join-Path $workingDir ("tmp_pdf_{0}.html" -f $cKey)
        try {
            [System.IO.File]::WriteAllText($tmpHtml, $singleHtml, [System.Text.UTF8Encoding]::new($false))
            $tmpUri = ([System.Uri]$tmpHtml).AbsoluteUri
            $edgeArgs = @(
                "--headless=new",
                "--disable-gpu",
                "--no-pdf-header-footer",
                "`"--print-to-pdf=$outPdf`"",
                "`"$tmpUri`""
            )
            $proc = Start-Process -FilePath $edgePath -ArgumentList $edgeArgs -Wait -PassThru -NoNewWindow
            if ($proc.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $outPdf)) {
                throw "Edge falló al generar PDF para $($cObj.name) (código: $($proc.ExitCode))"
            }
            Write-Host "PDF generado: $outPdf"
        } finally {
            if (Test-Path -LiteralPath $tmpHtml) { Remove-Item -LiteralPath $tmpHtml -Force }
        }
    }
}

Write-Host ""
Write-Host "=================================================="
Write-Host "PROCESO COMPLETADO CON ÉXITO"
Write-Host "=================================================="
