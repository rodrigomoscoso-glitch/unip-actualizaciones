# UNIP – Estructuras · Conector ETABS (API oficial ETABSv1)
# Acciones: probar | leer | generar | crear | resultados
param([string]$Accion = 'probar', [string]$Entrada = '', [string]$Salida = '', [string]$Dll = '')
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$avisos = New-Object System.Collections.ArrayList
function Log([string]$m) { Write-Output ("· " + $m) }
function Aviso([string]$m) { [void]$avisos.Add($m); Write-Output ("AVISO: " + $m) }
function Fin($obj) { if ($Salida) { $dS = Split-Path $Salida; if ($dS -and -not (Test-Path -LiteralPath $dS)) { New-Item -ItemType Directory -Path $dS -Force | Out-Null }; $obj | ConvertTo-Json -Depth 8 -Compress | Set-Content -LiteralPath $Salida -Encoding UTF8 } }
function Chk($ret, [string]$que) { if ($ret -ne 0) { Aviso ("ETABS devolvió error en: " + $que) } }

try {
  if (-not $Dll -or -not (Test-Path $Dll)) {
    $Dll = Get-ChildItem 'C:\Program Files\Computers and Structures' -Directory -Filter 'ETABS *' -ErrorAction SilentlyContinue |
      Sort-Object Name -Descending | ForEach-Object { Join-Path $_.FullName 'ETABSv1.dll' } | Where-Object { Test-Path $_ } | Select-Object -First 1
  }
  if (-not $Dll) { throw 'No se encontró ETABSv1.dll (¿ETABS instalado?).' }
  Add-Type -Path $Dll
  $helper = New-Object ETABSv1.Helper
  $etabsExe = Join-Path (Split-Path $Dll) 'ETABS.exe'

  if ($Accion -eq 'probar') {
    Log ('API cargada: ' + $Dll)
    $abierto = $null
    try { $abierto = $helper.GetObject('CSI.ETABS.API.ETABSObject') } catch {}
    $info = @{ ok = $true; dll = $Dll; etabsAbierto = [bool]$abierto }
    if ($abierto) { $info.modelo = $abierto.SapModel.GetModelFilename($true) }
    Fin $info; Log 'Conexión correcta.'; exit 0
  }

  if ($Accion -eq 'leer') {
    if (-not (Test-Path $Entrada)) { throw ('No existe el modelo: ' + $Entrada) }
    $orig = (Resolve-Path $Entrada).Path
    $m = $null; $obj = $null; $propio = $false; $tmpd = $null
    $tmpd = Join-Path $env:TEMP ('UNIP_leer_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
    New-Item -ItemType Directory -Path $tmpd | Out-Null
    $copia = Join-Path $tmpd (Split-Path $orig -Leaf)
    $copiado = $false
    try { Copy-Item $orig $copia -Force; $copiado = $true } catch { Log ('No se pudo copiar el archivo (¿está abierto en ETABS?): ' + $_.Exception.Message) }
    if ($copiado) {
      Log ('Copia de trabajo: ' + $copia + ' (el archivo original no se modifica)')
      Log 'Abriendo ETABS en segundo plano…'
      $obj = $helper.CreateObject($etabsExe); [void]$obj.ApplicationStart(); $propio = $true
      try { [void]$obj.Hide() } catch {}
      $m = $obj.SapModel
      $r = $m.File.OpenFile($copia); if ($r -ne 0) { throw 'ETABS no pudo abrir la copia del modelo.' }
    } else {
      $abierto = $null; try { $abierto = $helper.GetObject('CSI.ETABS.API.ETABSObject') } catch {}
      if (-not $abierto) { throw 'El archivo está bloqueado y no hay un ETABS abierto con ese modelo. Cierre el modelo en ETABS e intente de nuevo.' }
      $fn = $abierto.SapModel.GetModelFilename($true)
      if ($fn -ne $orig) { throw ('El archivo está bloqueado. En el ETABS abierto está ' + $fn + '. Cierre el modelo o guárdelo y vuelva a intentar.') }
      Log 'El modelo está abierto en ETABS: se lee de esa ventana sin modificarlo.'
      $obj = $abierto; $m = $obj.SapModel
    }
    [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C)
    $out = [ordered]@{ ok = $true; archivo = $orig; unidades = 'kN · m'; pisos = @(); grids = @(); materiales = @(); secFrame = @(); secArea = @(); frames = @(); areas = @(); apoyos = @(); avisos = @() }

    # pisos
    $be = 0.0; $ns = 0; [string[]]$snm = @(); [double[]]$sel = @(); [double[]]$sht = @(); [bool[]]$ism = @(); [string[]]$sim = @(); [bool[]]$spl = @(); [double[]]$sph = @(); [int[]]$scl = @()
    Chk ($m.Story.GetStories_2([ref]$be, [ref]$ns, [ref]$snm, [ref]$sel, [ref]$sht, [ref]$ism, [ref]$sim, [ref]$spl, [ref]$sph, [ref]$scl)) 'pisos'
    $pis = New-Object System.Collections.ArrayList
    $hayBase = $false; for ($i = 0; $i -lt $snm.Count; $i++) { if ([math]::Abs($sel[$i] - $be) -lt 0.001) { $hayBase = $true } }
    if (-not $hayBase) { [void]$pis.Add([ordered]@{ n = 'Base'; elev = [math]::Round($be, 4) }) }
    for ($i = 0; $i -lt $snm.Count; $i++) { [void]$pis.Add([ordered]@{ n = $snm[$i]; elev = [math]::Round($sel[$i], 4) }) }
    $out.pisos = @($pis); Log ('Pisos: ' + $snm.Count + ' sobre la base (' + $be + ' m)')

    # ejes: sistemas de grilla (API) y, si no, la tabla de la base de datos
    $gl = New-Object System.Collections.ArrayList
    try {
      $ngs = 0; [string[]]$gsn = @()
      if ($m.GridSys.GetNameList([ref]$ngs, [ref]$gsn) -eq 0) {
        foreach ($gn in $gsn) {
          $xo = 0.0; $yo = 0.0; $rz = 0.0; $gt = ''; $nx = 0; $ny = 0; [string[]]$idx = @(); [string[]]$idy = @(); [double[]]$ox = @(); [double[]]$oy = @(); [bool[]]$vx = @(); [bool[]]$vy = @(); [string[]]$bx = @(); [string[]]$by = @()
          if ($m.GridSys.GetGridSys_2($gn, [ref]$xo, [ref]$yo, [ref]$rz, [ref]$gt, [ref]$nx, [ref]$ny, [ref]$idx, [ref]$idy, [ref]$ox, [ref]$oy, [ref]$vx, [ref]$vy, [ref]$bx, [ref]$by) -eq 0 -and [math]::Abs($rz) -lt 0.01) {
            for ($i = 0; $i -lt $nx; $i++) { [void]$gl.Add([ordered]@{ id = $idx[$i]; dir = 'X'; coord = [math]::Round($xo + $ox[$i], 4) }) }
            for ($i = 0; $i -lt $ny; $i++) { [void]$gl.Add([ordered]@{ id = $idy[$i]; dir = 'Y'; coord = [math]::Round($yo + $oy[$i], 4) }) }
          }
        }
      }
    } catch { Log ('Ejes por API no disponibles: ' + $_.Exception.Message) }
    if ($gl.Count -gt 0) { $out.grids = @($gl); Log ('Ejes: ' + $gl.Count) } else {
    try {
      [string[]]$fk = @(); $ver = 0; [string[]]$flds = @(); $nrec = 0; [string[]]$dat = @()
      $r = $m.DatabaseTables.GetTableForDisplayArray('Grid Definitions - Grid Lines', [ref]$fk, '', [ref]$ver, [ref]$flds, [ref]$nrec, [ref]$dat)
      if ($r -eq 0 -and $nrec -gt 0) {
        $nf = $flds.Count; $iT = -1; $iI = -1; $iO = -1
        for ($j = 0; $j -lt $nf; $j++) { $k = $flds[$j]; if ($k -match 'Type' -and $iT -lt 0) { $iT = $j }; if ($k -match '^(ID|GridID|Label)$') { $iI = $j }; if ($k -match 'Ordinate|Coord') { if ($iO -lt 0) { $iO = $j } } }
        for ($q = 0; $q -lt $nrec; $q++) {
          $t = [string]$dat[$q * $nf + $iT]; $d = if ($t -match '^X') { 'X' } elseif ($t -match '^Y') { 'Y' } else { '' }
          if ($d -and $iO -ge 0) { $v = 0.0; if ([double]::TryParse([string]$dat[$q * $nf + $iO], [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { [void]$gl.Add([ordered]@{ id = [string]$dat[$q * $nf + $iI]; dir = $d; coord = $v }) } }
        }
        $out.grids = @($gl); Log ('Ejes (tabla): ' + $gl.Count + ' · campos: ' + ($flds -join ', '))
      }
    } catch { Aviso ('No se pudieron leer los ejes: ' + $_.Exception.Message) }
    }

    # barras
    $nfr = 0; [string[]]$fn = @(); [string[]]$fp = @(); [string[]]$fs = @(); [string[]]$p1 = @(); [string[]]$p2 = @()
    [double[]]$x1 = @(); [double[]]$y1 = @(); [double[]]$z1 = @(); [double[]]$x2 = @(); [double[]]$y2 = @(); [double[]]$z2 = @(); [double[]]$ang = @()
    [double[]]$o1 = @(); [double[]]$o2 = @(); [double[]]$o3 = @(); [double[]]$o4 = @(); [double[]]$o5 = @(); [double[]]$o6 = @(); [int[]]$cpt = @()
    Chk ($m.FrameObj.GetAllFrames([ref]$nfr, [ref]$fn, [ref]$fp, [ref]$fs, [ref]$p1, [ref]$p2, [ref]$x1, [ref]$y1, [ref]$z1, [ref]$x2, [ref]$y2, [ref]$z2, [ref]$ang, [ref]$o1, [ref]$o2, [ref]$o3, [ref]$o4, [ref]$o5, [ref]$o6, [ref]$cpt, 'Global')) 'barras'
    $fr = New-Object System.Collections.ArrayList; $props = @{}; $basePts = @{}
    for ($i = 0; $i -lt $nfr; $i++) {
      [void]$fr.Add([ordered]@{ n = $fn[$i]; sec = $fp[$i]; story = $fs[$i]; ang = [math]::Round($ang[$i], 2); x1 = [math]::Round($x1[$i], 4); y1 = [math]::Round($y1[$i], 4); z1 = [math]::Round($z1[$i], 4); x2 = [math]::Round($x2[$i], 4); y2 = [math]::Round($y2[$i], 4); z2 = [math]::Round($z2[$i], 4) })
      $props[$fp[$i]] = 1
      if ([math]::Abs($x1[$i] - $x2[$i]) -lt 0.01 -and [math]::Abs($y1[$i] - $y2[$i]) -lt 0.01) { if ($z1[$i] -le $z2[$i]) { $basePts[$p1[$i]] = @($x1[$i], $y1[$i], $z1[$i]) } else { $basePts[$p2[$i]] = @($x2[$i], $y2[$i], $z2[$i]) } }
    }
    $out.frames = @($fr); Log ('Barras: ' + $nfr)

    try {
    # secciones de barras
    $mats = @{}; $sf = New-Object System.Collections.ArrayList
    foreach ($pn in $props.Keys) {
      $s = [ordered]@{ n = $pn }
      $fnm = ''; $mat = ''; $t3 = 0.0; $t2 = 0.0; $col = 0; $nt = ''; $gd = ''
      if ($m.PropFrame.GetRectangle($pn, [ref]$fnm, [ref]$mat, [ref]$t3, [ref]$t2, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $s.shape = 'Rectangular'; $s.d = $t3; $s.b = $t2; $s.mat = $mat; $s.color = $col }
      elseif ($m.PropFrame.GetCircle($pn, [ref]$fnm, [ref]$mat, [ref]$t3, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $s.shape = 'Circle'; $s.d = $t3; $s.mat = $mat; $s.color = $col }
      else {
        $ar = 0.0; $a2 = 0.0; $a3 = 0.0; $tj = 0.0; $i22 = 0.0; $i33 = 0.0; $s22 = 0.0; $s33 = 0.0; $zz2 = 0.0; $zz3 = 0.0; $r22 = 0.0; $r33 = 0.0
        if ($m.PropFrame.GetSectProps($pn, [ref]$ar, [ref]$a2, [ref]$a3, [ref]$tj, [ref]$i22, [ref]$i33, [ref]$s22, [ref]$s33, [ref]$zz2, [ref]$zz3, [ref]$r22, [ref]$r33) -eq 0 -and $ar -gt 0) {
          $d = [math]::Sqrt(12 * $i33 / $ar); if ($d -gt 0) { $s.shape = 'Equivalente'; $s.d = [math]::Round($d, 4); $s.b = [math]::Round($ar / $d, 4) }
        }
        try { $pm = ''; if ($m.PropFrame.GetMaterial($pn, [ref]$pm) -eq 0) { $s.mat = $pm } } catch {}
      }
      if ($s.mat) { $mats[$s.mat] = 1 }
      [void]$sf.Add($s)
    }
    $out.secFrame = @($sf)

    } catch { Aviso ('Secciones de barras incompletas: ' + $_.Exception.Message) }
    # áreas (losas y muros)
    $na = 0; [string[]]$an = @()
    Chk ($m.AreaObj.GetNameList([ref]$na, [ref]$an)) 'áreas'
    $ptc = @{}; $aprops = @{}; $ars = New-Object System.Collections.ArrayList
    foreach ($a in $an) {
      $isop = $false; try { [void]$m.AreaObj.GetOpening($a, [ref]$isop) } catch {}
      if ($isop) { continue }
      $prop = ''; [void]$m.AreaObj.GetProperty($a, [ref]$prop)
      if (-not $prop -or $prop -eq 'None') { continue }
      $np = 0; [string[]]$pts = @(); [void]$m.AreaObj.GetPoints($a, [ref]$np, [ref]$pts)
      $c = New-Object System.Collections.ArrayList
      foreach ($p in $pts) {
        if (-not $ptc.ContainsKey($p)) { $x = 0.0; $y = 0.0; $z = 0.0; [void]$m.PointObj.GetCoordCartesian($p, [ref]$x, [ref]$y, [ref]$z, 'Global'); $ptc[$p] = @([math]::Round($x, 4), [math]::Round($y, 4), [math]::Round($z, 4)) }
        foreach ($v in $ptc[$p]) { [void]$c.Add($v) }
      }
      $st = ''; try { $lab = ''; [void]$m.AreaObj.GetLabelFromName($a, [ref]$lab, [ref]$st) } catch {}
      [void]$ars.Add([ordered]@{ n = $a; sec = $prop; story = $st; c = @($c) }); $aprops[$prop] = 1
    }
    $out.areas = @($ars); Log ('Áreas: ' + $ars.Count)
    try {
    $sa = New-Object System.Collections.ArrayList
    foreach ($pn in $aprops.Keys) {
      $s = [ordered]@{ n = $pn }
      [ETABSv1.eSlabType]$sty = [ETABSv1.eSlabType]::Slab; [ETABSv1.eShellType]$shy = [ETABSv1.eShellType]::ShellThin; $mat = ''; $th = 0.0; $col = 0; $nt = ''; $gd = ''
      if ($m.PropArea.GetSlab($pn, [ref]$sty, [ref]$shy, [ref]$mat, [ref]$th, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $s.tipo = 'slab'; $s.st = [string]$sty; $s.e = $th; $s.mat = $mat; $s.color = $col 
        $od = 0.0; $tt = 0.0; $wt = 0.0; $wb = 0.0; $r1 = 0.0; $r2 = 0.0; $rpi = 0
        try { if ([string]$sty -eq 'Waffle') { if ($m.PropArea.GetSlabWaffle($pn, [ref]$od, [ref]$tt, [ref]$wt, [ref]$wb, [ref]$r1, [ref]$r2) -eq 0) { $s.h = $od; $s.bw = $wt; $s.bwb = $wb; $s.s1 = $r1; $s.s2 = $r2 } }
              elseif ([string]$sty -eq 'Ribbed') { if ($m.PropArea.GetSlabRibbed($pn, [ref]$od, [ref]$tt, [ref]$wt, [ref]$wb, [ref]$r1, [ref]$rpi) -eq 0) { $s.h = $od; $s.bw = $wt; $s.bwb = $wb; $s.s1 = $r1 } } } catch {} }
      else {
        [ETABSv1.eWallPropType]$wty = [ETABSv1.eWallPropType]::Specified
        if ($m.PropArea.GetWall($pn, [ref]$wty, [ref]$shy, [ref]$mat, [ref]$th, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $s.tipo = 'wall'; $s.e = $th; $s.mat = $mat; $s.color = $col }
        else { $s.tipo = 'otro' }
      }
      if ($s.mat) { $mats[$s.mat] = 1 }
      [void]$sa.Add($s)
    }
    $out.secArea = @($sa)

    } catch { Aviso ('Secciones de áreas incompletas: ' + $_.Exception.Message) }
    try {
    # materiales
    $ml = New-Object System.Collections.ArrayList
    foreach ($mn in $mats.Keys) {
      $o = [ordered]@{ n = $mn }
      [ETABSv1.eMatType]$mt = [ETABSv1.eMatType]::Concrete; $col = 0; $nt = ''; $gd = ''
      try { if ($m.PropMaterial.GetMaterial($mn, [ref]$mt, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $o.tipo = [string]$mt } } catch {}
      $e = 0.0; $u = 0.0; $al = 0.0; $g = 0.0
      try { if ($m.PropMaterial.GetMPIsotropic($mn, [ref]$e, [ref]$u, [ref]$al, [ref]$g, 0) -eq 0) { $o.E = [math]::Round($e / 1000, 1) } } catch {}
      $w = 0.0; $ms = 0.0
      try { if ($m.PropMaterial.GetWeightAndMass($mn, [ref]$w, [ref]$ms, 0) -eq 0) { $o.w = [math]::Round($w, 3) } } catch {}
      if ($o.tipo -eq 'Concrete') {
        $fc = 0.0; $lw = $false; $fcs = 0.0; $sst = 0; $ssh = 0; $sfc = 0.0; $su = 0.0; $fsl = 0.0; $fa = 0.0; $da = 0.0
        try { if ($m.PropMaterial.GetOConcrete_1($mn, [ref]$fc, [ref]$lw, [ref]$fcs, [ref]$sst, [ref]$ssh, [ref]$sfc, [ref]$su, [ref]$fsl, [ref]$fa, [ref]$da, 0) -eq 0) { $o.fc = [math]::Round($fc / 1000, 2) } } catch {}
      }
      if ($o.tipo -eq 'Rebar') {
        $fy = 0.0; $fu = 0.0; $efy = 0.0; $efu = 0.0; $sst = 0; $ssh = 0; $sh = 0.0; $su = 0.0; $fsl = 0.0; $cal = $false
        try { if ($m.PropMaterial.GetORebar_1($mn, [ref]$fy, [ref]$fu, [ref]$efy, [ref]$efu, [ref]$sst, [ref]$ssh, [ref]$sh, [ref]$su, [ref]$fsl, [ref]$cal, 0) -eq 0) { $o.fy = [math]::Round($fy / 1000, 1) } } catch {}
      }
      [void]$ml.Add($o)
    }
    $out.materiales = @($ml)

    } catch { Aviso ('Materiales incompletos: ' + $_.Exception.Message) }
    try {
    # apoyos (pie de columnas con restricciones)
    $ap = New-Object System.Collections.ArrayList
    foreach ($p in $basePts.Keys) { [bool[]]$rs = @($false, $false, $false, $false, $false, $false); try { [void]$m.PointObj.GetRestraint($p, [ref]$rs) } catch {}; if ($rs -contains $true) { foreach ($v in $basePts[$p]) { [void]$ap.Add([math]::Round($v, 4)) } } }
    $out.apoyos = @($ap); Log ('Apoyos: ' + ($ap.Count / 3))

    } catch { Aviso ('Apoyos no leídos: ' + $_.Exception.Message) }
    if ($propio) { try { [void]$obj.ApplicationExit($false) } catch {} }
    try { if ($tmpd) { Remove-Item $tmpd -Recurse -Force -ErrorAction SilentlyContinue } } catch {}
    $out.avisos = @($avisos)
    if ($Salida) { $dirS = Split-Path $Salida; if ($dirS -and -not (Test-Path $dirS)) { New-Item -ItemType Directory -Path $dirS | Out-Null } }
    Fin $out; Log 'Lectura terminada.'; exit 0
  }

  if ($Accion -eq 'losas') {
    # esfuerzos de losas (momentos y cortantes por elemento de la malla) de una versión ya analizada
    if (-not (Test-Path -LiteralPath $Entrada)) { throw ('No existe el paquete: ' + $Entrada) }
    $G = Get-Content -LiteralPath $Entrada -Raw -Encoding UTF8 | ConvertFrom-Json
    $arch = [string]$G.archivo
    if (-not (Test-Path -LiteralPath $arch)) { throw ('No existe el modelo: ' + $arch) }
    $out = [ordered]@{ ok = $true; archivo = $arch; pasos = @(); avisos = @(); combos = @(); pisos = @(); props = [ordered]@{} }
    $Paso = { param($t) Log $t; $out.pasos += $t }
    & $Paso ('Abriendo ' + (Split-Path $arch -Leaf) + ' en segundo plano…')
    $obj = $helper.CreateObject($etabsExe); [void]$obj.ApplicationStart(); try { [void]$obj.Hide() } catch {}
    $m = $obj.SapModel
    if ($m.File.OpenFile($arch) -ne 0) { throw 'ETABS no pudo abrir el modelo.' }
    [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C)
    if (-not $m.GetModelIsLocked()) { & $Paso 'El modelo no tiene resultados: se analiza…'; [void]$m.Analyze.SetRunCaseFlag('', $true, $true); [void]$m.Analyze.RunAnalysis(); [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C) }
    # combinaciones de diseño de losas (o todas las últimas)
    $nn = 0; [string[]]$cb = @(); [void]$m.RespCombo.GetNameList([ref]$nn, [ref]$cb)
    $req = @($G.combos | Where-Object { $_ }); $uso = @()
    if ($req.Count) { $uso = @($cb | Where-Object { $req -contains $_ }) }
    if (-not $uso.Count) { $uso = @($cb | Where-Object { $_ -match '(?i)slb|losa' }) }
    if (-not $uso.Count) { $uso = @($cb | Where-Object { $_ -notmatch '(?i)serv|env' }) }
    $out.combos = $uso
    [void]$m.Results.Setup.DeselectAllCasesAndCombosForOutput()
    foreach ($c in $uso) { [void]$m.Results.Setup.SetComboSelectedForOutput($c, $true) }
    try { [void]$m.Results.Setup.SetOptionMultiValuedCombo(1) } catch {}
    & $Paso ('Combinaciones: ' + ($uso -join ', '))
    $want = @($G.pisos | Where-Object { $_ })
    # losas por piso
    $na = 0; [string[]]$an = @(); [void]$m.AreaObj.GetNameList([ref]$na, [ref]$an)
    $byS = [ordered]@{}
    foreach ($a in $an) {
      [ETABSv1.eAreaDesignOrientation]$ori = [ETABSv1.eAreaDesignOrientation]::Floor; [void]$m.AreaObj.GetDesignOrientation($a, [ref]$ori)
      if ($ori -ne [ETABSv1.eAreaDesignOrientation]::Floor) { continue }
      $lb = ''; $sto = ''; [void]$m.AreaObj.GetLabelFromName($a, [ref]$lb, [ref]$sto)
      if ($want.Count -and -not ($want -contains $sto)) { continue }
      if (-not $byS.Contains($sto)) { $byS[$sto] = New-Object System.Collections.ArrayList }
      [void]$byS[$sto].Add(@($a, $lb))
    }
    $hcache = @{}
    $pc = @{}
    function PXY($p) { if (-not $pc.ContainsKey($p)) { $x = 0.0; $y = 0.0; $z = 0.0; [void]$m.PointElm.GetCoordCartesian($p, [ref]$x, [ref]$y, [ref]$z, 'Global'); $pc[$p] = @([math]::Round($x, 3), [math]::Round($y, 3), [math]::Round($z, 3)) }; return $pc[$p] }
    foreach ($sto in $byS.Keys) {
      $L = $byS[$sto]; & $Paso ('Leyendo ' + $sto + ': ' + $L.Count + ' losas…')
      $losas = New-Object System.Collections.ArrayList; $els = New-Object System.Collections.ArrayList; $abs = New-Object System.Collections.ArrayList; $zst = $null
      foreach ($it in $L) {
        $a = $it[0]
        # aberturas (openings): no son losa, se guardan aparte para dibujar el vacío
        $isop = $false; try { [void]$m.AreaObj.GetOpening($a, [ref]$isop) } catch {}
        if ($isop) { $np = 0; [string[]]$pts = @(); [void]$m.AreaObj.GetPoints($a, [ref]$np, [ref]$pts); $poly = @(); foreach ($p in $pts) { $x = 0.0; $y = 0.0; $z = 0.0; [void]$m.PointObj.GetCoordCartesian($p, [ref]$x, [ref]$y, [ref]$z, 'Global'); $poly += , @([math]::Round($x, 3), [math]::Round($y, 3)) }; [void]$abs.Add([ordered]@{ id = $a; p = $poly }); continue }
        $pr = ''; [void]$m.AreaObj.GetProperty($a, [ref]$pr)
        if (-not $pr -or $pr -eq 'None') { continue }
        if (-not $hcache.ContainsKey($pr)) {
          $th = 0.0; $inf = [ordered]@{ tipo = 'Slab' }
          try {
            [ETABSv1.eSlabType]$sty = [ETABSv1.eSlabType]::Slab; [ETABSv1.eShellType]$shy = [ETABSv1.eShellType]::ShellThin; $pm = ''; $col = 0; $nt = ''; $gd = ''
            [void]$m.PropArea.GetSlab($pr, [ref]$sty, [ref]$shy, [ref]$pm, [ref]$th, [ref]$col, [ref]$nt, [ref]$gd); $inf.tipo = [string]$sty; $inf.e = $th
            $od = 0.0; $st2 = 0.0; $wt = 0.0; $wb = 0.0; $s1 = 0.0; $s2 = 0.0; $par = 0
            if ([string]$sty -match 'Waffle' -and $m.PropArea.GetSlabWaffle($pr, [ref]$od, [ref]$st2, [ref]$wt, [ref]$wb, [ref]$s1, [ref]$s2) -eq 0) { $th = $od; $inf.h = $od; $inf.hf = $st2; $inf.bwt = $wt; $inf.bwb = $wb; $inf.s1 = $s1; $inf.s2 = $s2 }
            elseif ([string]$sty -match 'Ribbed' -and $m.PropArea.GetSlabRibbed($pr, [ref]$od, [ref]$st2, [ref]$wt, [ref]$wb, [ref]$s1, [ref]$par) -eq 0) { $th = $od; $inf.h = $od; $inf.hf = $st2; $inf.bwt = $wt; $inf.bwb = $wb; $inf.s1 = $s1; $inf.par = $par }
          } catch {}
          $hcache[$pr] = $th; $out.props[$pr] = $inf
        }
        $np = 0; [string[]]$pts = @(); [void]$m.AreaObj.GetPoints($a, [ref]$np, [ref]$pts); $poly = @()
        foreach ($p in $pts) { $x = 0.0; $y = 0.0; $z = 0.0; [void]$m.PointObj.GetCoordCartesian($p, [ref]$x, [ref]$y, [ref]$z, 'Global'); $poly += , @([math]::Round($x, 3), [math]::Round($y, 3)); $zst = $z }
        [void]$losas.Add([ordered]@{ id = $a; lb = $it[1]; prop = $pr; h = $hcache[$pr]; p = $poly })
        # resultados de todos los elementos de la losa para las combinaciones elegidas
        $nr = 0; [string[]]$o1 = @(); [string[]]$el = @(); [string[]]$pe = @(); [string[]]$lc = @(); [string[]]$stp = @(); [double[]]$sn = @()
        [double[]]$f11 = @(); [double[]]$f22 = @(); [double[]]$f12 = @(); [double[]]$fmx = @(); [double[]]$fmn = @(); [double[]]$fan = @(); [double[]]$fvm = @()
        [double[]]$m11 = @(); [double[]]$m22 = @(); [double[]]$m12 = @(); [double[]]$mmx = @(); [double[]]$mmn = @(); [double[]]$man = @(); [double[]]$v13 = @(); [double[]]$v23 = @(); [double[]]$vmx = @(); [double[]]$van = @()
        $rr = $m.Results.AreaForceShell($a, [ETABSv1.eItemTypeElm]::ObjectElm, [ref]$nr, [ref]$o1, [ref]$el, [ref]$pe, [ref]$lc, [ref]$stp, [ref]$sn, [ref]$f11, [ref]$f22, [ref]$f12, [ref]$fmx, [ref]$fmn, [ref]$fan, [ref]$fvm, [ref]$m11, [ref]$m22, [ref]$m12, [ref]$mmx, [ref]$mmn, [ref]$man, [ref]$v13, [ref]$v23, [ref]$vmx, [ref]$van)
        if ($rr -ne 0 -or $nr -eq 0) { continue }
        # promedio de los nudos por elemento y combinación; luego envolvente
        $acc = @{}
        for ($i = 0; $i -lt $nr; $i++) {
          $k = $el[$i] + '|' + $lc[$i] + '|' + $stp[$i]
          if (-not $acc.ContainsKey($k)) { $acc[$k] = @($el[$i], 0.0, 0.0, 0.0, 0.0, 0, 0.0, 0.0) }
          $q = $acc[$k]; $q[1] += $m11[$i]; $q[2] += $m22[$i]; $q[3] += $m12[$i]; $q[4] = [math]::Max($q[4], $vmx[$i]); $q[5] += 1; $q[6] += $v13[$i]; $q[7] += $v23[$i]
        }
        $env = @{}
        foreach ($q in $acc.Values) {
          $e = $q[0]; $n = [math]::Max(1, $q[5]); $a11 = $q[1] / $n; $a22 = $q[2] / $n; $a12 = [math]::Abs($q[3] / $n)
          if (-not $env.ContainsKey($e)) { $env[$e] = @(-1e9, 1e9, -1e9, 1e9, 0.0, 0.0, 0.0, 0.0) }
          $w = $env[$e]; $w[0] = [math]::Max($w[0], $a11); $w[1] = [math]::Min($w[1], $a11); $w[2] = [math]::Max($w[2], $a22); $w[3] = [math]::Min($w[3], $a22); $w[4] = [math]::Max($w[4], $a12); $w[5] = [math]::Max($w[5], $q[4]); $w[6] = [math]::Max($w[6], [math]::Abs($q[6] / $n)); $w[7] = [math]::Max($w[7], [math]::Abs($q[7] / $n))
        }
        foreach ($e in $env.Keys) {
          $npe = 0; [string[]]$pp = @(); [void]$m.AreaElm.GetPoints($e, [ref]$npe, [ref]$pp); $pg = @(); foreach ($p in $pp) { $c = PXY $p; $pg += , @($c[0], $c[1]) }
          $w = $env[$e]
          [void]$els.Add(@($a, $pg, [math]::Round($w[0], 2), [math]::Round($w[1], 2), [math]::Round($w[2], 2), [math]::Round($w[3], 2), [math]::Round($w[4], 2), [math]::Round($w[5], 2), [math]::Round($w[6], 2), [math]::Round($w[7], 2)))
        }
      }
      $out.pisos += [ordered]@{ story = $sto; z = $zst; losas = @($losas); e = @($els); ab = @($abs) }
      & $Paso ($sto + ': ' + $els.Count + ' elementos de malla')
    }
    try { [void]$obj.ApplicationExit($false) } catch {}
    Fin $out; Log 'Esfuerzos de losas leídos.'; exit 0
  }

  if ($Accion -eq 'generar') {
    if (-not (Test-Path -LiteralPath $Entrada)) { throw ('No existe el paquete: ' + $Entrada) }
    $G = Get-Content -LiteralPath $Entrada -Raw -Encoding UTF8 | ConvertFrom-Json
    $origen = [string]$G.origen; $destino = [string]$G.destino
    if (-not (Test-Path -LiteralPath $origen)) { throw ('No existe el modelo de origen: ' + $origen) }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $num = { param($s) $v = 0.0; $t = ([string]$s).Trim(); if ($t -eq '') { return $null }; if ([double]::TryParse($t, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::CurrentCulture, [ref]$v)) { return $v }; if ([double]::TryParse($t.Replace(',', '.'), [System.Globalization.NumberStyles]::Float, $inv, [ref]$v)) { return $v }; return $null }
    $out = [ordered]@{ ok = $true; version = [string]$G.version; archivo = $destino; origen = $origen; pasos = @(); avisos = @(); geo = $null; res = $null; config = [ordered]@{} }
    $Paso = { param($t) Log $t; $out.pasos += $t }

    # 1. copia (con respaldo si ya existe)
    if (Test-Path -LiteralPath $destino) {
      $rd = Join-Path (Split-Path $destino) 'Respaldos UNIP'; if (-not (Test-Path -LiteralPath $rd)) { New-Item -ItemType Directory -Path $rd | Out-Null }
      $bk = Join-Path $rd ((Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + (Split-Path $destino -Leaf)); Copy-Item -LiteralPath $destino -Destination $bk -Force
      & $Paso ('Respaldo de la versión anterior: ' + $bk)
    }
    $dd = Split-Path $destino; if (-not (Test-Path -LiteralPath $dd)) { New-Item -ItemType Directory -Path $dd | Out-Null }
    Copy-Item -LiteralPath $origen -Destination $destino -Force
    & $Paso ('Copia creada: ' + (Split-Path $destino -Leaf) + ' (el modelo de origen no se modifica)')

    # 2. ETABS en segundo plano
    & $Paso 'Abriendo ETABS en segundo plano…'
    $obj = $helper.CreateObject($etabsExe); [void]$obj.ApplicationStart(); try { [void]$obj.Hide() } catch {}
    $m = $obj.SapModel
    if ($m.File.OpenFile($destino) -ne 0) { throw 'ETABS no pudo abrir la copia.' }
    [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C)
    [void]$m.SetModelIsLocked($false)

    # utilidades de tablas
    function TblRead($key) {
      [string[]]$fk = @(); $ver = 0; [string[]]$fi = @(); $n = 0; [string[]]$d = @()
      $r = $m.DatabaseTables.GetTableForDisplayArray($key, [ref]$fk, '', [ref]$ver, [ref]$fi, [ref]$n, [ref]$d)
      $rows = New-Object System.Collections.ArrayList
      if ($r -ne 0 -or $n -le 0) { return ,$rows }
      $nf = $fi.Count
      $al = @(); for ($j = 0; $j -lt $nf; $j++) { $al += ($fi[$j] -creplace '([a-z])([A-Z])', '$1 $2') }
      for ($i = 0; $i -lt $n; $i++) { $o = [ordered]@{}; for ($j = 0; $j -lt $nf; $j++) { $v = $d[$i * $nf + $j]; $o[$fi[$j]] = $v; if ($al[$j] -ne $fi[$j]) { $o[$al[$j]] = $v } }; [void]$rows.Add($o) }
      return ,$rows
    }
    function TblApply($key) {
      $ne = 0; $nerr = 0; $nw = 0; $ni = 0; $lg = ''
      [void]$m.DatabaseTables.ApplyEditedTables($true, [ref]$ne, [ref]$nerr, [ref]$nw, [ref]$ni, [ref]$lg)
      if ($lg) { $t = ($lg -replace '\s+', ' '); if ($t.Length -gt 700) { $t = $t.Substring(0, 700) + '…' }; Log ('  registro de importación (' + $key + '): ' + $t) }
      if ($ne -gt 0 -or $nerr -gt 0) { Aviso ('Tabla ' + $key + ': ' + $ne + ' errores graves, ' + $nerr + ' errores'); return $false }
      return $true
    }
    function TblEdit($key, $fnRow) {
      $ver = 0; [string[]]$fi = @(); $n = 0; [string[]]$d = @()
      $r = $m.DatabaseTables.GetTableForEditingArray($key, '', [ref]$ver, [ref]$fi, [ref]$n, [ref]$d)
      if ($r -ne 0) { Aviso ('Tabla no editable: ' + $key); return $false }
      $nf = $fi.Count; $ix = @{}; for ($j = 0; $j -lt $nf; $j++) { $ix[$fi[$j]] = $j }
      $keep = New-Object System.Collections.Generic.List[string]; $nk = 0
      for ($i = 0; $i -lt $n; $i++) {
        $b = $i * $nf; $antes = ($d[$b..($b + $nf - 1)] -join '|')
        & $fnRow $ix $d $b
        if (($d[$b..($b + $nf - 1)] -join '|') -ne $antes) { for ($j = 0; $j -lt $nf; $j++) { $keep.Add($d[$b + $j]) }; $nk++ }
      }
      if ($nk -eq 0) { Log ('  ' + $key + ': ya estaba como se requiere'); return $true }
      [string[]]$nd = $keep.ToArray()
      [void]$m.DatabaseTables.SetTableForEditingArray($key, [ref]$ver, [ref]$fi, $nk, [ref]$nd)
      Log ('  ' + $key + ': ' + $nk + ' filas modificadas')
      return (TblApply $key)
    }
    # reemplaza en una tabla las filas de ciertos nombres por filas nuevas (las filas de continuación no repiten el nombre)
    function TblPut($key, [string[]]$quitar, $nuevas, $fnOtras) {
      $ver = 0; [string[]]$fi = @(); $n = 0; [string[]]$d = @()
      $r = $m.DatabaseTables.GetTableForEditingArray($key, '', [ref]$ver, [ref]$fi, [ref]$n, [ref]$d)
      if ($r -ne 0 -or $fi.Count -eq 0) {
        $nfl = 0; [string[]]$fk = @(); [string[]]$fnm = @(); [string[]]$fds = @(); [string[]]$fu = @(); [bool[]]$fim = @()
        [void]$m.DatabaseTables.GetAllFieldsInTable($key, [ref]$ver, [ref]$nfl, [ref]$fk, [ref]$fnm, [ref]$fds, [ref]$fu, [ref]$fim)
        $fi = @(); for ($j = 0; $j -lt $nfl; $j++) { if ($fim[$j]) { $fi += $fk[$j] } }; $n = 0; $d = @()
      }
      $nf = $fi.Count; if ($nf -eq 0) { throw ('sin campos en ' + $key) }
      $ix = @{}; for ($j = 0; $j -lt $nf; $j++) { $ix[$fi[$j]] = $j }
      $L = New-Object System.Collections.Generic.List[string]; $cnt = 0; $cur = ''
      for ($i = 0; $i -lt $n; $i++) {
        $b = $i * $nf; if ($ix.ContainsKey('Name') -and $d[$b + $ix['Name']]) { $cur = $d[$b + $ix['Name']] }
        if ($quitar -contains $cur) { continue }
        if ($fnOtras) { & $fnOtras $ix $d $b }
        for ($j = 0; $j -lt $nf; $j++) { $L.Add($d[$b + $j]) }; $cnt++
      }
      foreach ($h in $nuevas) { for ($j = 0; $j -lt $nf; $j++) { $k = $fi[$j]; if ($h.ContainsKey($k)) { $L.Add([string]$h[$k]) } else { $L.Add('') } }; $cnt++ }
      [string[]]$nd = $L.ToArray()
      [void]$m.DatabaseTables.SetTableForEditingArray($key, [ref]$ver, [ref]$fi, $cnt, [ref]$nd)
      return (TblApply $key)
    }
    $fmt = { param($v) ([double]$v).ToString([System.Globalization.CultureInfo]::CurrentCulture) }

    # geometría (para el informe de cambios entre versiones)
    function Geo() {
      $nfr = 0; [string[]]$fn = @(); [string[]]$fp = @(); [string[]]$fs = @(); [string[]]$p1 = @(); [string[]]$p2 = @()
      [double[]]$x1 = @(); [double[]]$y1 = @(); [double[]]$z1 = @(); [double[]]$x2 = @(); [double[]]$y2 = @(); [double[]]$z2 = @(); [double[]]$an = @()
      [double[]]$o1 = @(); [double[]]$o2 = @(); [double[]]$o3 = @(); [double[]]$o4 = @(); [double[]]$o5 = @(); [double[]]$o6 = @(); [int[]]$cp = @()
      [void]$m.FrameObj.GetAllFrames([ref]$nfr, [ref]$fn, [ref]$fp, [ref]$fs, [ref]$p1, [ref]$p2, [ref]$x1, [ref]$y1, [ref]$z1, [ref]$x2, [ref]$y2, [ref]$z2, [ref]$an, [ref]$o1, [ref]$o2, [ref]$o3, [ref]$o4, [ref]$o5, [ref]$o6, [ref]$cp, 'Global')
      $fr = New-Object System.Collections.ArrayList
      for ($i = 0; $i -lt $nfr; $i++) { $lab = ''; $st = ''; try { [void]$m.FrameObj.GetLabelFromName($fn[$i], [ref]$lab, [ref]$st) } catch {}; [void]$fr.Add(@($fn[$i], $lab, $st, $fp[$i], [math]::Round($x1[$i], 3), [math]::Round($y1[$i], 3), [math]::Round($z1[$i], 3), [math]::Round($x2[$i], 3), [math]::Round($y2[$i], 3), [math]::Round($z2[$i], 3))) }
      $na = 0; [string[]]$anm = @(); [void]$m.AreaObj.GetNameList([ref]$na, [ref]$anm)
      $ar = New-Object System.Collections.ArrayList
      foreach ($a in $anm) { $pr = ''; [void]$m.AreaObj.GetProperty($a, [ref]$pr); $lab = ''; $st = ''; try { [void]$m.AreaObj.GetLabelFromName($a, [ref]$lab, [ref]$st) } catch {}; [void]$ar.Add(@($a, $lab, $st, $pr)) }
      return [ordered]@{ frames = @($fr); areas = @($ar) }
    }
    try { $out.geo = Geo; & $Paso ('Geometría: ' + $out.geo.frames.Count + ' barras · ' + $out.geo.areas.Count + ' áreas') } catch { Aviso ('No se pudo leer la geometría: ' + $_.Exception.Message) }

    # 3. materiales del proyecto
    try {
      $nmt = 0; [string[]]$mts = @(); [void]$m.PropMaterial.GetNameList([ref]$nmt, [ref]$mts, [System.Enum]::ToObject([ETABSv1.eMatType], 0))
      foreach ($mn in $mts) {
        [ETABSv1.eMatType]$mt = [ETABSv1.eMatType]::Concrete; $col = 0; $nt = ''; $gd = ''
        [void]$m.PropMaterial.GetMaterial($mn, [ref]$mt, [ref]$col, [ref]$nt, [ref]$gd)
        if ($mt -eq [ETABSv1.eMatType]::Concrete) {
          $fc = 0.0; $lw = $false; $fcs = 0.0; $sst = 0; $ssh = 0; $sfc = 0.0; $su = 0.0; $fsl = 0.0; $fa = 0.0; $da = 0.0
          if ($m.PropMaterial.GetOConcrete_1($mn, [ref]$fc, [ref]$lw, [ref]$fcs, [ref]$sst, [ref]$ssh, [ref]$sfc, [ref]$su, [ref]$fsl, [ref]$fa, [ref]$da, 0) -eq 0) {
            [void]$m.PropMaterial.SetOConcrete_1($mn, [double]$G.fc * 1000, $lw, $fcs, $sst, $ssh, $sfc, $su, $fsl, $fa, $da, 0)
          }
          [void]$m.PropMaterial.SetMPIsotropic($mn, [double]$G.Ec * 1000, [double]$G.nu, 0.0000099, 0)
          [void]$m.PropMaterial.SetWeightAndMass($mn, 1, [double]$G.gamma, 0)
        }
        if ($mt -eq [ETABSv1.eMatType]::Rebar) {
          $fy = 0.0; $fu = 0.0; $efy = 0.0; $efu = 0.0; $sst = 0; $ssh = 0; $sh = 0.0; $su = 0.0; $fsl = 0.0; $cal = $false
          if ($m.PropMaterial.GetORebar_1($mn, [ref]$fy, [ref]$fu, [ref]$efy, [ref]$efu, [ref]$sst, [ref]$ssh, [ref]$sh, [ref]$su, [ref]$fsl, [ref]$cal, 0) -eq 0) {
            $nfy = [double]$G.fy * 1000; $k = if ($fy -gt 0) { $nfy / $fy } else { 1 }
            [void]$m.PropMaterial.SetORebar_1($mn, $nfy, $fu * $k, $efy * $k, $efu * $k, $sst, $ssh, $sh, $su, $fsl, $cal, 0)
          }
        }
      }
      & $Paso ("Materiales: hormigón f'c = " + $G.fc + ' MPa, Ec = ' + [math]::Round([double]$G.Ec) + ' MPa · acero fy = ' + $G.fy + ' MPa')
    } catch { Aviso ('Materiales: ' + $_.Exception.Message) }

    # 4. patrones de carga y casos
    $pats = @{}
    try {
      $np = 0; [string[]]$pn = @(); [void]$m.LoadPatterns.GetNameList([ref]$np, [ref]$pn); foreach ($p in $pn) { $pats[$p] = 1 }
    } catch {}
    function EnsurePat($name, $type, $sw) { if (-not $pats.ContainsKey($name)) { if ($m.LoadPatterns.Add($name, $type, $sw, $true) -eq 0) { $pats[$name] = 1; & $Paso ('Patrón creado: ' + $name) } } }
    try {
      EnsurePat 'PP' ([ETABSv1.eLoadPatternType]::Dead) 1
      EnsurePat 'CM' ([ETABSv1.eLoadPatternType]::SuperDead) 0
      EnsurePat 'CV' ([ETABSv1.eLoadPatternType]::Live) 0
    } catch { Aviso ('Patrones: ' + $_.Exception.Message) }
    # caso lineal de cada patrón (el nombre del caso puede diferir del patrón, p. ej. Dead para PP)
    $caseOf = @{}
    try {
      $ls = TblRead 'Load Case Definitions - Linear Static'
      foreach ($r in $ls) { if ($r['LoadName'] -and -not $caseOf.ContainsKey([string]$r['LoadName'])) { $caseOf[[string]$r['LoadName']] = [string]$r['Name'] } }
    } catch {}
    foreach ($p in @('PP', 'CM', 'CV', 'ETR', 'NIE', 'CVT')) { if ($pats.ContainsKey($p) -and -not $caseOf.ContainsKey($p)) { $caseOf[$p] = $p } }
    $out.config.casos = $caseOf

    # 5. cargas sobre losas, por nivel y por losa
    $floors = New-Object System.Collections.ArrayList; $walls = New-Object System.Collections.ArrayList
    try {
      $na = 0; [string[]]$an = @(); [void]$m.AreaObj.GetNameList([ref]$na, [ref]$an)
      foreach ($a in $an) {
        [ETABSv1.eAreaDesignOrientation]$o = [ETABSv1.eAreaDesignOrientation]::Floor; [void]$m.AreaObj.GetDesignOrientation($a, [ref]$o)
        $pr = ''; [void]$m.AreaObj.GetProperty($a, [ref]$pr); if (-not $pr -or $pr -eq 'None') { continue }
        $isop = $false; try { [void]$m.AreaObj.GetOpening($a, [ref]$isop) } catch {}; if ($isop) { continue }
        if ($o -eq [ETABSv1.eAreaDesignOrientation]::Wall) { [void]$walls.Add($a) } elseif ($o -eq [ETABSv1.eAreaDesignOrientation]::Floor) { [void]$floors.Add($a) }
      }
      $cg = @{}; foreach ($x in $G.cargas) { $cg[[string]$x.nivel] = $x }
      $ov = @{}; if ($G.areaCargas) { foreach ($k in $G.areaCargas.PSObject.Properties) { $ov[$k.Name] = $k.Value } }
      $nl = 0
      foreach ($a in $floors) {
        $lab = ''; $st = ''; [void]$m.AreaObj.GetLabelFromName($a, [ref]$lab, [ref]$st)
        $c = $cg[$st]; if ($ov.ContainsKey($a)) { $c = $ov[$a] }
        if ($c) {
          [void]$m.AreaObj.SetLoadUniform($a, 'CM', [double]$c.CM, 10, $true, 'Global', [ETABSv1.eItemType]::Objects)
          [void]$m.AreaObj.SetLoadUniform($a, 'CV', [double]$c.CV, 10, $true, 'Global', [ETABSv1.eItemType]::Objects)
          $nl++
        }
      }
      & $Paso ('Cargas CM y CV en ' + $nl + ' de ' + $floors.Count + ' losas (' + $ov.Count + ' con carga propia)')
    } catch { Aviso ('Cargas de losas: ' + $_.Exception.Message) }

    # 6. cargas especiales
    try {
      $ne = 0
      foreach ($e in $G.especiales) {
        $pat = [string]$e.pat; if (-not $pats.ContainsKey($pat)) { Aviso ('Patrón inexistente para carga especial: ' + $pat); continue }
        if ($e.t -eq 'p') {
          $pnm = ''; [void]$m.PointObj.AddCartesian([double]$e.x, [double]$e.y, [double]$e.z, [ref]$pnm, '', 'Global', $false, 0)
          [double[]]$fv = @(0, 0, - [double]$e.v, 0, 0, 0); if ($m.PointObj.SetLoadForce($pnm, $pat, [ref]$fv, $false, 'Global', [ETABSv1.eItemType]::Objects) -eq 0) { $ne++ }
        } elseif ($e.t -eq 'l' -and $e.modo -eq 'libre') {
          # línea libre sobre la losa (antepecho, muro de tabique): barra nula (None) con la carga; si ETABS no la acepta, cargas puntuales cada 0,5 m
          $fnm = ''; $rf = $m.FrameObj.AddByCoord([double]$e.x1, [double]$e.y1, [double]$e.z, [double]$e.x2, [double]$e.y2, [double]$e.z, [ref]$fnm, 'None', '', 'Global')
          if ($rf -eq 0 -and $fnm -and $m.FrameObj.SetLoadDistributed($fnm, $pat, 1, 10, 0, 1, [double]$e.v, [double]$e.v, 'Global', $true, $false, [ETABSv1.eItemType]::Objects) -eq 0) { $ne++; Log ('  línea libre ' + $fnm + ': ' + $e.v + ' kN/m ' + $pat) }
          else { if ($fnm) { try { [void]$m.FrameObj.Delete($fnm, [ETABSv1.eItemType]::Objects) } catch {} }
            $Ll = [math]::Sqrt([math]::Pow([double]$e.x2 - [double]$e.x1, 2) + [math]::Pow([double]$e.y2 - [double]$e.y1, 2)); $np = [math]::Max(2, [int][math]::Ceiling($Ll / 0.5) + 1); $okp = 0
            for ($q = 0; $q -lt $np; $q++) { $tq = $q / ($np - 1); $w = if ($q -eq 0 -or $q -eq $np - 1) { 0.5 } else { 1.0 }; $pnm = ''; [void]$m.PointObj.AddCartesian([double]$e.x1 + $tq * ([double]$e.x2 - [double]$e.x1), [double]$e.y1 + $tq * ([double]$e.y2 - [double]$e.y1), [double]$e.z, [ref]$pnm, '', 'Global', $false, 0)
              [double[]]$fv = @(0, 0, - [double]$e.v * $Ll / ($np - 1) * $w, 0, 0, 0); if ($m.PointObj.SetLoadForce($pnm, $pat, [ref]$fv, $false, 'Global', [ETABSv1.eItemType]::Objects) -eq 0) { $okp++ } }
            if ($okp -eq $np) { $ne++; Log ('  línea libre como ' + $np + ' cargas puntuales: ' + $e.d) } else { Aviso ('No se pudo aplicar la carga lineal libre ' + $e.d) } }
        } elseif ($e.t -eq 'l') {
          $d1 = 0.0; $d2 = 1.0; if ($e.ra -ne $null) { $d1 = [double]$e.ra }; if ($e.rb -ne $null) { $d2 = [double]$e.rb }
          if ($m.FrameObj.SetLoadDistributed([string]$e.obj, $pat, 1, 10, $d1, $d2, [double]$e.v, [double]$e.v, 'Global', $true, $false, [ETABSv1.eItemType]::Objects) -eq 0) { $ne++ } else { Aviso ('No se aplicó la carga lineal en la barra ' + $e.obj) }
        } elseif ($e.t -eq 'a' -and $e.modo -eq 'rect') {
          # porción de losa: área sin rigidez (None) con la carga; ETABS la transmite a la losa de abajo
          $xa = [double]$e.x1; $xb = [double]$e.x2; $ya = [double]$e.y1; $yb = [double]$e.y2; $zz = [double]$e.z
          [double[]]$ax = @($xa, $xb, $xb, $xa); [double[]]$ay = @($ya, $ya, $yb, $yb); [double[]]$az = @($zz, $zz, $zz, $zz); $anm = ''
          $ra = $m.AreaObj.AddByCoord(4, [ref]$ax, [ref]$ay, [ref]$az, [ref]$anm, 'None', '', 'Global')
          if ($ra -ne 0 -or -not $anm) { $ra = $m.AreaObj.AddByCoord(4, [ref]$ax, [ref]$ay, [ref]$az, [ref]$anm, 'Default', '', 'Global'); if ($ra -eq 0) { try { [void]$m.AreaObj.SetProperty($anm, 'None', [ETABSv1.eItemType]::Objects) } catch {} } }
          if ($ra -eq 0 -and $anm -and $m.AreaObj.SetLoadUniform($anm, $pat, [double]$e.v, 10, $true, 'Global', [ETABSv1.eItemType]::Objects) -eq 0) { $ne++; Log ('  porción de losa ' + $anm + ': ' + $e.v + ' kN/m² ' + $pat) } else { Aviso ('No se pudo crear la porción de losa para ' + $e.d) }
        } elseif ($e.t -eq 'a') {
          if ($m.AreaObj.SetLoadUniform([string]$e.obj, $pat, [double]$e.v, 10, $false, 'Global', [ETABSv1.eItemType]::Objects) -eq 0) { $ne++ } else { Aviso ('No se aplicó la carga de área en ' + $e.obj) }
        }
      }
      if ($G.especiales) { & $Paso ('Cargas especiales: ' + $ne + ' de ' + @($G.especiales).Count) }
    } catch { Aviso ('Cargas especiales: ' + $_.Exception.Message) }

    # 7. diafragmas rígidos en todas las losas sin diafragma
    try {
      $nd = 0; [string[]]$dn = @(); [void]$m.Diaphragm.GetNameList([ref]$nd, [ref]$dn)
      if (-not ($dn -contains 'D1')) { [void]$m.Diaphragm.SetDiaphragm('D1', $false) }
      $asg = 0
      foreach ($a in $floors) { $d = ''; try { [void]$m.AreaObj.GetDiaphragm($a, [ref]$d) } catch {}; if (-not $d -or $d -eq 'None' -or $d -eq 'Disconnect') { [void]$m.AreaObj.SetDiaphragm($a, 'D1'); $asg++ } }
      & $Paso ('Diafragmas rígidos: ' + $floors.Count + ' losas (' + $asg + ' asignadas ahora a D1)')
    } catch { Aviso ('Diafragmas: ' + $_.Exception.Message) }

    # 8. malla de losas y muros
    $msz = [double]$G.opciones.malla
    try {
      $ok1 = TblEdit 'Analysis Options - Automatic Mesh Settings for Floors' { param($ix, $d, $b) if ($ix.ContainsKey('MeshOpt')) { $d[$b + $ix['MeshOpt']] = 'General' }; if ($ix.ContainsKey('MaxMeshSize')) { $d[$b + $ix['MaxMeshSize']] = (& $fmt $msz) } }
      $ok2 = TblEdit 'Area Assignments - Floor Auto Mesh Options' { param($ix, $d, $b) if ($ix.ContainsKey('AtGrids') -and $d[$b + $ix['AtGrids']] -ne 'Yes') { $d[$b + $ix['AtGrids']] = 'No' }; if ($ix.ContainsKey('Restraints') -and $d[$b + $ix['Restraints']] -ne 'Yes') { $d[$b + $ix['Restraints']] = 'No' }; $d[$b + $ix['MeshOption']] = 'Auto Cookie Cut'; foreach ($k in @('AtBeams', 'AtWalls', 'Submesh')) { if ($ix.ContainsKey($k)) { $d[$b + $ix[$k]] = 'Yes' } }; if ($ix.ContainsKey('SubmeshSize')) { $d[$b + $ix['SubmeshSize']] = (& $fmt $msz) } }
      $ok3 = TblEdit 'Analysis Options - Automatic Rectangular Mesh Options for Walls' { param($ix, $d, $b) foreach ($k in $ix.Keys) { if ($k -match 'Max.*Size|MeshSize') { $d[$b + $ix[$k]] = (& $fmt $msz) } } }
      & $Paso ('Malla de ' + $msz + ' m en losas y muros' + $(if (-not ($ok1 -and $ok2 -and $ok3)) { ' (revise los avisos)' } else { '' }))
    } catch { Aviso ('Malla: ' + $_.Exception.Message) }

    # 9. end length offsets con zona rígida
    $rz = [double]$G.opciones.rz; $nfo = 0
    try {
      $nfr = 0; [string[]]$fnl = @(); [void]$m.FrameObj.GetNameList([ref]$nfr, [ref]$fnl)
      foreach ($f in $fnl) { if ($m.FrameObj.SetEndLengthOffset($f, $true, 0, 0, $rz, [ETABSv1.eItemType]::Objects) -eq 0) { $nfo++ } }
      & $Paso ('End length offsets automáticos con zona rígida ' + $rz + ' en ' + $nfo + ' barras')
    } catch { Aviso ('End length offsets: ' + $_.Exception.Message) }

    # 10. secciones en uso, inercias fisuradas y purga
    try {
      $useF = @{}; $kind = @{}
      foreach ($f in $fnl) {
        $pr = ''; $sa = ''; [void]$m.FrameObj.GetSection($f, [ref]$pr, [ref]$sa); $useF[$pr] = 1
        $p1 = ''; $p2 = ''; [void]$m.FrameObj.GetPoints($f, [ref]$p1, [ref]$p2); $xa = 0.0; $ya = 0.0; $za = 0.0; $xb = 0.0; $yb = 0.0; $zb = 0.0
        [void]$m.PointObj.GetCoordCartesian($p1, [ref]$xa, [ref]$ya, [ref]$za, 'Global'); [void]$m.PointObj.GetCoordCartesian($p2, [ref]$xb, [ref]$yb, [ref]$zb, 'Global')
        $vert = ([math]::Abs($za - $zb) -gt 0.1 -and [math]::Sqrt(($xa - $xb) * ($xa - $xb) + ($ya - $yb) * ($ya - $yb)) -lt 0.05)
        if (-not $kind.ContainsKey($pr)) { $kind[$pr] = @(0, 0) }; if ($vert) { $kind[$pr][0]++ } else { $kind[$pr][1]++ }
      }
      $useA = @{}; $akind = @{}
      foreach ($a in $floors) { $pr = ''; [void]$m.AreaObj.GetProperty($a, [ref]$pr); $useA[$pr] = 1; $akind[$pr] = 'losa' }
      foreach ($a in $walls) { $pr = ''; [void]$m.AreaObj.GetProperty($a, [ref]$pr); $useA[$pr] = 1; $akind[$pr] = 'muro' }
      if ($G.opciones.fisuradas) {
        $MD = $G.opciones.mod
        foreach ($s in $useF.Keys) {
          $col = $kind[$s][0] -ge $kind[$s][1]
          [double[]]$mfv = if ($col) { @(1, 1, 1, 1, [double]$MD.col, [double]$MD.col, 1, 1) } else { @(1, 1, 1, [double]$MD.Jviga, [double]$MD.viga, [double]$MD.viga, 1, 1) }
          [void]$m.PropFrame.SetModifiers($s, [ref]$mfv)
        }
        foreach ($s in $useA.Keys) {
          [double[]]$mfv = if ($akind[$s] -eq 'muro') { @([double]$MD.muro, [double]$MD.muro, [double]$MD.muro, [double]$MD.muro, [double]$MD.muro, [double]$MD.muro, 1, 1, 1, 1) } else { @(1, 1, 1, [double]$MD.losa, [double]$MD.losa, [double]$MD.losa, 1, 1, 1, 1) }
          [void]$m.PropArea.SetModifiers($s, [ref]$mfv)
        }
        # los modificadores quedan en las secciones; se anulan los de cada objeto para no multiplicarlos
        [double[]]$one8 = @(1, 1, 1, 1, 1, 1, 1, 1); foreach ($f in $fnl) { [void]$m.FrameObj.SetModifiers($f, [ref]$one8, [ETABSv1.eItemType]::Objects) }
        [double[]]$one10 = @(1, 1, 1, 1, 1, 1, 1, 1, 1, 1); foreach ($a in (@($floors) + @($walls))) { [void]$m.AreaObj.SetModifiers($a, [ref]$one10, [ETABSv1.eItemType]::Objects) }
        & $Paso ('Inercias fisuradas: vigas ' + $MD.viga + ' (J ' + $MD.Jviga + ') · columnas ' + $MD.col + ' · muros ' + $MD.muro + ' · losas ' + $MD.losa)
      }
      # purga de secciones y materiales sin uso
      $del = New-Object System.Collections.ArrayList
      $nf = 0; [string[]]$fps = @(); [void]$m.PropFrame.GetNameList([ref]$nf, [ref]$fps, [System.Enum]::ToObject([ETABSv1.eFramePropType], 0))
      foreach ($s in $fps) { if (-not $useF.ContainsKey($s)) { if ($m.PropFrame.Delete($s) -eq 0) { [void]$del.Add('barra: ' + $s) } } }
      $na2 = 0; [string[]]$aps = @(); [void]$m.PropArea.GetNameList([ref]$na2, [ref]$aps, 0)
      foreach ($s in $aps) { if (-not $useA.ContainsKey($s) -and $s -ne 'None') { if ($m.PropArea.Delete($s) -eq 0) { [void]$del.Add('área: ' + $s) } } }
      $usedM = @{}
      foreach ($s in $useF.Keys) { $pm = ''; try { $fnm = ''; $t3 = 0.0; $t2 = 0.0; $col = 0; $nt = ''; $gd = ''; if ($m.PropFrame.GetRectangle($s, [ref]$fnm, [ref]$pm, [ref]$t3, [ref]$t2, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $usedM[$pm] = 1 } elseif ($m.PropFrame.GetCircle($s, [ref]$fnm, [ref]$pm, [ref]$t3, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $usedM[$pm] = 1 } } catch {}
        try { $ml = ''; $mc = ''; $ct = 0.0; $cb = 0.0; $a1 = 0.0; $a2 = 0.0; $a3 = 0.0; $a4 = 0.0; if ($m.PropFrame.GetRebarBeam($s, [ref]$ml, [ref]$mc, [ref]$ct, [ref]$cb, [ref]$a1, [ref]$a2, [ref]$a3, [ref]$a4) -eq 0) { $usedM[$ml] = 1; $usedM[$mc] = 1 } } catch {}
        try { $ml = ''; $mc = ''; $pt = 0; $ctp = 0; $cv = 0.0; $nc = 0; $n3 = 0; $n2 = 0; $rs = ''; $ts = ''; $tsp = 0.0; $t2n = 0; $t3n = 0; $tbd = $false; if ($m.PropFrame.GetRebarColumn($s, [ref]$ml, [ref]$mc, [ref]$pt, [ref]$ctp, [ref]$cv, [ref]$nc, [ref]$n3, [ref]$n2, [ref]$rs, [ref]$ts, [ref]$tsp, [ref]$t2n, [ref]$t3n, [ref]$tbd) -eq 0) { $usedM[$ml] = 1; $usedM[$mc] = 1 } } catch {} }
      foreach ($s in $useA.Keys) { try { [ETABSv1.eSlabType]$sty = [ETABSv1.eSlabType]::Slab; [ETABSv1.eShellType]$shy = [ETABSv1.eShellType]::ShellThin; $pm = ''; $th = 0.0; $col = 0; $nt = ''; $gd = ''; if ($m.PropArea.GetSlab($s, [ref]$sty, [ref]$shy, [ref]$pm, [ref]$th, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $usedM[$pm] = 1 } else { [ETABSv1.eWallPropType]$wty = [ETABSv1.eWallPropType]::Specified; if ($m.PropArea.GetWall($s, [ref]$wty, [ref]$shy, [ref]$pm, [ref]$th, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $usedM[$pm] = 1 } } } catch {} }
      foreach ($mn in $mts) { if (-not $usedM.ContainsKey($mn)) { if ($m.PropMaterial.Delete($mn) -eq 0) { [void]$del.Add('material: ' + $mn) } } }
      $out.config.purgados = @($del)
      & $Paso ('Purga: ' + $del.Count + ' secciones y materiales sin uso eliminados')
    } catch { Aviso ('Secciones y purga: ' + $_.Exception.Message) }

    # 11. configuración base UNIP: se conserva la del modelo (casos, espectros, masa, P-Delta, combinaciones);
    #     lo que falte se completa desde la plantilla UNIP y solo se cambia lo definido en los pasos anteriores
    $Z0c = [System.Enum]::ToObject([ETABSv1.eLoadCaseType], 0)
    function NombresCasos() { $nn = 0; [string[]]$cc = @(); [void]$m.LoadCases.GetNameList([ref]$nn, [ref]$cc, $Z0c); return @($cc) }
    function NombresCombos() { $nn = 0; [string[]]$cc = @(); [void]$m.RespCombo.GetNameList([ref]$nn, [ref]$cc); return @($cc) }
    function NombresFunciones() { $nn = 0; [string[]]$cc = @(); try { [void]$m.Func.GetNameList([ref]$nn, [ref]$cc, 0) } catch {}; return @($cc) }
    function LeerEd($key) {
      $ver = 0; [string[]]$fi = @(); $n = 0; [string[]]$d = @()
      $r = $m.DatabaseTables.GetTableForEditingArray($key, '', [ref]$ver, [ref]$fi, [ref]$n, [ref]$d)
      if ($r -ne 0) { return $null }
      return @{ fi = $fi; n = $n; d = $d; ver = $ver }
    }
    # agrega a una tabla de definiciones los grupos (nombre + filas de continuación) de la plantilla cuyos nombres faltan
    function TblAgregar($key, $src, [string[]]$faltan) {
      if (-not $src -or $src.n -eq 0 -or $faltan.Count -eq 0) { return 0 }
      $dst = LeerEd $key
      $fi = if ($dst -and $dst.fi.Count) { $dst.fi } else { $src.fi }
      $nf = $fi.Count; $L = New-Object System.Collections.Generic.List[string]; $cnt = 0
      if ($dst) { for ($j = 0; $j -lt $dst.n * $nf; $j++) { $L.Add($dst.d[$j]) }; $cnt = $dst.n }
      $sf = $src.fi; $snf = $sf.Count; $six = @{}; for ($j = 0; $j -lt $snf; $j++) { $six[$sf[$j]] = $j }
      $cur = ''; $add = 0
      for ($i = 0; $i -lt $src.n; $i++) {
        $b = $i * $snf; if ($six.ContainsKey('Name') -and $src.d[$b + $six['Name']]) { $cur = $src.d[$b + $six['Name']] }
        if (-not ($faltan -contains $cur)) { continue }
        foreach ($k in $fi) { if ($six.ContainsKey($k)) { $L.Add($src.d[$b + $six[$k]]) } else { $L.Add('') } }; $cnt++; $add++
      }
      if ($add -eq 0) { return 0 }
      $ver = if ($dst) { $dst.ver } else { $src.ver }
      [string[]]$nd = $L.ToArray(); [string[]]$fi2 = $fi
      [void]$m.DatabaseTables.SetTableForEditingArray($key, [ref]$ver, [ref]$fi2, $cnt, [ref]$nd)
      [void](TblApply $key)
      return $add
    }
    try {
      $casosReq = @('Modal', 'SD-X', 'SD-Y', 'Deriva-X', 'Deriva-Y', 'SEX', 'SEY')
      $cas = NombresCasos; $cmb = NombresCombos
      $faltaC = @($casosReq | Where-Object { -not ($cas -contains $_) })
      if ($faltaC.Count -gt 0 -or $cmb.Count -eq 0) {
        $pl = Join-Path (Split-Path $PSScriptRoot) 'plantilla\UNIP_Plantilla_Estructuras.EDB'
        if (-not (Test-Path -LiteralPath $pl)) { Aviso ('Faltan en el modelo: ' + ($faltaC -join ', ') + ' y no se encontró la plantilla UNIP') }
        else {
          & $Paso ('El modelo no tiene ' + $(if ($faltaC.Count) { ($faltaC -join ', ') } else { 'combinaciones' }) + ': se completan desde la plantilla UNIP')
          Chk ($m.File.Save($destino)) 'guardar antes de leer la plantilla'
          $tmpPl = Join-Path $env:TEMP ('UNIP_plantilla_' + (Get-Date -Format 'yyyyMMddHHmmss') + '.EDB'); Copy-Item -LiteralPath $pl $tmpPl -Force
          Chk ($m.File.OpenFile($tmpPl)) 'abrir plantilla'; [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C)
          $plPat = @{}; $nn = 0; [string[]]$pp = @(); [void]$m.LoadPatterns.GetNameList([ref]$nn, [ref]$pp)
          foreach ($p in $pp) { [ETABSv1.eLoadPatternType]$ptyp = [ETABSv1.eLoadPatternType]::Dead; [void]$m.LoadPatterns.GetLoadType($p, [ref]$ptyp); $sw = 0.0; [void]$m.LoadPatterns.GetSelfWTMultiplier($p, [ref]$sw); $plPat[$p] = @($ptyp, $sw) }
          $plCas = NombresCasos; $plCmb = NombresCombos; $plFun = NombresFunciones
          $kT = @('Functions - Response Spectrum - User Defined', 'Mass Source Definition', 'Load Case Definitions - Linear Static', 'Modal Case Definitions - Ritz', 'Modal Case Definitions - Eigen', 'Load Case Definitions - Response Spectrum', 'Load Combination Definitions')
          $TP = @{}; foreach ($k in $kT) { $TP[$k] = LeerEd $k }
          Chk ($m.File.OpenFile($destino)) 'reabrir la versión'; [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C); [void]$m.SetModelIsLocked($false)
          foreach ($p in $plPat.Keys) { if (-not $pats.ContainsKey($p)) { if ($m.LoadPatterns.Add($p, $plPat[$p][0], $plPat[$p][1], $true) -eq 0) { $pats[$p] = 1; & $Paso ('Patrón agregado desde la plantilla: ' + $p) } } }
          $fun = NombresFunciones; $fF = @($plFun | Where-Object { -not ($fun -contains $_) })
          [void](TblAgregar 'Functions - Response Spectrum - User Defined' $TP['Functions - Response Spectrum - User Defined'] $fF)
          $cas = NombresCasos; $fC = @($plCas | Where-Object { -not ($cas -contains $_) })
          foreach ($k in @('Load Case Definitions - Linear Static', 'Modal Case Definitions - Ritz', 'Modal Case Definitions - Eigen', 'Load Case Definitions - Response Spectrum')) { $a = TblAgregar $k $TP[$k] $fC; if ($a) { & $Paso ('Casos agregados desde la plantilla (' + $k + '): ' + $a) } }
          $cmb = NombresCombos; $fK = @($plCmb | Where-Object { -not ($cmb -contains $_) })
          $a = TblAgregar 'Load Combination Definitions' $TP['Load Combination Definitions'] $fK; if ($a) { & $Paso ('Combinaciones agregadas desde la plantilla: ' + $fK.Count) }
          $nn = 0; [string[]]$msN = @(); $msD = LeerEd 'Mass Source Definition'
          if (-not $msD -or $msD.n -eq 0) { $srcM = $TP['Mass Source Definition']; if ($srcM) { $nmM = @(); for ($i = 0; $i -lt $srcM.n; $i++) { $v = $srcM.d[$i * $srcM.fi.Count]; if ($v) { $nmM += $v } }; [void](TblAgregar 'Mass Source Definition' $srcM $nmM) } }
          try { Remove-Item -LiteralPath $tmpPl -Force } catch {}
        }
      } else { & $Paso ('Configuración base del modelo conservada: ' + $cas.Count + ' casos y ' + $cmb.Count + ' combinaciones') }
      $out.config.combos = @(NombresCombos)
    } catch { Aviso ('Configuración base: ' + $_.Exception.Message) }

    # 12. espectro del paso Sismo en las funciones que usan los casos SD y Deriva (se conservan nombres y direcciones)
    $grav = 9.80665
    $RSC = @{}
    function LeerRS($c) { $nn = 0; [string[]]$ln = @(); [string[]]$fu = @(); [double[]]$sf = @(); [string[]]$cs = @(); [double[]]$ag = @(); if ($m.LoadCases.ResponseSpectrum.GetLoads($c, [ref]$nn, [ref]$ln, [ref]$fu, [ref]$sf, [ref]$cs, [ref]$ag) -ne 0) { return $null }; return @{ n = $nn; ln = $ln; fu = $fu; sf = $sf; cs = $cs; ag = $ag } }
    function EscribirRS($c, $R, [double]$sfMain, $fn) {
      # dirección principal = la de mayor factor; las demás (p. ej. U3 vertical) conservan su proporción
      $im = 0; for ($q = 1; $q -lt $R.n; $q++) { if ([math]::Abs($R.sf[$q]) -gt [math]::Abs($R.sf[$im])) { $im = $q } }
      $base = $R.sf[$im]; [double[]]$sf = @(); [string[]]$fu = @()
      for ($q = 0; $q -lt $R.n; $q++) { $sf += $(if ($base -ne 0) { $sfMain * $R.sf[$q] / $base } else { $sfMain }); $fu += $(if ($fn) { $fn } else { $R.fu[$q] }) }
      [string[]]$ln = $R.ln; [string[]]$cs = $R.cs; [double[]]$ag = $R.ag
      return ($m.LoadCases.ResponseSpectrum.SetLoads($c, $R.n, [ref]$ln, [ref]$fu, [ref]$sf, [ref]$cs, [ref]$ag) -eq 0)
    }
    try {
      foreach ($c in @('SD-X', 'SD-Y', 'Deriva-X', 'Deriva-Y')) { $r = LeerRS $c; if ($r -and $r.n -gt 0) { $RSC[$c] = $r } else { Aviso ('El modelo no tiene el caso ' + $c) } }
      $fX = @(); $fY = @(); foreach ($c in $RSC.Keys) { foreach ($f in $RSC[$c].fu) { if ($c -match 'X') { if (-not ($fX -contains $f)) { $fX += $f } } else { if (-not ($fY -contains $f)) { $fY += $f } } } }
      $spX = $G.espectro.X; $spY = $G.espectro.Y
      function FilasEsp($sp, $nombre) { $fr = New-Object System.Collections.ArrayList; $tt = @($sp.T); $vv = @($sp.Sa); for ($q = 0; $q -lt $tt.Count; $q++) { $h = @{ Name = $nombre; Period = (& $fmt ([double]$tt[$q])); Value = (& $fmt ([double]$vv[$q])) }; if ($q -eq 0) { $h['DampRatio'] = (& $fmt 0.05) }; [void]$fr.Add($h) }; return $fr }
      # una sola función: el espectro de diseño NBDS-2023 del paso Sismo (las del modelo quedan como estaban)
      $nF = ([string]$spX.nombre).Trim()
      $filas = New-Object System.Collections.ArrayList; foreach ($h in (FilasEsp $spX $nF)) { [void]$filas.Add($h) }
      if (TblPut 'Functions - Response Spectrum - User Defined' @($nF) $filas $null) {
        $chk = NombresFunciones; if ($chk -contains $nF) { & $Paso ('Espectro de diseño creado: ' + $nF + ' (' + @($spX.T).Count + ' puntos; antes: ' + (@($fX + $fY | Select-Object -Unique) -join ', ') + ')') } else { Aviso ('ETABS no registró la función ' + $nF + ': revise el registro de importación') }
      } else { Aviso 'No se pudo crear el espectro de diseño: revise el registro' }
      # si R difiere entre X e Y, la dirección Y usa la misma función con el factor Rx/Ry
      $ry = 1.0; $sx = 0.0; $sy = 0.0; foreach ($v in $spX.Sa) { $sx += [double]$v }; foreach ($v in $spY.Sa) { $sy += [double]$v }; if ($sx -gt 0) { $ry = $sy / $sx }
      $Ie = [double]$G.espectro.Ie
      $SFc = @{ 'SD-X' = $grav * [double]$G.espectro.escalaX; 'SD-Y' = $grav * [double]$G.espectro.escalaY * $ry; 'Deriva-X' = $grav * [double]$G.espectro.Cdx / $Ie; 'Deriva-Y' = $grav * [double]$G.espectro.Cdy / $Ie * $ry }
      $FNc = @{ 'SD-X' = $nF; 'Deriva-X' = $nF; 'SD-Y' = $nF; 'Deriva-Y' = $nF }
      foreach ($c in $RSC.Keys) { if (-not (EscribirRS $c $RSC[$c] $SFc[$c] $FNc[$c])) { Aviso ('No se pudo actualizar el factor de ' + $c) } }
      & $Paso ('Casos espectrales: SD con g, Deriva con g·Cd/Ie (Cd X ' + $G.espectro.Cdx + ', Y ' + $G.espectro.Cdy + ', Ie ' + $Ie + ')' + $(if ($ry -ne 1) { ' · Y × ' + [math]::Round($ry, 3) + ' por R distinto' } else { '' }))
    } catch { Aviso ('Sismo: ' + $_.Exception.Message) }

    # coeficiente estático esperado (el modelo conserva su definición de SEX/SEY; se compara y, si se puede, se actualiza)
    $Cmod = @{}
    function SetStatic($Cx, $kx, $Cy, $ky) {
      $want = @{ SEX = @($Cx, $kx); SEY = @($Cy, $ky) }
      try {
        $ok = TblEdit 'Load Pattern Definitions - Auto Seismic - User Coefficient' { param($ix, $d, $b) $nm = $d[$b + $ix['Name']]; if ($want.ContainsKey($nm)) { if ($ix.ContainsKey('C')) { $d[$b + $ix['C']] = (& $fmt $want[$nm][0]) }; if ($ix.ContainsKey('K')) { $d[$b + $ix['K']] = (& $fmt $want[$nm][1]) } } }
      } catch {}
      try {
        $fk = @(); $ver = 0; [string[]]$fi = @(); $n = 0; [string[]]$d = @()
        if ($m.DatabaseTables.GetTableForDisplayArray('Load Pattern Definitions - Auto Seismic - User Coefficient', [ref]$fk, '', [ref]$ver, [ref]$fi, [ref]$n, [ref]$d) -eq 0 -and $n -gt 0) {
          $nf = $fi.Count; $ic = [array]::IndexOf($fi, 'C'); $in = [array]::IndexOf($fi, 'Name')
          for ($i = 0; $i -lt $n; $i++) { $Cmod[$d[$i * $nf + $in]] = (& $num $d[$i * $nf + $ic]) }
        }
      } catch {}
      foreach ($p in @('SEX', 'SEY')) { $cw = $want[$p][0]; if ($Cmod.ContainsKey($p) -and $Cmod[$p] -gt 0 -and [math]::Abs($Cmod[$p] - $cw) / $cw -gt 0.02) { Aviso ($p + ': el modelo usa C = ' + [math]::Round($Cmod[$p], 4) + '; según el paso Sismo corresponde C = ' + [math]::Round($cw, 4) + '. El cortante estático se corrige con esa relación.') } }
    }
    SetStatic ([double]$G.estatico.Cx) ([double]$G.estatico.kx) ([double]$G.estatico.Cy) ([double]$G.estatico.ky)

    Chk ($m.File.Save($destino)) 'guardar versión'
    & $Paso ('Guardado: ' + (Split-Path $destino -Leaf))

    # 14. análisis, ajuste del estático con los periodos y escala del dinámico
    function Interp($sp, $Tp) { $tt = @($sp.T); $vv = @($sp.Sa); for ($i = 1; $i -lt $tt.Count; $i++) { if ($Tp -le [double]$tt[$i]) { $a = [double]$tt[$i - 1]; $bb = [double]$tt[$i]; return [double]$vv[$i - 1] + ([double]$vv[$i] - [double]$vv[$i - 1]) * ($Tp - $a) / ($bb - $a) } }; return [double]$vv[$vv.Count - 1] }
    function Kexp($T) { if ($T -le 0.5) { return 1.0 }; if ($T -ge 2.5) { return 2.0 }; return 1 + ($T - 0.5) / 2 }
    function Run($lbl) { & $Paso ('Analizando (' + $lbl + ')…'); [void]$m.Analyze.SetRunCaseFlag('', $true, $true); Chk ($m.Analyze.RunAnalysis()) 'análisis' }
    function SelAll() { $nn = 0; [string[]]$cs = @(); [void]$m.LoadCases.GetNameList([ref]$nn, [ref]$cs, [System.Enum]::ToObject([ETABSv1.eLoadCaseType], 0)); [void]$m.DatabaseTables.SetLoadCasesSelectedForDisplay([ref]$cs); $nn = 0; [string[]]$cb = @(); [void]$m.RespCombo.GetNameList([ref]$nn, [ref]$cb); [void]$m.DatabaseTables.SetLoadCombinationsSelectedForDisplay([ref]$cb) }
    if ($G.opciones.analizar) {
      try {
        # modos: se aumentan solos hasta que la masa acumulada llegue al 90 % en X e Y
        $mcN = 'Modal'; $nmo = 0; $nmi = 0; $isR = $true
        if ($m.LoadCases.ModalRitz.GetNumberModes($mcN, [ref]$nmo, [ref]$nmi) -ne 0) { $isR = $false; [void]$m.LoadCases.ModalEigen.GetNumberModes($mcN, [ref]$nmo, [ref]$nmi) }
        function SetModos($n) { if ($isR) { [void]$m.LoadCases.ModalRitz.SetNumberModes($mcN, [int]$n, 1) } else { [void]$m.LoadCases.ModalEigen.SetNumberModes($mcN, [int]$n, 1) } }
        if ($nmo -lt [int]$G.modos) { $nmo = [int]$G.modos; SetModos $nmo }
        Run 'modos'
        [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C); SelAll
        $mp = TblRead 'Modal Participating Mass Ratios'
        $itm = 0; $sxm = 0.0; $sym = 0.0
        while ($true) {
          if ($mp.Count -gt 0) { $lr = $mp[$mp.Count - 1]; $sxm = & $num $lr['SumUX']; $sym = & $num $lr['SumUY'] }
          if (($sxm -ge 0.9 -and $sym -ge 0.9) -or $itm -ge 4 -or $nmo -ge 150 -or $mp.Count -eq 0) { break }
          $nmo = [math]::Min(150, [int][math]::Ceiling($nmo * 1.6) + 3); [void]$m.SetModelIsLocked($false); SetModos $nmo
          & $Paso ('Masa modal ΣUX ' + [math]::Round($sxm * 100, 1) + ' %, ΣUY ' + [math]::Round($sym * 100, 1) + ' %: se aumentan los modos a ' + $nmo)
          Run ('modos, ' + $nmo); [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C); SelAll; $mp = TblRead 'Modal Participating Mass Ratios'; $itm++
        }
        $out.config.modal = [ordered]@{ modos = $nmo; sumUX = $sxm; sumUY = $sym; aumentos = $itm; tipo = $(if ($isR) { 'Ritz' } else { 'Eigen' }) }
        if ($sxm -lt 0.9 -or $sym -lt 0.9) { Aviso ('Con ' + $nmo + ' modos la masa modal no llega al 90 % (X ' + [math]::Round($sxm * 100, 1) + ' %, Y ' + [math]::Round($sym * 100, 1) + ' %)') } else { & $Paso ('Masa modal con ' + $nmo + ' modos: ΣUX ' + [math]::Round($sxm * 100, 1) + ' %, ΣUY ' + [math]::Round($sym * 100, 1) + ' %') }
        $Tx = 0; $Ty = 0; $bx = -1; $by = -1
        foreach ($r in $mp) { $ux = & $num $r['UX']; $uy = & $num $r['UY']; $pe = & $num $r['Period']; if ($ux -gt $bx) { $bx = $ux; $Tx = $pe }; if ($uy -gt $by) { $by = $uy; $Ty = $pe } }
        $Ta = [double]$G.estatico.Ta; $Cu = [double]$G.estatico.Cu
        $TxU = if ($Ta -gt 0) { [math]::Min($Tx, $Cu * $Ta) } else { $Tx }; $TyU = if ($Ta -gt 0) { [math]::Min($Ty, $Cu * $Ta) } else { $Ty }
        $Cx = [math]::Max((Interp $G.espectro.X $TxU), [double]$G.estatico.Cmin); $Cy = [math]::Max((Interp $G.espectro.Y $TyU), [double]$G.estatico.Cmin)
        $out.config.estatico = [ordered]@{ Tx = $Tx; Ty = $Ty; TxUsado = $TxU; TyUsado = $TyU; Cx = $Cx; Cy = $Cy; kx = (Kexp $TxU); ky = (Kexp $TyU) }
        [void]$m.SetModelIsLocked($false); SetStatic $Cx (Kexp $TxU) $Cy (Kexp $TyU)
        & $Paso ('Estático: Tx = ' + [math]::Round($Tx, 3) + ' s, Ty = ' + [math]::Round($Ty, 3) + ' s · Cs X = ' + [math]::Round($Cx, 4) + ', Cs Y = ' + [math]::Round($Cy, 4))
        Run 'completo'
        [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C); SelAll
        $br = TblRead 'Base Reactions'; $VB = @{}
        foreach ($r in $br) { $c = [string]$r['Output Case']; if (@('SEX', 'SEY', 'SD-X', 'SD-Y') -contains $c) { $fx = [math]::Abs((& $num $r['FX'])); $fy = [math]::Abs((& $num $r['FY'])); $val = if ($c -match 'X') { $fx } else { $fy }; if (-not $VB.ContainsKey($c) -or $val -gt $VB[$c]) { $VB[$c] = $val } } }
        # cortante estático de la norma: V = Cs·W con W = masa sísmica del modelo × g (no depende de cómo esté definido SEX/SEY en el modelo)
        $Wt = 0.0; try { foreach ($r in (TblRead 'Centers Of Mass And Rigidity')) { $mv = & $num $r['MassX']; if ($mv) { $Wt += $mv } } } catch {}; $Wt = $Wt * 9.80665
        foreach ($p in @('SEX', 'SEY')) { $cw = if ($p -eq 'SEX') { $Cx } else { $Cy }; $VB[$p + '_modelo'] = $VB[$p]; if ($Wt -gt 0) { $VB[$p] = $cw * $Wt } }
        & $Paso ('Peso sísmico W = ' + [math]::Round($Wt, 0) + ' kN · Vs = Cs·W: X ' + [math]::Round($VB['SEX'], 0) + ' kN, Y ' + [math]::Round($VB['SEY'], 0) + ' kN (SEX/SEY del modelo: ' + [math]::Round([double]$VB['SEX_modelo'], 0) + ' / ' + [math]::Round([double]$VB['SEY_modelo'], 0) + ' kN)')
        $lim = [double]$G.espectro.minDin; $esc = [ordered]@{ X = [double]$G.espectro.escalaX; Y = [double]$G.espectro.escalaY }; $re = $false
        foreach ($dx in @('X', 'Y')) { $vs = $VB['SE' + $dx]; $vd = $VB['SD-' + $dx]; if ($vs -gt 0 -and $vd -gt 0 -and $vd -lt $lim * $vs) { $esc[$dx] = $esc[$dx] * $lim * $vs / $vd; $re = $true } }
        $out.config.cortante = [ordered]@{ W = $Wt; VsxModelo = $VB['SEX_modelo']; VsyModelo = $VB['SEY_modelo']; Vsx = $VB['SEX']; Vsy = $VB['SEY']; Vdx = $VB['SD-X']; Vdy = $VB['SD-Y']; lim = $lim; escalaX = $esc.X; escalaY = $esc.Y; reescalado = $re }
        if ($re) {
          [void]$m.SetModelIsLocked($false)
          foreach ($c in @('SD-X', 'SD-Y')) { if ($RSC.ContainsKey($c)) { $dd = $c.Substring(3); $k0 = if ($dd -eq 'X') { [double]$G.espectro.escalaX } else { [double]$G.espectro.escalaY }; [void](EscribirRS $c $RSC[$c] ($SFc[$c] * $esc[$dd] / $k0) $FNc[$c]) } }
          & $Paso ('Escala del dinámico ajustada: X × ' + [math]::Round($esc.X, 3) + ', Y × ' + [math]::Round($esc.Y, 3) + ' (mínimo ' + ($lim * 100) + ' % del estático)')
          Run 'con la escala ajustada'
        }
        # 15. resultados para el paso Cálculo
        [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C); SelAll
        $RES = [ordered]@{}
        foreach ($tb in @(@('modal', 'Modal Participating Mass Ratios'), @('base', 'Base Reactions'), @('derivas', 'Story Drifts'), @('maxavg', 'Diaphragm Max Over Avg Drifts'), @('cmcr', 'Centers Of Mass And Rigidity'), @('rigidez', 'Story Stiffness'), @('masas', 'Mass Summary by Story'), @('fuerzas', 'Story Forces'), @('pisos', 'Story Definitions'))) {
          try { $RES[$tb[0]] = TblRead $tb[1] } catch { Aviso ('Tabla ' + $tb[1] + ': ' + $_.Exception.Message) }
        }
        try { $RES.derivas = @($RES.derivas | Where-Object { @('Deriva-X', 'Deriva-Y') -contains [string]$_['Output Case'] }) } catch {}
        try { $RES.fuerzas = @($RES.fuerzas | Where-Object { (@('SEX', 'SEY', 'SD-X', 'SD-Y', 'Deriva-X', 'Deriva-Y') -contains [string]$_['Output Case']) -or ([string]$_['Output Case'] -match '(?i)serv') }) } catch {}
        try { $RES.rigidez = @($RES.rigidez | Where-Object { @('SEX', 'SEY', 'SD-X', 'SD-Y') -contains [string]$_['Output Case'] }) } catch {}
        # columnas: máxima compresión por columna con ENV-U
        try {
          $cf = TblRead 'Element Forces - Columns'; $mx = @{}
          $ult = @(NombresCombos | Where-Object { $_ -notmatch '(?i)serv' }); $out.config.combosColumnas = $ult
          foreach ($r in $cf) { if (-not ($ult -contains [string]$r['Output Case'])) { continue }; $u = [string]$r['Unique Name']; $p = & $num $r['P']; if (-not $mx.ContainsKey($u) -or $p -lt $mx[$u].P) { $mx[$u] = [ordered]@{ u = $u; col = [string]$r['Column']; story = [string]$r['Story']; P = $p } } }
          $sec = @{}; foreach ($r in (TblRead 'Frame Assignments - Section Properties')) { if ($r['Section Property']) { $sec[[string]$r['UniqueName']] = [string]$r['Section Property'] } }
          if (-not $sec.Count) { foreach ($r in (TblRead 'Frame Assignments - Section Properties')) { foreach ($k in $r.Keys) { if ($k -match 'Sect|Property') { $sec[[string]$r['UniqueName']] = [string]$r[$k]; break } } } }
          $dims = @{}; foreach ($r in (TblRead 'Frame Section Property Definitions - Concrete Rectangular')) { $h3 = if ($r['t3']) { $r['t3'] } else { $r['Depth'] }; $h2 = if ($r['t2']) { $r['t2'] } else { $r['Width'] }; $dims[[string]$r['Name']] = @((& $num $h3), (& $num $h2)) }
          foreach ($r in (TblRead 'Frame Section Property Definitions - Concrete Circle')) { $dd = & $num $(if ($r['t3']) { $r['t3'] } else { $r['Diameter'] }); $dims[[string]$r['Name']] = @($dd, $dd, 1) }
          $cl = New-Object System.Collections.ArrayList
          foreach ($k in $mx.Keys) { $oc = $mx[$k]; $s = $sec[$k]; if (-not $s) { $pr = ''; $sa = ''; [void]$m.FrameObj.GetSection($k, [ref]$pr, [ref]$sa); $s = $pr }; $oc.sec = $s; if ($s -and -not $dims.ContainsKey($s)) { $fnm = ''; $pm = ''; $t3 = 0.0; $t2 = 0.0; $col = 0; $nt = ''; $gd = ''; if ($m.PropFrame.GetRectangle($s, [ref]$fnm, [ref]$pm, [ref]$t3, [ref]$t2, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $dims[$s] = @($t3, $t2) } else { $dd = 0.0; if ($m.PropFrame.GetCircle($s, [ref]$fnm, [ref]$pm, [ref]$dd, [ref]$col, [ref]$nt, [ref]$gd) -eq 0) { $dims[$s] = @($dd, $dd, 1) } } }; if ($s -and $dims.ContainsKey($s)) { $oc.t3 = $dims[$s][0]; $oc.t2 = $dims[$s][1]; $oc.circ = ($dims[$s].Count -gt 2) }
            $p1 = ''; $p2 = ''; [void]$m.FrameObj.GetPoints($k, [ref]$p1, [ref]$p2); $xa = 0.0; $ya = 0.0; $za = 0.0; $xb = 0.0; $yb = 0.0; $zb = 0.0; [void]$m.PointObj.GetCoordCartesian($p1, [ref]$xa, [ref]$ya, [ref]$za, 'Global'); [void]$m.PointObj.GetCoordCartesian($p2, [ref]$xb, [ref]$yb, [ref]$zb, 'Global')
            $oc.L = [math]::Round([math]::Abs($zb - $za), 3); $oc.x = [math]::Round($xa, 3); $oc.y = [math]::Round($ya, 3); [void]$cl.Add($oc) }
          $RES.columnas = @($cl)
        } catch { Aviso ('Fuerzas en columnas: ' + $_.Exception.Message) }
        $out.res = $RES
        Chk ($m.File.Save($destino)) 'guardar con resultados'
        & $Paso 'Resultados leídos para el paso Cálculo'
      } catch { Aviso ('Análisis: ' + $_.Exception.Message); $out.ok = $false }
    }
    try { [void]$obj.ApplicationExit($false) } catch {}
    $out.avisos = @($avisos)
    Fin $out; Log 'Versión generada.'; exit 0
  }

  if (-not (Test-Path $Entrada)) { throw ('No existe el paquete: ' + $Entrada) }
  $P = Get-Content -Raw -Encoding UTF8 $Entrada | ConvertFrom-Json

  if ($Accion -eq 'crear') {
    $destino = $P.destino
    if (-not $destino) { throw 'El paquete no indica el archivo .EDB de destino.' }
    $dir = Split-Path $destino
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
    if (Test-Path $destino) {
      $resp = Join-Path $dir 'Respaldos UNIP'; if (-not (Test-Path $resp)) { New-Item -ItemType Directory -Path $resp | Out-Null }
      $copia = Join-Path $resp ((Split-Path $destino -Leaf) -replace '\.edb$', ('_' + (Get-Date -Format 'yyyy-MM-dd_HHmm') + '.EDB'))
      Copy-Item $destino $copia -Force; Log ('Respaldo del modelo anterior: ' + $copia)
    }
    Log 'Abriendo una ventana nueva de ETABS (no se tocan los modelos que tengas abiertos)…'
    $obj = $helper.CreateObject($etabsExe)
    [void]$obj.ApplicationStart()
    $m = $obj.SapModel
    Chk ($m.InitializeNewModel([ETABSv1.eUnits]::kN_m_C)) 'InitializeNewModel'
    Chk ($m.File.NewBlank()) 'NewBlank'
    [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C)

    # ---------- pisos ----------
    $niv = @($P.niveles | Sort-Object { [double]$_.cota })
    $base = [double]$niv[0].cota; $n = $niv.Count - 1
    [string[]]$sn = @(); [double[]]$sh = @(); [bool[]]$sm = @(); [string[]]$ss = @(); [bool[]]$sp = @(); [double[]]$sph = @(); [int[]]$sc = @()
    for ($i = 1; $i -le $n; $i++) { $sn += [string]$niv[$i].nombre; $sh += ([double]$niv[$i].cota - [double]$niv[$i - 1].cota); $sm += ($i -eq $n); $ss += 'None'; $sp += $false; $sph += 0.0; $sc += 0 }
    Chk ($m.Story.SetStories_2($base, $n, [ref]$sn, [ref]$sh, [ref]$sm, [ref]$ss, [ref]$sp, [ref]$sph, [ref]$sc)) 'SetStories_2'
    Log ("Pisos: $n sobre la base " + $niv[0].nombre + " ($base m)")

    # ---------- materiales ----------
    $H = $P.materiales[0]; $A = $P.materiales[1]
    Chk ($m.PropMaterial.SetMaterial($H.nombre, [ETABSv1.eMatType]::Concrete)) 'material hormigón'
    Chk ($m.PropMaterial.SetMPIsotropic($H.nombre, [double]$H.E * 1000, 0.2, 0.0000099, 0)) 'E hormigón'
    Chk ($m.PropMaterial.SetWeightAndMass($H.nombre, 1, [double]$H.gamma, 0)) 'peso del hormigón'
    Chk ($m.PropMaterial.SetOConcrete_1($H.nombre, [double]$H.fc * 1000, $false, 0, 1, 2, 0.0022, 0.0052, -0.1, 0, 0, 0)) 'f''c'
    Chk ($m.PropMaterial.SetMaterial($A.nombre, [ETABSv1.eMatType]::Rebar)) 'material acero'
    Chk ($m.PropMaterial.SetMPUniaxial($A.nombre, 200000000, 0.0000117, 0)) 'E acero'
    Chk ($m.PropMaterial.SetWeightAndMass($A.nombre, 1, 76.9729, 0)) 'peso del acero'
    Chk ($m.PropMaterial.SetORebar_1($A.nombre, [double]$A.fy * 1000, [double]$A.fy * 1250, [double]$A.fy * 1100, [double]$A.fy * 1375, 1, 1, 0.01, 0.09, -0.1, $false, 0)) 'fy'
    Log ('Materiales: ' + $H.nombre + ', ' + $A.nombre)

    # ---------- secciones ----------
    $nf = 0; $na = 0
    foreach ($s in $P.seccionesUsadas) {
      if ($s.t -eq 'col' -or $s.t -eq 'vig') {
        Chk ($m.PropFrame.SetRectangle($s.n, $H.nombre, [double]$s.h, [double]$s.b, -1, '', '')) ('sección ' + $s.n)
        if ($s.t -eq 'vig') { [void]$m.PropFrame.SetRebarBeam($s.n, $A.nombre, $A.nombre, 0.04, 0.04, 0, 0, 0, 0) }
        else { try { [void]$m.PropFrame.SetRebarColumn($s.n, $A.nombre, $A.nombre, 1, 1, 0.04, 0, 3, 3, '16', '10', 0.15, 2, 2, $true) } catch {} }
        $nf++
      } elseif ($s.t -eq 'los') {
        Chk ($m.PropArea.SetSlab($s.n, [ETABSv1.eSlabType]::Slab, [ETABSv1.eShellType]::ShellThin, $H.nombre, [double]$s.espesor, -1, '', '')) ('losa ' + $s.n); $na++
      } elseif ($s.t -eq 'mur') {
        Chk ($m.PropArea.SetWall($s.n, [ETABSv1.eWallPropType]::Specified, [ETABSv1.eShellType]::ShellThin, $H.nombre, [double]$s.h, -1, '', '')) ('muro ' + $s.n); $na++
      }
    }
    Log ("Secciones: $nf de barra y $na de área")

    # ---------- patrones ----------
    foreach ($d in @('Dead', 'Live')) { try { [void]$m.LoadPatterns.Delete($d) } catch {}; try { [void]$m.LoadCases.Delete($d) } catch {} }
    Chk ($m.LoadPatterns.Add('PP', [ETABSv1.eLoadPatternType]::Dead, 1, $true)) 'patrón PP'
    Chk ($m.LoadPatterns.Add('CM', [ETABSv1.eLoadPatternType]::SuperDead, 0, $true)) 'patrón CM'
    Chk ($m.LoadPatterns.Add('CV', [ETABSv1.eLoadPatternType]::Live, 0, $true)) 'patrón CV'
    Chk ($m.Diaphragm.SetDiaphragm('D1', $false)) 'diafragma'

    # ---------- barras ----------
    $N = @{}; foreach ($q in $P.nudos) { $N[[string]$q.id] = $q }
    $topes = @{}; foreach ($b in $P.barras) { if ($b.t -eq 'col') { $a = $N[[string]$b.n1]; $c = $N[[string]$b.n2]; $hi = if ([double]$a.z -ge [double]$c.z) { $a } else { $c }; $topes[('{0:F3},{1:F3},{2:F3}' -f $hi.x, $hi.y, $hi.z)] = 1 } }
    $nb = 0; $nap = 0
    foreach ($b in $P.barras) {
      $a = $N[[string]$b.n1]; $c = $N[[string]$b.n2]; if (-not $a -or -not $c) { continue }
      if ($b.t -eq 'col' -and [double]$a.z -gt [double]$c.z) { $t = $a; $a = $c; $c = $t }
      $nm = ''
      $r = $m.FrameObj.AddByCoord([double]$a.x, [double]$a.y, [double]$a.z, [double]$c.x, [double]$c.y, [double]$c.z, [ref]$nm, [string]$b.sec, [string]$b.id, 'Global')
      if ($r -ne 0) { Aviso ('No se creó la barra ' + $b.id); continue }
      $nb++
      if ($b.t -eq 'col') {
        $k = ('{0:F3},{1:F3},{2:F3}' -f $a.x, $a.y, $a.z)
        if (-not $topes.ContainsKey($k)) {
          $p1 = ''; $p2 = ''; [void]$m.FrameObj.GetPoints($nm, [ref]$p1, [ref]$p2)
          [bool[]]$res = @($true, $true, $true, $true, $true, $true); [void]$m.PointObj.SetRestraint($p1, [ref]$res, [ETABSv1.eItemType]::Objects); $nap++
        }
      }
    }
    Log ("Barras: $nb · apoyos empotrados: $nap")

    # ---------- áreas y cargas ----------
    $cg = @{}; foreach ($x in $P.cargas) { $cg[[string]$x.nivel] = $x }
    $corr = @{}; if ($P.correccionPP) { foreach ($k in $P.correccionPP.PSObject.Properties) { $corr[$k.Name] = [double]$k.Value } }
    $nl = 0; $nw = 0
    foreach ($ar in $P.areas) {
      $pts = @($ar.ns | ForEach-Object { $N[[string]$_] }); if ($pts -contains $null) { continue }
      [double[]]$X = @($pts | ForEach-Object { [double]$_.x }); [double[]]$Y = @($pts | ForEach-Object { [double]$_.y }); [double[]]$Z = @($pts | ForEach-Object { [double]$_.z })
      $nm = ''
      $r = $m.AreaObj.AddByCoord($pts.Count, [ref]$X, [ref]$Y, [ref]$Z, [ref]$nm, [string]$ar.sec, [string]$ar.id, 'Global')
      if ($r -ne 0) { Aviso ('No se creó el área ' + $ar.id); continue }
      if ($ar.t -eq 'muro') { $nw++; continue }
      $nl++
      [void]$m.AreaObj.SetDiaphragm($nm, 'D1', [ETABSv1.eItemType]::Objects)
      $c2 = $cg[[string]$ar.niv]
      if ($null -ne $ar.CM) { $c2 = [pscustomobject]@{ CM = [double]$ar.CM; CV = [double]$ar.CV } }
      if ($c2) {
        [void]$m.AreaObj.SetLoadUniform($nm, 'CM', [double]$c2.CM, 10, $true, 'Global', [ETABSv1.eItemType]::Objects)
        [void]$m.AreaObj.SetLoadUniform($nm, 'CV', [double]$c2.CV, 10, $true, 'Global', [ETABSv1.eItemType]::Objects)
      }
      if ($corr.ContainsKey([string]$ar.sec) -and [math]::Abs($corr[[string]$ar.sec]) -gt 0.005) { [void]$m.AreaObj.SetLoadUniform($nm, 'PP', $corr[[string]$ar.sec], 10, $true, 'Global', [ETABSv1.eItemType]::Objects) }
    }
    Log ("Losas: $nl (con diafragma rígido D1 y cargas CM/CV) · muros: $nw")

    # ---------- espectros y casos ----------
    foreach ($d in @('X', 'Y')) {
      $e = $P.espectro.$d
      [double[]]$T = @($e.pts | ForEach-Object { [double]$_[0] }); [double[]]$V = @($e.pts | ForEach-Object { [double]$_[1] })
      Chk ($m.Func.FuncRS.SetUser($e.nombre, $T.Count, [ref]$T, [ref]$V, 0.05)) ('espectro ' + $d)
    }
    $modos = [int]($P.casos | Where-Object { $_.tipo -eq 'Modal' } | Select-Object -First 1).modos
    try { [void]$m.LoadCases.ModalEigen.SetCase('Modal') } catch {}
    Chk ($m.LoadCases.ModalEigen.SetNumberModes('Modal', $modos, 1)) 'modos'
    foreach ($cs in @(@('SD-X', 'U1', $P.espectro.X.nombre), @('SD-Y', 'U2', $P.espectro.Y.nombre))) {
      Chk ($m.LoadCases.ResponseSpectrum.SetCase($cs[0])) ('caso ' + $cs[0])
      [string[]]$ln = @($cs[1]); [string[]]$fn = @($cs[2]); [double[]]$sf = @(9.80665); [string[]]$cs2 = @('Global'); [double[]]$an = @(0.0)
      Chk ($m.LoadCases.ResponseSpectrum.SetLoads($cs[0], 1, [ref]$ln, [ref]$fn, [ref]$sf, [ref]$cs2, [ref]$an)) ('cargas ' + $cs[0])
      Chk ($m.LoadCases.ResponseSpectrum.SetModalCase($cs[0], 'Modal')) ('modal de ' + $cs[0])
      Chk ($m.LoadCases.ResponseSpectrum.SetEccentricity($cs[0], 0.05)) ('excentricidad ' + $cs[0])
    }
    Log 'Espectros NBDS-2023 X/Y, caso modal y casos SD-X / SD-Y'

    # ---------- masa sísmica ----------
    [string[]]$mp = @('CM', 'CV'); [double[]]$mf = @(1.0, [double]$P.masa.CV)
    Chk ($m.SourceMass.SetMassSource('MsSrc1', $true, $true, $true, $true, 2, [ref]$mp, [ref]$mf)) 'fuente de masa'
    Log ('Masa: peso propio + CM + ' + ([double]$P.masa.CV * 100) + ' % CV')

    # ---------- combinaciones ----------
    foreach ($cb in $P.combinaciones) {
      Chk ($m.RespCombo.Add($cb.n, 0)) ('combinación ' + $cb.n)
      foreach ($f in $cb.f) { $ct = [ETABSv1.eCNameType]::LoadCase; Chk ($m.RespCombo.SetCaseList($cb.n, [ref]$ct, [string]$f[0], [double]$f[1])) ($cb.n + ' · ' + $f[0]) }
    }
    Log ('Combinaciones: ' + @($P.combinaciones).Count)

    [void]$m.View.RefreshView(0, $false)
    Chk ($m.File.Save($destino)) 'guardar'
    Log ('Modelo guardado: ' + $destino)
    Fin @{ ok = $true; archivo = $destino; pisos = $n; barras = $nb; apoyos = $nap; losas = $nl; muros = $nw; avisos = @($avisos) }
    exit 0
  }

  if ($Accion -eq 'elem') {
    # esfuerzos para el diseño de vigas, columnas y muros de una versión analizada + diseño de ETABS (ACI 318-19) como verificación
    if (-not (Test-Path -LiteralPath $Entrada)) { throw ('No existe el paquete: ' + $Entrada) }
    $G = Get-Content -LiteralPath $Entrada -Raw -Encoding UTF8 | ConvertFrom-Json
    $arch = [string]$G.archivo
    if (-not (Test-Path -LiteralPath $arch)) { throw ('No existe el modelo: ' + $arch) }
    $out = [ordered]@{ ok = $true; archivo = $arch; pasos = @(); avisos = @(); vigas = @(); cols = @(); muros = $null; piersAuto = 0; combos = @(); disenoEtabs = $false }
    $Paso = { param($t) Log $t; $out.pasos += $t }
    & $Paso ('Abriendo ' + (Split-Path $arch -Leaf) + ' en segundo plano…')
    $obj = $helper.CreateObject($etabsExe); [void]$obj.ApplicationStart(); try { [void]$obj.Hide() } catch {}
    $m = $obj.SapModel
    if ($m.File.OpenFile($arch) -ne 0) { throw 'ETABS no pudo abrir el modelo.' }
    [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C)
    $R3 = { param($v) [math]::Round([double]$v, 3) }
    # 1. muros: paneles con sección Wall y etiquetas pier automáticas (solo en esta versión generada por UNIP)
    $wp = @{}; $nn = 0; [string[]]$pn = @(); [void]$m.PropArea.GetNameList([ref]$nn, [ref]$pn, 0)
    foreach ($q in $pn) { $wt = [ETABSv1.eWallPropType]::Specified; $st = [ETABSv1.eShellType]::ShellThin; $mt = ''; $th = 0.0; $cl = 0; $nt = ''; $gd = ''; if ($m.PropArea.GetWall($q, [ref]$wt, [ref]$st, [ref]$mt, [ref]$th, [ref]$cl, [ref]$nt, [ref]$gd) -eq 0) { $wp[$q] = $th } }
    $pan = New-Object System.Collections.ArrayList; $na = 0; [string[]]$an = @(); [void]$m.AreaObj.GetNameList([ref]$na, [ref]$an)
    foreach ($a in $an) { $pr = ''; [void]$m.AreaObj.GetProperty($a, [ref]$pr); if (-not $wp.ContainsKey($pr)) { continue }
      $np = 0; [string[]]$pp = @(); [void]$m.AreaObj.GetPoints($a, [ref]$np, [ref]$pp); $P = @(); foreach ($q in $pp) { $x = 0.0; $y = 0.0; $z = 0.0; [void]$m.PointObj.GetCoordCartesian($q, [ref]$x, [ref]$y, [ref]$z, 'Global'); $P += , @($x, $y, $z) }
      $best = 0; $pa = $P[0]; $pb = $P[0]; foreach ($u in $P) { foreach ($v in $P) { $d = [math]::Sqrt([math]::Pow($u[0] - $v[0], 2) + [math]::Pow($u[1] - $v[1], 2)); if ($d -gt $best) { $best = $d; $pa = $u; $pb = $v } } }
      if ($best -lt 0.05) { continue }
      $th = [math]::Atan2($pb[1] - $pa[1], $pb[0] - $pa[0]); if ($th -lt 0) { $th += [math]::PI }; if ($th -ge [math]::PI - 0.0001) { $th -= [math]::PI }
      $s = [math]::Sin($th); $c = [math]::Cos($th); $off = - $s * $pa[0] + $c * $pa[1]; $ta = $c * $pa[0] + $s * $pa[1]; $tb = $c * $pb[0] + $s * $pb[1]
      $pier = ''; [void]$m.AreaObj.GetPier($a, [ref]$pier)
      [void]$pan.Add([ordered]@{ n = $a; pa = $pa; pb = $pb; th = $wp[$pr]; key = ([string][math]::Round($th * 180 / [math]::PI) + '|' + [string][math]::Round($off / 0.05)); t0 = [math]::Min($ta, $tb); t1 = [math]::Max($ta, $tb); pier = $pier; z0 = ($P | ForEach-Object { $_[2] } | Measure-Object -Minimum).Minimum; z1 = ($P | ForEach-Object { $_[2] } | Measure-Object -Maximum).Maximum }) }
    # muros unidos (comparten un extremo en planta, p. ej. el núcleo del ascensor) y muros alineados de pisos sucesivos forman UN solo pier (grupo)
    $re = @($pan | Where-Object { -not $_.pier -or $_.pier -eq 'None' -or ([string]$_.pier).StartsWith('UW') })
    if ($re.Count) {
      $N = $pan.Count; $par = 0..($N - 1); $fd = { param($i) while ($par[$i] -ne $i) { $par[$i] = $par[$par[$i]]; $i = $par[$i] }; $i }
      for ($i = 0; $i -lt $N; $i++) { for ($j = $i + 1; $j -lt $N; $j++) { $a = $pan[$i]; $b = $pan[$j]; $zt = ($a.z0 -le $b.z1 + 0.05) -and ($b.z0 -le $a.z1 + 0.05); if (-not $zt) { continue }
        $same = ($a.key -eq $b.key) -and ($a.t0 -le $b.t1 + 0.05) -and ($b.t0 -le $a.t1 + 0.05)
        $touch = $false; foreach ($p in @($a.pa, $a.pb)) { foreach ($q in @($b.pa, $b.pb)) { if ([math]::Abs($p[0] - $q[0]) -lt 0.06 -and [math]::Abs($p[1] - $q[1]) -lt 0.06) { $touch = $true } } }
        if ($same -or $touch) { $ri = & $fd $i; $rj = & $fd $j; if ($ri -ne $rj) { $par[$ri] = $rj } } } }
      $comp = @{}; for ($i = 0; $i -lt $N; $i++) { $r = & $fd $i; if (-not $comp.ContainsKey($r)) { $comp[$r] = New-Object System.Collections.ArrayList }; [void]$comp[$r].Add($pan[$i]) }
      if ($m.GetModelIsLocked()) { [void]$m.SetModelIsLocked($false) }; $lab = 0; $asig = 0
      foreach ($k in $comp.Keys) { $G2 = $comp[$k]; $ex = @($G2 | Where-Object { $_.pier -and $_.pier -ne 'None' -and -not ([string]$_.pier).StartsWith('UW') } | Select-Object -First 1)
        if ($ex.Count) { $nm = [string]$ex[0].pier } else { $lab++; $nm = 'UW' + $lab; [void]$m.PierLabel.SetPier($nm) }
        foreach ($q in $G2) { if (-not $q.pier -or $q.pier -eq 'None' -or ([string]$q.pier).StartsWith('UW')) { if ($m.AreaObj.SetPier($q.n, $nm, [ETABSv1.eItemType]::Objects) -eq 0) { $q.pier = $nm; $asig++ } } } }
      $out.piersAuto = $asig; & $Paso ('Etiquetas pier asignadas por UNIP a ' + $asig + ' paneles de muro (secciones Wall): ' + $lab + ' muros o grupos de muros unidos')
      [void]$m.File.Save($arch); & $Paso 'Versión guardada con las etiquetas; se vuelve a analizar…'
    }
    $out.murosGeo = @($pan | ForEach-Object { [ordered]@{ pier = [string]$_.pier; n = $_.n; x1 = [math]::Round($_.pa[0], 3); y1 = [math]::Round($_.pa[1], 3); x2 = [math]::Round($_.pb[0], 3); y2 = [math]::Round($_.pb[1], 3); z0 = [math]::Round($_.z0, 3); z1 = [math]::Round($_.z1, 3); t = [math]::Round($_.th, 3) } })
    if (-not $m.GetModelIsLocked()) { [void]$m.Analyze.SetRunCaseFlag('', $true, $true); Chk ($m.Analyze.RunAnalysis()) 'análisis'; [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C) }
    # 2. combinaciones últimas
    $nn = 0; [string[]]$cb = @(); [void]$m.RespCombo.GetNameList([ref]$nn, [ref]$cb)
    $ult = @($cb | Where-Object { $_ -notmatch '(?i)serv|slb|losa|deriva|env' }); if (-not $ult.Count) { $ult = @($cb) }; $out.combos = $ult
    [void]$m.Results.Setup.DeselectAllCasesAndCombosForOutput(); foreach ($c in $ult) { [void]$m.Results.Setup.SetComboSelectedForOutput($c, $true) }
    try { [void]$m.Results.Setup.SetOptionMultiValuedCombo(1) } catch {}
    # 3. barras: vigas (envolvente por estación) y columnas (fuerzas en los extremos por combinación)
    $nf = 0; [string[]]$fn = @(); [void]$m.FrameObj.GetNameList([ref]$nf, [ref]$fn)
    $vg = New-Object System.Collections.ArrayList; $co = New-Object System.Collections.ArrayList; $dims = @{}
    foreach ($f in $fn) {
      $or = [ETABSv1.eFrameDesignOrientation]::Other; [void]$m.FrameObj.GetDesignOrientation($f, [ref]$or); $os = [string]$or; if ($os -ne 'Beam' -and $os -ne 'Column') { continue }
      $sp = ''; $sa = ''; [void]$m.FrameObj.GetSection($f, [ref]$sp, [ref]$sa); if (-not $dims.ContainsKey($sp)) { $fnm = ''; $mt = ''; $t3 = 0.0; $t2 = 0.0; $cl = 0; $nt = ''; $gd = ''; if ($m.PropFrame.GetRectangle($sp, [ref]$fnm, [ref]$mt, [ref]$t3, [ref]$t2, [ref]$cl, [ref]$nt, [ref]$gd) -eq 0) { $dims[$sp] = @($t3, $t2, 0) } else { $dd = 0.0; if ($m.PropFrame.GetCircle($sp, [ref]$fnm, [ref]$mt, [ref]$dd, [ref]$cl, [ref]$nt, [ref]$gd) -eq 0) { $dims[$sp] = @($dd, $dd, 1) } else { $dims[$sp] = @(0, 0, 0) } } }
      $dm = $dims[$sp]; if ($dm[0] -le 0) { continue }
      $lb = ''; $sto = ''; [void]$m.FrameObj.GetLabelFromName($f, [ref]$lb, [ref]$sto)
      $p1 = ''; $p2 = ''; [void]$m.FrameObj.GetPoints($f, [ref]$p1, [ref]$p2); $xa = 0.0; $ya = 0.0; $za = 0.0; $xb = 0.0; $yb = 0.0; $zb = 0.0; [void]$m.PointObj.GetCoordCartesian($p1, [ref]$xa, [ref]$ya, [ref]$za, 'Global'); [void]$m.PointObj.GetCoordCartesian($p2, [ref]$xb, [ref]$yb, [ref]$zb, 'Global')
      $nr = 0; [string[]]$ob = @(); [double[]]$os2 = @(); [string[]]$el = @(); [double[]]$es = @(); [string[]]$lc = @(); [string[]]$sty = @(); [double[]]$sn = @(); [double[]]$P = @(); [double[]]$V2 = @(); [double[]]$V3 = @(); [double[]]$T = @(); [double[]]$M2 = @(); [double[]]$M3 = @()
      if ($m.Results.FrameForce($f, [ETABSv1.eItemTypeElm]::ObjectElm, [ref]$nr, [ref]$ob, [ref]$os2, [ref]$el, [ref]$es, [ref]$lc, [ref]$sty, [ref]$sn, [ref]$P, [ref]$V2, [ref]$V3, [ref]$T, [ref]$M2, [ref]$M3) -ne 0 -or $nr -le 0) { continue }
      $base = [ordered]@{ u = $f; lab = $lb; story = $sto; sec = $sp; t3 = (& $R3 $dm[0]); t2 = (& $R3 $dm[1]); circ = [bool]$dm[2]; x1 = (& $R3 $xa); y1 = (& $R3 $ya); z1 = (& $R3 $za); x2 = (& $R3 $xb); y2 = (& $R3 $yb); z2 = (& $R3 $zb) }
      if ($os -eq 'Beam') {
        $S = @{}; for ($i = 0; $i -lt $nr; $i++) { $k = [math]::Round($os2[$i], 3); if (-not $S.ContainsKey($k)) { $S[$k] = @(-1e9, 1e9, -1e9, 1e9, 0.0) }; $e = $S[$k]; $e[0] = [math]::Max($e[0], $M3[$i]); $e[1] = [math]::Min($e[1], $M3[$i]); $e[2] = [math]::Max($e[2], $V2[$i]); $e[3] = [math]::Min($e[3], $V2[$i]); $e[4] = [math]::Max($e[4], [math]::Abs($T[$i])) }
        $ks = @($S.Keys | Sort-Object); $base.s = @($ks); $base.mp = @($ks | ForEach-Object { [math]::Round($S[$_][0], 2) }); $base.mn = @($ks | ForEach-Object { [math]::Round($S[$_][1], 2) }); $base.vp = @($ks | ForEach-Object { [math]::Round($S[$_][2], 2) }); $base.vn = @($ks | ForEach-Object { [math]::Round($S[$_][3], 2) }); $base.t = [math]::Round((@($ks | ForEach-Object { $S[$_][4] }) | Measure-Object -Maximum).Maximum, 2)
        [void]$vg.Add($base)
      } else {
        $ang = 0.0; $adv = $false; [void]$m.FrameObj.GetLocalAxes($f, [ref]$ang, [ref]$adv); $base.ang = $ang
        $s0 = ($os2 | Measure-Object -Minimum).Minimum; $s1 = ($os2 | Measure-Object -Maximum).Maximum; $rows = New-Object System.Collections.ArrayList
        for ($i = 0; $i -lt $nr; $i++) { if ([math]::Abs($os2[$i] - $s0) -lt 0.001 -or [math]::Abs($os2[$i] - $s1) -lt 0.001) { [void]$rows.Add(@([string]$lc[$i], $(if ([math]::Abs($os2[$i] - $s0) -lt 0.001) { 'B' } else { 'T' }), [math]::Round($P[$i], 1), [math]::Round($V2[$i], 1), [math]::Round($V3[$i], 1), [math]::Round($M2[$i], 2), [math]::Round($M3[$i], 2))) } }
        $base.f = @($rows); [void]$co.Add($base)
      }
    }
    $out.vigas = @($vg); $out.cols = @($co); & $Paso ('Esfuerzos: ' + $vg.Count + ' vigas y ' + $co.Count + ' tramos de columna con ' + $ult.Count + ' combinaciones')
    # 4. muros (pier)
    try {
      $np = 0; [string[]]$pl = @(); [void]$m.PierLabel.GetNameList([ref]$np, [ref]$pl)
      $pz = New-Object System.Collections.ArrayList
      foreach ($q in $pl) {
        $ns = 0; [string[]]$sN = @(); [double[]]$ang = @(); [int[]]$na = @(); [int[]]$nl = @(); [double[]]$wb = @(); [double[]]$tb = @(); [double[]]$wt = @(); [double[]]$tt = @(); [string[]]$mp = @(); [double[]]$cbx = @(); [double[]]$cby = @(); [double[]]$cbz = @(); [double[]]$ctx = @(); [double[]]$cty = @(); [double[]]$ctz = @()
        if ($m.PierLabel.GetSectionProperties($q, [ref]$ns, [ref]$sN, [ref]$ang, [ref]$na, [ref]$nl, [ref]$wb, [ref]$tb, [ref]$wt, [ref]$tt, [ref]$mp, [ref]$cbx, [ref]$cby, [ref]$cbz, [ref]$ctx, [ref]$cty, [ref]$ctz) -ne 0) { continue }
        for ($i = 0; $i -lt $ns; $i++) { if ($na[$i] -lt 1) { continue }; [void]$pz.Add([ordered]@{ pier = $q; story = [string]$sN[$i]; ang = [math]::Round($ang[$i], 1); L = [math]::Round($wb[$i], 3); t = [math]::Round($tb[$i], 3); mat = [string]$mp[$i]; x = [math]::Round($cbx[$i], 3); y = [math]::Round($cby[$i], 3); z = [math]::Round($cbz[$i], 3); zt = [math]::Round($ctz[$i], 3) }) }
      }
      $ff = New-Object System.Collections.ArrayList
      if ($pz.Count) { $nr = 0; [string[]]$st = @(); [string[]]$pr = @(); [string[]]$lc = @(); [string[]]$lo = @(); [double[]]$P = @(); [double[]]$V2 = @(); [double[]]$V3 = @(); [double[]]$T = @(); [double[]]$M2 = @(); [double[]]$M3 = @()
        Chk ($m.Results.PierForce([ref]$nr, [ref]$st, [ref]$pr, [ref]$lc, [ref]$lo, [ref]$P, [ref]$V2, [ref]$V3, [ref]$T, [ref]$M2, [ref]$M3)) 'fuerzas en muros'
        for ($i = 0; $i -lt $nr; $i++) { [void]$ff.Add(@([string]$st[$i], [string]$pr[$i], [string]$lc[$i], [string]$lo[$i], [math]::Round($P[$i], 1), [math]::Round($V2[$i], 1), [math]::Round($M3[$i], 1), [math]::Round($V3[$i], 1), [math]::Round($M2[$i], 1))) } }
      $out.muros = [ordered]@{ sec = @($pz); f = @($ff) }; & $Paso ('Muros: ' + $pl.Count + ' piers, ' + $ff.Count + ' fuerzas')
    } catch { Aviso ('Muros: ' + $_.Exception.Message) }
    # 5. diseño de ETABS con ACI 318-19 como verificación independiente
    try {
      [void]$m.DesignConcrete.SetCode('ACI 318-19'); Chk ($m.DesignConcrete.StartDesign()) 'diseño de hormigón de ETABS'
      foreach ($b in $out.vigas) { $ni = 0; [string[]]$fr = @(); [double[]]$lo = @(); [string[]]$tc = @(); [double[]]$ta = @(); [string[]]$bc = @(); [double[]]$ba = @(); [string[]]$vc = @(); [double[]]$va = @(); [string[]]$tlc = @(); [double[]]$tla = @(); [string[]]$ttc = @(); [double[]]$tta = @(); [string[]]$er = @(); [string[]]$wa = @()
        if ($m.DesignConcrete.GetSummaryResultsBeam($b.u, [ref]$ni, [ref]$fr, [ref]$lo, [ref]$tc, [ref]$ta, [ref]$bc, [ref]$ba, [ref]$vc, [ref]$va, [ref]$tlc, [ref]$tla, [ref]$ttc, [ref]$tta, [ref]$er, [ref]$wa, [ETABSv1.eItemType]::Objects) -eq 0 -and $ni -gt 0) {
          $b.et = [ordered]@{ loc = @($lo | ForEach-Object { [math]::Round($_, 3) }); top = @($ta | ForEach-Object { [math]::Round($_ * 1e6, 0) }); bot = @($ba | ForEach-Object { [math]::Round($_ * 1e6, 0) }); av = @($va | ForEach-Object { [math]::Round($_ * 1e6, 0) }); err = (@($er | Where-Object { $_ }) -join '; ') } } }
      foreach ($c in $out.cols) { $ni = 0; [string[]]$fr = @(); [int[]]$op = @(); [double[]]$lo = @(); [string[]]$pc = @(); [double[]]$pa = @(); [double[]]$prt = @(); [string[]]$vmc = @(); [double[]]$avMa = @(); [string[]]$vnc = @(); [double[]]$avMi = @(); [string[]]$er = @(); [string[]]$wa = @()
        if ($m.DesignConcrete.GetSummaryResultsColumn($c.u, [ref]$ni, [ref]$fr, [ref]$op, [ref]$lo, [ref]$pc, [ref]$pa, [ref]$prt, [ref]$vmc, [ref]$avMa, [ref]$vnc, [ref]$avMi, [ref]$er, [ref]$wa, [ETABSv1.eItemType]::Objects) -eq 0 -and $ni -gt 0) {
          $c.et = [ordered]@{ op = @($op); As = [math]::Round((($pa | Measure-Object -Maximum).Maximum) * 1e6, 0); ratio = [math]::Round((($prt | Measure-Object -Maximum).Maximum), 3); avMaj = [math]::Round((($avMa | Measure-Object -Maximum).Maximum) * 1e6, 0); avMin = [math]::Round((($avMi | Measure-Object -Maximum).Maximum) * 1e6, 0); err = (@($er | Where-Object { $_ }) -join '; ') } } }
      $out.disenoEtabs = $true; & $Paso 'Diseño de hormigón de ETABS (ACI 318-19) leído para comparar'
    } catch { Aviso ('Diseño de ETABS: ' + $_.Exception.Message) }
    try { [void]$obj.ApplicationExit($false) } catch {}
    $out.avisos = @($avisos)
    Fin $out; Log 'Esfuerzos leídos.'; exit 0
  }

  if ($Accion -eq 'extra') {
    # formas modales (desplazamientos de los nudos por modo) y fuerzas de muros (piers) de una versión ya analizada
    if (-not (Test-Path -LiteralPath $Entrada)) { throw ('No existe el paquete: ' + $Entrada) }
    $G = Get-Content -LiteralPath $Entrada -Raw -Encoding UTF8 | ConvertFrom-Json
    $arch = [string]$G.archivo
    if (-not (Test-Path -LiteralPath $arch)) { throw ('No existe el modelo: ' + $arch) }
    $out = [ordered]@{ ok = $true; archivo = $arch; pasos = @(); avisos = @(); modos = $null; muros = $null }
    $Paso = { param($t) Log $t; $out.pasos += $t }
    & $Paso ('Abriendo ' + (Split-Path $arch -Leaf) + ' en segundo plano…')
    $obj = $helper.CreateObject($etabsExe); [void]$obj.ApplicationStart(); try { [void]$obj.Hide() } catch {}
    $m = $obj.SapModel
    if ($m.File.OpenFile($arch) -ne 0) { throw 'ETABS no pudo abrir el modelo.' }
    [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C)
    if (-not $m.GetModelIsLocked()) { & $Paso 'El modelo no tiene resultados: se analiza…'; [void]$m.Analyze.SetRunCaseFlag('', $true, $true); [void]$m.Analyze.RunAnalysis(); [void]$m.SetPresentUnits([ETABSv1.eUnits]::kN_m_C) }
    # 1. formas modales
    try {
      $nn = 0; [string[]]$mcs = @(); [void]$m.LoadCases.GetNameList([ref]$nn, [ref]$mcs, [System.Enum]::Parse([ETABSv1.eLoadCaseType], 'Modal'))
      if (-not $mcs.Count) { throw 'el modelo no tiene caso modal' }
      $mc = [string]$mcs[0]
      [void]$m.Results.Setup.DeselectAllCasesAndCombosForOutput(); [void]$m.Results.Setup.SetCaseSelectedForOutput($mc, $true)
      try { [void]$m.Results.Setup.SetOptionModeShape(1, 12, $false) } catch {}
      $nr = 0; [string[]]$ob = @(); [string[]]$el = @(); [string[]]$lc = @(); [string[]]$sty = @(); [double[]]$sn = @(); [double[]]$u1 = @(); [double[]]$u2 = @(); [double[]]$u3 = @(); [double[]]$r1 = @(); [double[]]$r2 = @(); [double[]]$r3 = @()
      $rr = $m.Results.JointDispl('ALL', [ETABSv1.eItemTypeElm]::GroupElm, [ref]$nr, [ref]$ob, [ref]$el, [ref]$lc, [ref]$sty, [ref]$sn, [ref]$u1, [ref]$u2, [ref]$u3, [ref]$r1, [ref]$r2, [ref]$r3)
      Chk $rr 'desplazamientos modales'
      $idx = @{}; $pts = New-Object System.Collections.ArrayList; $md = [ordered]@{}
      for ($i = 0; $i -lt $nr; $i++) {
        $o = [string]$ob[$i]; if (-not $o -or $o.StartsWith('~')) { continue }
        $k = [int][math]::Round($sn[$i]); if ($k -lt 1 -or $k -gt 12) { continue }
        if (-not $idx.ContainsKey($o)) { if ($pts.Count -ge 4000) { continue }; $x = 0.0; $y = 0.0; $z = 0.0; [void]$m.PointObj.GetCoordCartesian($o, [ref]$x, [ref]$y, [ref]$z, 'Global'); $idx[$o] = $pts.Count; [void]$pts.Add(@([math]::Round($x, 3), [math]::Round($y, 3), [math]::Round($z, 3))) }
        if (-not $md.Contains([string]$k)) { $md[[string]$k] = @{} }
        $md[[string]$k][$idx[$o]] = @($u1[$i], $u2[$i], $u3[$i])
      }
      $modos = New-Object System.Collections.ArrayList
      foreach ($k in $md.Keys) { $h = $md[$k]; $mx = 1e-12; foreach ($v in $h.Values) { foreach ($c in $v) { $mx = [math]::Max($mx, [math]::Abs($c)) } }
        $u = New-Object System.Collections.ArrayList; for ($j = 0; $j -lt $pts.Count; $j++) { if ($h.ContainsKey($j)) { $v = $h[$j]; [void]$u.Add(@([math]::Round($v[0] / $mx, 4), [math]::Round($v[1] / $mx, 4), [math]::Round($v[2] / $mx, 4))) } else { [void]$u.Add($null) } }
        [void]$modos.Add([ordered]@{ n = [int]$k; u = @($u) }) }
      $out.modos = [ordered]@{ caso = $mc; pts = @($pts); m = @($modos) }
      & $Paso ('Formas modales: ' + $modos.Count + ' modos en ' + $pts.Count + ' nudos')
    } catch { Aviso ('Formas modales: ' + $_.Exception.Message) }
    # 2. muros (pier labels): geometría y fuerzas con las combinaciones últimas
    try {
      $np = 0; [string[]]$pn = @(); [void]$m.PierLabel.GetNameList([ref]$np, [ref]$pn)
      $pz = New-Object System.Collections.ArrayList
      foreach ($q in $pn) {
        $ns = 0; [string[]]$sN = @(); [double[]]$ang = @(); [int[]]$na = @(); [int[]]$nl = @(); [double[]]$wb = @(); [double[]]$tb = @(); [double[]]$wt = @(); [double[]]$tt = @(); [string[]]$mp = @(); [double[]]$cbx = @(); [double[]]$cby = @(); [double[]]$cbz = @(); [double[]]$ctx = @(); [double[]]$cty = @(); [double[]]$ctz = @()
        if ($m.PierLabel.GetSectionProperties($q, [ref]$ns, [ref]$sN, [ref]$ang, [ref]$na, [ref]$nl, [ref]$wb, [ref]$tb, [ref]$wt, [ref]$tt, [ref]$mp, [ref]$cbx, [ref]$cby, [ref]$cbz, [ref]$ctx, [ref]$cty, [ref]$ctz) -ne 0) { continue }
        for ($i = 0; $i -lt $ns; $i++) { if ($na[$i] -lt 1) { continue }; [void]$pz.Add([ordered]@{ pier = $q; story = [string]$sN[$i]; ang = [math]::Round($ang[$i], 1); L = [math]::Round($wb[$i], 3); t = [math]::Round($tb[$i], 3); Lt = [math]::Round($wt[$i], 3); tt = [math]::Round($tt[$i], 3); mat = [string]$mp[$i]; x = [math]::Round($cbx[$i], 3); y = [math]::Round($cby[$i], 3); z = [math]::Round($cbz[$i], 3); zt = [math]::Round($ctz[$i], 3) }) }
      }
      $ff = New-Object System.Collections.ArrayList
      if ($pz.Count) {
        $nn = 0; [string[]]$cb = @(); [void]$m.RespCombo.GetNameList([ref]$nn, [ref]$cb)
        $ult = @($cb | Where-Object { $_ -notmatch '(?i)serv|slb|losa|deriva' })
        [void]$m.Results.Setup.DeselectAllCasesAndCombosForOutput(); foreach ($c in $ult) { [void]$m.Results.Setup.SetComboSelectedForOutput($c, $true) }
        try { [void]$m.Results.Setup.SetOptionMultiValuedCombo(1) } catch {}
        $nr = 0; [string[]]$st = @(); [string[]]$pr = @(); [string[]]$lc = @(); [string[]]$lo = @(); [double[]]$P = @(); [double[]]$V2 = @(); [double[]]$V3 = @(); [double[]]$T = @(); [double[]]$M2 = @(); [double[]]$M3 = @()
        Chk ($m.Results.PierForce([ref]$nr, [ref]$st, [ref]$pr, [ref]$lc, [ref]$lo, [ref]$P, [ref]$V2, [ref]$V3, [ref]$T, [ref]$M2, [ref]$M3)) 'fuerzas en muros'
        for ($i = 0; $i -lt $nr; $i++) { [void]$ff.Add(@([string]$st[$i], [string]$pr[$i], [string]$lc[$i], [string]$lo[$i], [math]::Round($P[$i], 1), [math]::Round($V2[$i], 1), [math]::Round($M3[$i], 1), [math]::Round($V3[$i], 1), [math]::Round($M2[$i], 1))) }
        $out.combosMuros = $ult
      }
      $out.muros = [ordered]@{ sec = @($pz); f = @($ff) }
      & $Paso ('Muros: ' + $pn.Count + ' etiquetas pier, ' + $ff.Count + ' fuerzas')
    } catch { Aviso ('Muros: ' + $_.Exception.Message) }
    # 3. flechas: desplazamiento vertical de todos los nudos de losas (incluidos los del mallado) por PP, CM y CV
    try {
      $nfa = 0; [string[]]$fna = @(); [void]$m.AreaObj.GetNameList([ref]$nfa, [ref]$fna)
      $slabPt = @{}
      foreach ($a in $fna) { $dsg = [ETABSv1.eAreaDesignOrientation]::Null; [void]$m.AreaObj.GetDesignOrientation($a, [ref]$dsg); if ($dsg -ne [ETABSv1.eAreaDesignOrientation]::Floor) { continue }
        $ne = 0; [string[]]$ae = @(); try { [void]$m.AreaObj.GetElm($a, [ref]$ne, [ref]$ae) } catch { $ae = @() }
        foreach ($e in $ae) { $np2 = 0; [string[]]$ep = @(); [void]$m.AreaElm.GetPoints($e, [ref]$np2, [ref]$ep); foreach ($q in $ep) { $slabPt[$q] = 1 } } }
      $fp = New-Object System.Collections.ArrayList; $fi = @{}; $fu = [ordered]@{}
      # caso de carga de cada patrón (el modelo puede llamar 'Dead' al caso del patrón PP y 'Live' al de CV)
      $cOf = @{}; $ncs = 0; [string[]]$csn = @(); [void]$m.LoadCases.GetNameList([ref]$ncs, [ref]$csn)
      foreach ($c in $csn) { $nl = 0; [string[]]$lt = @(); [string[]]$ln = @(); [double[]]$sf = @(); try { if ($m.LoadCases.StaticLinear.GetLoads($c, [ref]$nl, [ref]$lt, [ref]$ln, [ref]$sf) -eq 0 -and $nl -eq 1 -and [math]::Abs($sf[0] - 1) -lt 1e-6) { if (-not $cOf.ContainsKey($ln[0]) -or $c -eq $ln[0]) { $cOf[$ln[0]] = $c } } } catch {} }
      foreach ($pt in @('PP', 'CM', 'CV')) {
        $cs = if ($cOf.ContainsKey($pt)) { $cOf[$pt] } else { $pt }
        [void]$m.Results.Setup.DeselectAllCasesAndCombosForOutput(); if ($m.Results.Setup.SetCaseSelectedForOutput($cs, $true) -ne 0) { Aviso ('Flechas: no hay caso de carga para el patrón ' + $pt); continue }
        $nr = 0; [string[]]$ob = @(); [string[]]$el = @(); [string[]]$lc = @(); [string[]]$sty = @(); [double[]]$sn = @(); [double[]]$u1 = @(); [double[]]$u2 = @(); [double[]]$u3 = @(); [double[]]$r1 = @(); [double[]]$r2 = @(); [double[]]$r3 = @()
        [void]$m.Results.JointDispl('ALL', [ETABSv1.eItemTypeElm]::GroupElm, [ref]$nr, [ref]$ob, [ref]$el, [ref]$lc, [ref]$sty, [ref]$sn, [ref]$u1, [ref]$u2, [ref]$u3, [ref]$r1, [ref]$r2, [ref]$r3)
        $uz = @{}
        for ($i = 0; $i -lt $nr; $i++) { $e = [string]$el[$i]; if (-not $slabPt.ContainsKey($e)) { continue }
          if (-not $fi.ContainsKey($e)) { if ($fp.Count -ge 25000) { continue }; $x = 0.0; $y = 0.0; $z = 0.0; [void]$m.PointElm.GetCoordCartesian($e, [ref]$x, [ref]$y, [ref]$z, 'Global'); $fi[$e] = $fp.Count; [void]$fp.Add(@([math]::Round($x, 3), [math]::Round($y, 3), [math]::Round($z, 3))) }
          $uz[$fi[$e]] = [math]::Round($u3[$i] * 1000, 3) }
        $arr = New-Object System.Collections.ArrayList; for ($j = 0; $j -lt $fp.Count; $j++) { if ($uz.ContainsKey($j)) { [void]$arr.Add($uz[$j]) } else { [void]$arr.Add($null) } }
        $fu[$pt] = @($arr)
      }
      # modificadores de rigidez de las secciones (si la versión usa secciones fisuradas, ETABS ya dio la flecha con ellas)
      $mods = [ordered]@{}; $npa = 0; [string[]]$pna = @(); [void]$m.PropArea.GetNameList([ref]$npa, [ref]$pna)
      foreach ($p in $pna) { [double[]]$mv = @(); try { [void]$m.PropArea.GetModifiers($p, [ref]$mv); if ($mv.Count -ge 5) { $mods[$p] = [math]::Round($mv[3], 3) } } catch {} }
      $out.flechas = [ordered]@{ pts = @($fp); u = $fu; modLosa = $mods; unidades = 'mm (Uz, hacia abajo negativo)' }
      & $Paso ('Flechas: ' + $fp.Count + ' nudos de losa con PP, CM y CV')
    } catch { Aviso ('Flechas: ' + $_.Exception.Message) }
    try { [void]$obj.ApplicationExit($false) } catch {}
    $out.avisos = @($avisos)
    Fin $out; Log 'Datos leídos.'; exit 0
  }

  if ($Accion -eq 'resultados') {
    $obj = $helper.GetObject('CSI.ETABS.API.ETABSObject'); $m = $obj.SapModel
    $n = 0; [string[]]$cases = @(); [string[]]$st = @(); [double[]]$per = @(); [double[]]$fr = @(); [double[]]$cf = @(); [double[]]$ev = @()
    [void]$m.Results.Setup.DeselectAllCasesAndCombosForOutput(); [void]$m.Results.Setup.SetCaseSelectedForOutput('Modal', $true)
    [string[]]$cn = @(); [string[]]$stt = @(); [double[]]$sn2 = @(); [double[]]$ux = @(); [double[]]$uy = @(); [double[]]$uz = @(); [double[]]$sux = @(); [double[]]$suy = @(); [double[]]$suz = @(); [double[]]$rx = @(); [double[]]$ry = @(); [double[]]$rz = @(); [double[]]$srx = @(); [double[]]$sry = @(); [double[]]$srz = @()
    [void]$m.Results.ModalParticipatingMassRatios([ref]$n, [ref]$cn, [ref]$stt, [ref]$sn2, [ref]$per, [ref]$ux, [ref]$uy, [ref]$uz, [ref]$sux, [ref]$suy, [ref]$suz, [ref]$rx, [ref]$ry, [ref]$rz, [ref]$srx, [ref]$sry, [ref]$srz)
    $modos = @(); for ($i = 0; $i -lt $n; $i++) { $modos += @{ modo = $sn2[$i]; T = $per[$i]; Ux = $ux[$i]; Uy = $uy[$i]; Rz = $rz[$i]; SumUx = $sux[$i]; SumUy = $suy[$i] } }
    Fin @{ ok = $true; modelo = $m.GetModelFilename($true); modos = $modos; avisos = @($avisos) }; exit 0
  }
  throw ('Acción desconocida: ' + $Accion)
}
catch {
  Write-Output ('ERROR: ' + $_.Exception.Message)
  Fin @{ ok = $false; error = $_.Exception.Message; avisos = @($avisos) }
  exit 1
}
