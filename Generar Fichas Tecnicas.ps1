# Regenera "Fichas Tecnicas Caujaral.html" a partir de los libros de recetas.
# Sin acentos a proposito: el archivo se guarda sin BOM y los acentos se corromperian.
# Imprime al final una linea de estado que la tarea programada usa para decidir:
#   ESTADO=SIN-CAMBIOS | ESTADO=ACTUALIZADO | ESTADO=ERROR

# Con -SinPublicar genera la pagina y la copia al repo, pero NO hace commit ni
# push: sirve para revisar un cambio antes de que salga a Railway. La tarea
# programada nunca lo usa.
param([switch]$SinPublicar)

$ErrorActionPreference = "Stop"

$raiz   = Split-Path -Parent $MyInvocation.MyCommand.Path
$origen = "C:\Users\SergioValencia\OneDrive - CLUB LAGOS DE CAUJARAL\DOCUMENTOS 2026\LIBRO DE RECETAS"
$work   = Join-Path $raiz "trabajo"
$salida = Join-Path $raiz "Fichas Tecnicas Caujaral.html"
# La misma pagina sin un solo costo adentro, para el perfil de operarios.
$salidaOp = Join-Path $raiz "Fichas Tecnicas Caujaral - operarios.html"
$hashFn = Join-Path $raiz "ultimo hash.txt"

try {
  Import-Module ImportExcel -ErrorAction Stop
  New-Item -ItemType Directory -Force -Path $work | Out-Null

  # Los libros se BUSCAN POR PATRON, no por nombre exacto: asi Sergio puede
  # renombrarlos, unirlos en uno solo o agregar otro, sin que haya que tocar el codigo.
  $patron = "LIBRO DE RECETAS AUTOMATIZADOS V.2*.xlsx"
  $encontrados = @(Get-ChildItem -Path $origen -Filter $patron -File -ErrorAction Stop |
                   Where-Object { $_.Name -notlike '~$*' } | Sort-Object Name)
  if ($encontrados.Count -eq 0) {
    throw ("No se encontro ningun libro que coincida con '" + $patron + "' en " + $origen)
  }

  # ---- salida temprana: si ningun libro se guardo desde la ultima corrida, no hay nada que hacer ----
  # Esto permite correr el proceso cada pocos minutos sin costo: abrir y leer los Excel
  # toma ~20 segundos, pero comparar una fecha toma milesimas.
  $fuenteFn = Join-Path $raiz "ultima fuente.txt"
  # La marca incluye la PLANTILLA y las tablas que se editan a mano: si solo
  # cambia el aplicativo y no las recetas, antes la corrida salia por aqui
  # diciendo SIN-CAMBIOS y la mejora no se publicaba nunca.
  $propios = @("plantilla.html", "Codigos articulos.csv", "Equivalencias UND.csv") |
             ForEach-Object { Join-Path $raiz $_ } | Where-Object { Test-Path $_ } |
             ForEach-Object { (Get-Item $_).LastWriteTimeUtc.Ticks }
  $marcaActual = ((@($encontrados | ForEach-Object { $_.LastWriteTimeUtc.Ticks }) + @($propios)) |
                  Sort-Object) -join ","
  if ((Test-Path $fuenteFn) -and (Test-Path $salida)) {
    $marcaPrevia = (Get-Content $fuenteFn -Raw).Trim()
    if ($marcaPrevia -eq $marcaActual) {
      # Aunque no haya nada nuevo que generar, puede haber quedado un commit sin
      # subir porque el push fallo (la red del club intercepta el certificado).
      # Se reintenta aqui: es lo unico que corre en una salida temprana, y sin
      # esto el cambio se quedaba varado hasta que alguien tocara el libro.
      $repoChk = "C:\Users\SergioValencia\Proyectos\fichas-tecnicas-caujaral"
      if (-not $SinPublicar -and (Test-Path $repoChk)) {
        $erroresAntes = $ErrorActionPreference
        $ErrorActionPreference = "Continue"
        try {
          $cuenta = & git -C $repoChk rev-list --count "@{u}..HEAD" 2>$null
          if ($LASTEXITCODE -eq 0 -and $cuenta -and [int]$cuenta -gt 0) {
            "  {0} commit(s) quedaron sin subir: se reintenta el push" -f $cuenta
            $sp = & git -C $repoChk push 2>&1
            if ($LASTEXITCODE -eq 0) { "  publicado en la web: lo pendiente ya subio" }
            else { foreach ($l in $sp) { "     " + $l } }
          }
        } catch { } finally { $ErrorActionPreference = $erroresAntes }
      }
      "ESTADO=SIN-CAMBIOS"
      exit 0
    }
  }

  # Se trabaja siempre sobre copias: el original puede estar abierto en Excel o sincronizando.
  $libros = @()
  $n = 0
  foreach ($a in $encontrados) {
    $n++
    $etiqueta = [System.IO.Path]::GetFileNameWithoutExtension($a.Name)
    $etiqueta = ($etiqueta -replace '^LIBRO DE RECETAS AUTOMATIZADOS V\.2\s*','').Trim()
    if ($etiqueta -eq "") { $etiqueta = "LIBRO $n" }
    $copia = "libro$n.xlsx"
    Copy-Item $a.FullName (Join-Path $work $copia) -Force
    $libros += @{ arch = $a.Name; copia = $copia; libro = $etiqueta }
  }
  "libros encontrados: {0}" -f (($libros | ForEach-Object { $_.arch }) -join " | ")

  function Esc([string]$s) {
    if ($null -eq $s) { return "" }
    $s = $s -replace '\\','\\\\'
    $s = $s -replace '"','\"'
    $s = $s -replace "`r",''
    $s = $s -replace "`n",'\n'
    $s = $s -replace "`t",' '
    return $s
  }
  function Num([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return 0 }
    $s = $s -replace '[^0-9,\.\-]',''
    $s = $s -replace ',',''
    $d = 0.0
    if ([double]::TryParse($s, [ref]$d)) { return $d }
    return 0
  }

  # Quita tildes y normaliza, para comparar encabezados sin pelear con la ortografia.
  function NormEnc([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return "" }
    $t = $s.Normalize([System.Text.NormalizationForm]::FormD)
    $b = New-Object System.Text.StringBuilder
    foreach ($ch in $t.ToCharArray()) {
      if ([System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
        [void]$b.Append($ch)
      }
    }
    return (($b.ToString().ToUpper()) -replace '\s+',' ').Trim()
  }

  # Las dos hojas BASE NO tienen la misma estructura: en BEBIDAS la columna H es
  # "TIPO DE MENAJE" y en ALIMENTOS es "Columna1", un sobrante de tabla de Excel.
  # Por eso las columnas se ubican por el ENCABEZADO (fila 3) y no por posicion:
  # asi cada libro puede diferir y la columna FOTO puede ir donde sea.
  # Los 14 alergenos de declaracion obligatoria. El orden es el que Sergio quiere
  # ver en la ficha: la columna izquierda primero, despues la derecha.
  # El "et" va SIN acentos a proposito: este archivo se guarda sin BOM. El
  # encabezado del Excel se compara ya normalizado por NormEnc, que tambien
  # quita acentos, y la etiqueta bonita la pone la plantilla a partir del id.
  $ALERGENOS = @(
    @{ id="gluten";      et="GLUTEN" },
    @{ id="crustaceos";  et="CRUSTACEOS" },
    @{ id="huevo";       et="HUEVO" },
    @{ id="pescado";     et="PESCADO" },
    @{ id="cacahuetes";  et="CACAHUETES" },
    @{ id="lacteos";     et="LACTEOS" },
    @{ id="apio";        et="APIO" },
    @{ id="mostaza";     et="MOSTAZA" },
    @{ id="sulfitos";    et="SULFITOS" },
    @{ id="sesamo";      et="SESAMO" },
    @{ id="moluscos";    et="MOLUSCOS" },
    @{ id="soja";        et="SOJA" },
    @{ id="frutossecos"; et="FRUTOS SECOS" },
    @{ id="altramuz";    et="ALTRAMUZ" }
  )
  # Sinonimos que Sergio puede llegar a escribir de encabezado
  $ALERGENOS_ALIAS = @{
    "MANI" = "cacahuetes"; "CACAHUATE" = "cacahuetes"; "CACAHUETE" = "cacahuetes"
    "LACTEO" = "lacteos";  "LECHE" = "lacteos"
    "AJONJOLI" = "sesamo"; "FRUTO SECO" = "frutossecos"; "NUECES" = "frutossecos"
    "CRUSTACEO" = "crustaceos"; "MOLUSCO" = "moluscos"; "SULFITO" = "sulfitos"
  }

  # Una celda cuenta como marcada con cualquier marca razonable: asi funciona
  # igual si Sergio escribe una X a mano, pone SI, o usa las casillas de
  # verificacion de Excel, que escriben VERDADERO en la celda.
  # Las casillas de verificacion nativas de Excel guardan un booleano, y EPPlus
  # lo entrega como "1" / "0" (no como VERDADERO / FALSO), asi que el "1" de
  # abajo no es un capricho: es como llega una casilla marcada.
  function EstaMarcada([string]$v) {
    $t = $v.Trim().ToUpper()
    if ($t -eq "" -or $t -eq "0" -or $t -eq "FALSO" -or $t -eq "FALSE" -or $t -eq "NO" -or $t -eq "N/A") { return $false }
    if ($t -eq ([string][char]0x2713) -or $t -eq ([string][char]0x2714) -or $t -eq ([string][char]0x2611)) { return $true }
    return ($t -match '^(X|SI|S|1|V|OK|TRUE|VERDADERO)$')
  }

  function MapaBase($ws) {
    $m = @{}
    for ($c = 1; $c -le $ws.Dimension.End.Column; $c++) {
      $h = NormEnc $ws.Cells[3,$c].Text
      if ($h -eq "" -or $h -like "COLUMNA*") { continue }
      # Alergenos: una columna por cada uno, con el nombre del alergeno de
      # encabezado. Se reconocen antes que nada para que "APIO" no caiga en
      # ninguna de las reglas de abajo.
      $hsinpre = ($h -replace '^ALERGENO\s+','').Trim()
      $esAlergeno = $false
      foreach ($a in $ALERGENOS) {
        if ($hsinpre -eq $a.et) { $m["al_" + $a.id] = $c; $esAlergeno = $true; break }
      }
      if (-not $esAlergeno -and $ALERGENOS_ALIAS.ContainsKey($hsinpre)) {
        $m["al_" + $ALERGENOS_ALIAS[$hsinpre]] = $c; $esAlergeno = $true
      }
      # Casilla aparte para decir "la revise y no lleva ninguno". Sin ella no se
      # puede distinguir de "nadie la ha revisado", y en alergenos esa diferencia
      # es justo la que importa.
      if (-not $esAlergeno -and ($hsinpre -eq "NINGUNO" -or $hsinpre -eq "SIN ALERGENOS" -or $hsinpre -eq "REVISADO")) {
        $m["al_ninguno"] = $c; $esAlergeno = $true
      }
      if ($esAlergeno) { continue }
      if     ($h -eq "FORMULA")                                    { $m["formula"] = $c }
      elseif ($h -like "NOMBRE*")                                  { $m["nombre"]  = $c }
      elseif ($h -like "*CATEGORIA*")                              { $m["cat"]  = $c }
      elseif ($h -like "*METODO*")                                 { $m["met"]  = $c }
      elseif ($h -like "*UTENCILIO*" -or $h -like "*UTENSILIO*")   { $m["ute"]  = $c }
      elseif ($h -like "*MENAJE*")                                 { $m["men"]  = $c }
      elseif ($h -like "*FOTO*" -or $h -like "*IMAGEN*")           { $m["foto"] = $c }
      elseif ($h -like "ELABOR*")                                  { $m["el"]   = $c }
      elseif ($h -like "APROB*")                                   { $m["ap"]   = $c }
      elseif ($h -like "PARAMETRIZ*")                              { $m["pa"]   = $c }
    }
    return $m
  }

  # Los errores de Excel (#VALUE!, #N/A, #REF!...) se tratan como celda vacia:
  # una formula rota no puede terminar mostrandose como texto en la ficha del operario.
  function Celda($ws, $mapa, [string]$campo, [int]$fila) {
    if (-not $mapa.ContainsKey($campo)) { return "" }
    $v = $ws.Cells[$fila, $mapa[$campo]].Text.Trim()
    if ($v -match '^#(VALUE|VALOR|N/A|REF|NAME|NOMBRE|DIV/0|NUM|NULL|NULO|SPILL|CALC)') { return "" }
    return $v
  }

  # Lee el COMENTARIO de una celda (la notita amarilla de Excel), no su valor.
  # Excel guarda el texto con el autor delante ("Sergio Valencia:"); eso sobra en
  # la ficha, que no es un hilo de conversacion sino una justificacion tecnica.
  function NotaCelda($ws, $mapa, [string]$campo, [int]$fila) {
    if (-not $mapa.ContainsKey($campo)) { return "" }
    $cm = $ws.Cells[$fila, $mapa[$campo]].Comment
    if ($null -eq $cm) { return "" }
    $t = $cm.Text
    if ($null -eq $t) { return "" }
    $t = $t -replace '^\s*[^:\r\n]{1,40}:\s*', ''
    $t = $t -replace '\r', ''
    return $t.Trim()
  }

  # Lee el gramaje que viene escrito en el propio nombre del articulo.
  # Regla de Sergio para licores (grupos 2-12 / 2-13 / 2-14): la cantidad parametrizada
  # es la fraccion de botella, asi que cantidad x los ML del nombre da los ML servidos.
  # 0,045 de "TEQUILA OLMECA REPOSADO 1000 ML (667)" = 45 ml.
  # El numero entre parentesis es el PESO DE LA BOTELLA VACIA: sirve para pesar inventario,
  # NO entra en esta conversion.
  function Presentacion([string]$nombre) {
    $t = $nombre.ToUpper()
    $t = $t -replace '\(\s*\d+(?:[\.,]\d+)?\s*\)', ' '   # fuera el peso de botella
    if ($t -match '(\d+(?:[\.,]\d+)?)\s*X?\s*ML')              { return @{ v = [double](($Matches[1]) -replace ',','.');        u = "ML" } }
    if ($t -match '(\d+(?:[\.,]\d+)?)\s*(?:GR|GRM|GRAMOS)\b')  { return @{ v = [double](($Matches[1]) -replace ',','.');        u = "GR" } }
    if ($t -match '(\d+(?:[\.,]\d+)?)\s*(?:KG|KL)\b')          { return @{ v = [double](($Matches[1]) -replace ',','.') * 1000; u = "GR" } }
    if ($t -match '(\d+(?:[\.,]\d+)?)\s*(?:LT)\b')             { return @{ v = [double](($Matches[1]) -replace ',','.') * 1000; u = "ML" } }
    return $null
  }

  # ---- ingredientes (hoja "Query 1") ----
  # EL CATALOGO SE LEE DE UN SOLO LIBRO: el primero en orden alfabetico (el consolidado).
  # Query 1 y Query2 son exports del sistema, y mezclar dos exports de fechas distintas
  # DUPLICA ingredientes cuando el sistema renombra un articulo: aparecian juntos
  # "RC SALSA TARTARA" (export viejo) y "SB SALSA TARTARA" (export nuevo) en la misma receta.
  # Los libros secundarios solo aportan su hoja BASE.
  $principal = @($libros[0])
  if ($libros.Count -gt 1) {
    "  catalogo (Query 1 y Query2): solo desde {0}" -f $libros[0].libro
  }
  $ing = @{}; $hdr = @{}
  $costoEstandar = 0
  $costoDeUltimaCompra = 0
  foreach ($l in $principal) {
    $p  = Open-ExcelPackage -Path (Join-Path $work $l.copia)
    $ws = $p.Workbook.Worksheets["Query 1"]
    if ($null -eq $ws -or $null -eq $ws.Dimension) {
      Close-ExcelPackage $p -NoSave
      throw ("El libro principal (" + $l.libro + ") no tiene la hoja 'Query 1'. Sin catalogo no se puede publicar.")
    }
    for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
      $cod = $ws.Cells[$r,1].Text.Trim()
      if ($cod -eq "") { continue }
      $art = $ws.Cells[$r,3].Text.Trim()
      if ($art -eq "") { continue }
      $pre = $ws.Cells[$r,4].Text.Trim()
      # El costo sale de "CostoEstandar" (col 5), pero desde el export del 06/08/2026
      # el sistema lo manda en CERO en todas las filas. Cuando eso pasa se toma
      # "CostoUltimaCompra" (col 7), que si trae valor. Sin este respaldo la ficha
      # mostraba todos los costos en $ 0.
      $cst = Num $ws.Cells[$r,5].Text
      if ($cst -le 0) {
        $cst = Num $ws.Cells[$r,7].Text
        if ($cst -gt 0) { $script:costoDeUltimaCompra++ }
      } else { $script:costoEstandar++ }
      $cnt = Num $ws.Cells[$r,6].Text
      if (-not $ing.ContainsKey($cod)) {
        $ing[$cod] = New-Object System.Collections.ArrayList
        $hdr[$cod] = $ws.Cells[$r,2].Text.Trim()
      }
      $key = "$art|$pre"; $dup = $false
      foreach ($x in $ing[$cod]) { if ($x.k -eq $key) { $dup = $true; break } }
      if (-not $dup) { [void]$ing[$cod].Add([pscustomobject]@{k=$key; a=$art; u=$pre; q=$cnt; c=$cst}) }
    }
    Close-ExcelPackage $p -NoSave
  }

  # ---- cabeceras (hoja "Query2") ----
  $meta = @{}
  foreach ($l in $principal) {
    $p  = Open-ExcelPackage -Path (Join-Path $work $l.copia)
    $ws = $p.Workbook.Worksheets["Query2"]
    if ($null -eq $ws -or $null -eq $ws.Dimension) {
      "  Query2 de {0}: no existe o esta vacia, se omite" -f $l.libro
      Close-ExcelPackage $p -NoSave
      continue
    }
    for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
      $cod = $ws.Cells[$r,5].Text.Trim()
      if ($cod -eq "") { continue }
      $meta[$cod] = [pscustomobject]@{
        rend = Num $ws.Cells[$r,2].Text
        um   = $ws.Cells[$r,3].Text.Trim()
        cost = Num $ws.Cells[$r,4].Text
        nom  = $ws.Cells[$r,1].Text.Trim()
      }
    }
    Close-ExcelPackage $p -NoSave
  }

  # Nombre de receta reducido a lo esencial, para poder emparejar aunque cambien
  # tildes, mayusculas, signos o el prefijo "RC"/"RECETA" que usa el sistema.
  function NormNombre([string]$s) {
    $x = NormEnc $s
    $x = $x -replace '[^A-Z0-9 ]',' '
    $x = ($x -replace '\s+',' ').Trim()
    $x = $x -replace '^(RC|RECETA|SUB|SB|AD)\s+',''
    return $x.Trim()
  }

  # Indice nombre -> codigo. Sirve de RED DE SEGURIDAD: la columna FORMULA de la hoja
  # BASE es un VLOOKUP contra Query2, y cuando se re-exportan las consultas los nombres
  # dejan de coincidir y devuelve #N/A. Sin esto, cada re-export borraba de la ficha
  # decenas de metodos que en realidad seguian escritos.
  $porNombre = @{}
  foreach ($c in $meta.Keys) {
    $n = NormNombre $meta[$c].nom
    if ($n -ne "" -and -not $porNombre.ContainsKey($n)) { $porNombre[$n] = $c }
  }
  foreach ($c in $hdr.Keys) {
    $n = NormNombre $hdr[$c]
    if ($n -ne "" -and -not $porNombre.ContainsKey($n)) { $porNombre[$n] = $c }
  }

  # ---- ficha operativa (hoja "BASE"): categoria, metodo, utensilios, menaje ----
  $rescatadas = 0
  $huerfanas = New-Object System.Collections.ArrayList
  # Si un mismo codigo aparece en varios libros, MANDA EL PRIMERO en orden alfabetico
  # (hoy: ALIMENTOS Y BEBIDAS, el centralizado). Asi, cuando una receta quedo copiada
  # en dos libros, gana la que Sergio esta editando y no una version vieja del otro.
  $base = @{}
  $idxLibro = 0
  foreach ($l in $libros) {
    $idxLibro++
    $p  = Open-ExcelPackage -Path (Join-Path $work $l.copia)
    $ws = $p.Workbook.Worksheets["BASE"]
    # La hoja BASE puede no estar, o estar vacia, si Sergio decide concentrar toda
    # la informacion operativa en un solo libro. Eso no es un error: se avisa y se sigue.
    if ($null -eq $ws -or $null -eq $ws.Dimension) {
      "  BASE de {0}: no existe o esta vacia, se omite" -f $l.libro
      Close-ExcelPackage $p -NoSave
      continue
    }
    $mapa = MapaBase $ws
    $hallado = ($mapa.Keys | Sort-Object) -join ", "
    "  BASE de {0}: columnas por encabezado -> {1}" -f $l.libro, $(if($hallado){$hallado}else{"NINGUNA"})
    if (-not $mapa.ContainsKey("formula")) {
      "  aviso: la hoja BASE de {0} no tiene columna FORMULA en la fila 3, se omite" -f $l.libro
      Close-ExcelPackage $p -NoSave
      continue
    }
    if (-not $mapa.ContainsKey("foto")) {
      "  aviso: {0} todavia no tiene columna FOTO en la hoja BASE" -f $l.libro
    }

    for ($r = 4; $r -le $ws.Dimension.End.Row; $r++) {
      $cod = Celda $ws $mapa "formula" $r
      $met = Celda $ws $mapa "met" $r
      $nom = Celda $ws $mapa "nombre" $r
      # alergenos marcados en esta fila, en el orden de la lista
      # Se guardan los IDENTIFICADORES, no las etiquetas: la plantilla pone el
      # nombre con sus acentos, que aqui no se pueden escribir.
      # Junto a la marca va el POR QUE: el comentario que la celda lleva en Excel,
      # con el ingrediente culpable y, si viene de una subreceta, donde aparece.
      # Sin eso la ficha solo afirma; con eso se puede defender ante un socio.
      $ale = New-Object System.Collections.ArrayList
      $notas = New-Object System.Collections.ArrayList
      foreach ($a in $ALERGENOS) {
        if (-not $mapa.ContainsKey("al_" + $a.id)) { continue }
        if (EstaMarcada (Celda $ws $mapa ("al_" + $a.id) $r)) {
          [void]$ale.Add($a.id)
          $nota = NotaCelda $ws $mapa ("al_" + $a.id) $r
          if ($nota -ne "") { [void]$notas.Add($a.id + "|=|" + $nota) }
        }
      }
      # Tres estados, y los tres importan. Que las COLUMNAS existan no dice nada:
      # lo que cuenta es que alguien marcara algo en ESTA fila. Sin ninguna marca
      # la receta sale como "sin revisar", nunca como "ninguno declarado": en
      # alergenos, decir "ninguno" sin haber mirado es lo peor que puede pasar.
      $ningunoMarcado = $mapa.ContainsKey("al_ninguno") -and (EstaMarcada (Celda $ws $mapa "al_ninguno" $r))
      $aleTxt = if ($ale.Count -gt 0) { ($ale -join "|") } elseif ($ningunoMarcado) { "-" } else { "" }
      # La columna SIN ALERGENOS tambien lleva comentario, y ahi esta lo mas delicado:
      # por que NO se marco, o que etiqueta falta por revisar. Se guarda como "ninguno".
      if ($mapa.ContainsKey("al_ninguno")) {
        $notaN = NotaCelda $ws $mapa "al_ninguno" $r
        if ($notaN -ne "") { [void]$notas.Add("ninguno|=|" + $notaN) }
      }
      $notaTxt = ($notas -join "|@|")

      # si el VLOOKUP no dio codigo, se busca la receta por su nombre
      if ($cod -eq "" -or $cod -like "*N/A*") {
        $llave = NormNombre $nom
        if ($llave -ne "" -and $porNombre.ContainsKey($llave)) {
          $cod = $porNombre[$llave]
          if ($met -ne "") { $rescatadas++ }
        }
      }
      if ($cod -eq "" -or $cod -like "*N/A*") {
        if ($met -ne "" -and $nom -ne "") { [void]$huerfanas.Add($nom) }
        continue
      }
      $prev = $base[$cod]
      if ($null -ne $prev) {
        if ($prev.idx -lt $idxLibro) {
          # Ya lo puso un libro anterior. Ese manda en lo que tenga escrito, pero
          # los campos que dejo VACIOS si se rellenan desde este libro: asi no se
          # pierde lo que solo exista en el libro secundario.
          if ($prev.cat -eq "") { $prev.cat = Celda $ws $mapa "cat"  $r }
          if ($prev.met -eq "") { $prev.met = $met }
          if ($prev.ute -eq "") { $prev.ute = Celda $ws $mapa "ute"  $r }
          if ($prev.men -eq "") { $prev.men = Celda $ws $mapa "men"  $r }
          if ($prev.foto -eq "") { $prev.foto = Celda $ws $mapa "foto" $r }
          if ($prev.ale -eq "")  { $prev.ale  = $aleTxt }
          if ($prev.ane -eq "")  { $prev.ane  = $notaTxt }
          if ($prev.el -eq "")  { $prev.el  = Celda $ws $mapa "el"   $r }
          if ($prev.ap -eq "")  { $prev.ap  = Celda $ws $mapa "ap"   $r }
          if ($prev.pa -eq "")  { $prev.pa  = Celda $ws $mapa "pa"   $r }
          continue
        }
        # dentro del mismo libro, gana la fila con el metodo mas completo
        if ($prev.met.Length -ge $met.Length) { continue }
      }
      $base[$cod] = [pscustomobject]@{
        idx   = $idxLibro
        cat   = Celda $ws $mapa "cat"  $r
        met   = $met
        ute   = Celda $ws $mapa "ute"  $r
        men   = Celda $ws $mapa "men"  $r
        foto  = Celda $ws $mapa "foto" $r
        ale   = $aleTxt
        ane   = $notaTxt
        el    = Celda $ws $mapa "el"   $r
        ap    = Celda $ws $mapa "ap"   $r
        pa    = Celda $ws $mapa "pa"   $r
        libro = $l.libro
      }
    }
    Close-ExcelPackage $p -NoSave
  }

  if ($ing.Count -lt 700) { throw ("Solo se leyeron " + $ing.Count + " recetas; se esperaban 800 o mas. No se publica.") }

  # Da igual en cual libro viva la hoja BASE, pero si no aparece en ninguno
  # la ficha se quedaria sin metodo ni utensilios: ahi si hay que parar.
  $conMet = ($base.Values | Where-Object { $_.met -ne "" }).Count
  if ($base.Count -eq 0) { throw "Ninguno de los libros aporto filas de la hoja BASE. No se publica." }
  if ($conMet -eq 0)     { throw "Ninguna receta quedo con metodo de preparacion. Revisa la hoja BASE. No se publica." }

  # ---- equivalencias de los articulos que vienen en UND ----
  # El archivo "Equivalencias UND.csv" se puede editar a mano: lo que Sergio escriba ahi
  # MANDA sobre lo que se deduce del nombre. Si no existe, se crea prellenado.
  $eqFn = Join-Path $raiz "Equivalencias UND.csv"
  $manual = @{}
  if (Test-Path $eqFn) {
    foreach ($f in (Import-Csv -Path $eqFn -Encoding UTF8)) {
      $art = $f.Articulo
      if ([string]::IsNullOrWhiteSpace($art)) { continue }
      $v = Num $f.Equivale
      if ($v -le 0) { continue }
      $u = ("" + $f.Unidad).Trim().ToUpper()
      if ($u -ne "ML" -and $u -ne "GR") { $u = "GR" }
      $manual[$art.Trim().ToUpper()] = @{ v = $v; u = $u }
    }
  }

  # equivalencia efectiva por articulo UND: primero la tabla, si no el nombre
  function EqDe([string]$art) {
    $k = $art.Trim().ToUpper()
    if ($manual.ContainsKey($k)) { return $manual[$k] }
    return (Presentacion $art)
  }

  # gramos (o ml, que se manejan 1 a 1) de una linea, para UNA receta
  function GramosLinea([string]$art, [string]$um, [double]$cant) {
    switch (("" + $um).Trim().ToUpper()) {
      "KL"  { return $cant * 1000 }
      "LT"  { return $cant * 1000 }
      "GR"  { return $cant }
      "GRM" { return $cant }
      "ML"  { return $cant }
    }
    $e = EqDe $art
    if ($null -ne $e) { return $cant * $e.v }
    return $null
  }

  # si la tabla no existe todavia, se deja lista con TODOS los articulos UND,
  # ya prellenada con lo que se pudo deducir del nombre
  if (-not (Test-Path $eqFn)) {
    $undArt = @{}
    foreach ($cod in $ing.Keys) {
      foreach ($x in $ing[$cod]) {
        if (("" + $x.u).Trim().ToUpper() -like "UND*") {
          $k = $x.a.Trim()
          if (-not $undArt.ContainsKey($k)) { $undArt[$k] = 0 }
          $undArt[$k]++
        }
      }
    }
    $filas = foreach ($a in ($undArt.Keys | Sort-Object)) {
      $p = Presentacion $a
      [pscustomobject]@{
        Articulo  = $a
        Equivale  = $(if ($p) { $p.v } else { "" })
        Unidad    = $(if ($p) { $p.u } else { "" })
        Origen    = $(if ($p) { "deducido del nombre" } else { "FALTA" })
        Apariciones = $undArt[$a]
      }
    }
    $filas | Sort-Object Origen, @{e={-$_.Apariciones}} | Export-Csv -Path $eqFn -NoTypeInformation -Encoding UTF8
    "tabla de equivalencias creada: {0}" -f $eqFn
  }

  # ---- codigo de inventario de cada articulo ----
  # "Codigos articulos.csv" es la tabla que amarra el nombre del articulo con su
  # codigo de Zeus y su grupo. De ahi sale el ORDEN de las listas consolidadas de
  # pedido y produccion: primero por grupo (los tres primeros digitos del codigo)
  # y dentro del grupo alfabeticamente, que es como se recorre una bodega.
  # Se edita a mano igual que la tabla de equivalencias: las filas con el codigo
  # en blanco son las que faltan por completar.
  $cdFn = Join-Path $raiz "Codigos articulos.csv"
  $codArt = @{}
  $sinCodigo = 0
  if (Test-Path $cdFn) {
    foreach ($f in (Import-Csv -Path $cdFn -Encoding UTF8)) {
      $a = ("" + $f.Articulo).Trim()
      if ($a -eq "") { continue }
      $cd = ("" + $f.Codigo).Trim()
      if ($cd -eq "") { $script:sinCodigo++; continue }
      $gn = ("" + $f.NombreGrupo).Trim()
      $codArt[$a.ToUpper()] = [pscustomobject]@{ cod = $cd; gru = $gn }
    }
    "codigos de articulo: {0} cargados, {1} sin codigo todavia" -f $codArt.Count, $sinCodigo
  } else {
    "  aviso: no existe 'Codigos articulos.csv': las listas consolidadas se ordenan solo alfabeticamente"
  }

  # ---- fotos de los platos ----
  # En la hoja BASE, columna I "FOTO", va el NOMBRE del archivo (ej: "arroz con pollo.jpg").
  # Las imagenes viven en la subcarpeta "Fotos". Se reducen y se empotran en la pagina,
  # porque el visor bloquea las imagenes que vengan de afuera.
  Add-Type -AssemblyName System.Drawing
  $dirFotos = Join-Path $raiz "Fotos"
  New-Item -ItemType Directory -Force -Path $dirFotos | Out-Null
  $cacheFoto = @{}
  $pesoFotos = 0

  function FotoDataUri([string]$nombre, [string]$codigo) {
    # Camino facil, y el que de verdad se usa: la foto se llama como el CODIGO de la
    # receta (FA1024.jpg) y basta con dejarla en la carpeta Fotos. No hay que escribir
    # nada en el Excel ni avisarle a nadie. Pedirle a un chef que teclee el nombre del
    # archivo en una celda es pedirle que se equivoque.
    if ([string]::IsNullOrWhiteSpace($nombre) -and -not [string]::IsNullOrWhiteSpace($codigo)) {
      $cod2 = $codigo.Trim()
      if ($cacheFoto.ContainsKey("cod:" + $cod2)) { return $cacheFoto["cod:" + $cod2] }
      foreach ($ext in @(".jpg",".jpeg",".png",".webp",".JPG",".PNG")) {
        $cc = Join-Path $dirFotos ($cod2 + $ext)
        if (Test-Path -LiteralPath $cc) { $nombre = $cod2 + $ext; break }
      }
      if ([string]::IsNullOrWhiteSpace($nombre)) { $cacheFoto["cod:" + $cod2] = ""; return "" }
    }
    if ([string]::IsNullOrWhiteSpace($nombre)) { return "" }
    $nombre = $nombre.Trim()
    if ($cacheFoto.ContainsKey($nombre)) { return $cacheFoto[$nombre] }

    $ruta = $null
    if (Test-Path -LiteralPath $nombre) {
      $ruta = $nombre                              # ruta completa
    } else {
      $cand = Join-Path $dirFotos $nombre
      if (Test-Path -LiteralPath $cand) {
        $ruta = $cand
      } else {
        foreach ($ext in @(".jpg",".jpeg",".png",".webp")) {   # sin extension
          $c2 = Join-Path $dirFotos ($nombre + $ext)
          if (Test-Path -LiteralPath $c2) { $ruta = $c2; break }
        }
      }
    }
    if ($null -eq $ruta) {
      # Hay un nombre escrito en la columna FOTO pero no existe el archivo:
      # o es un error de digitacion, o quedo texto que no es una foto.
      # OJO: aqui va Write-Host y no una cadena suelta. Cualquier salida sin capturar
      # dentro de una funcion se suma al valor de retorno y termina metida en el JSON.
      Write-Host ("  aviso: en la columna FOTO dice '" + $nombre + "' pero no hay ese archivo en la carpeta Fotos")
      $cacheFoto[$nombre] = ""
      return ""
    }

    try {
      $img = [System.Drawing.Image]::FromFile($ruta)
      $anchoMax = 560
      $w = $img.Width; $h = $img.Height
      if ($w -gt $anchoMax) { $h = [int][math]::Round($h * $anchoMax / $w); $w = $anchoMax }
      $bmp = New-Object System.Drawing.Bitmap($w, $h)
      $g = [System.Drawing.Graphics]::FromImage($bmp)
      $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
      $g.DrawImage($img, 0, 0, $w, $h)
      $cod = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq "image/jpeg" }
      $par = New-Object System.Drawing.Imaging.EncoderParameters(1)
      $par.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, 72L)
      $ms = New-Object System.IO.MemoryStream
      $bmp.Save($ms, $cod, $par)
      $uri = "data:image/jpeg;base64," + [Convert]::ToBase64String($ms.ToArray())
      $script:pesoFotos += $uri.Length
      $g.Dispose(); $bmp.Dispose(); $ms.Dispose(); $img.Dispose()
      $cacheFoto[$nombre] = $uri
      return $uri
    } catch {
      Write-Host ("  aviso: no se pudo leer la foto '" + $nombre + "' (" + $_.Exception.Message + ")")
      $cacheFoto[$nombre] = ""
      return ""
    }
  }

  # ---- armar el JSON a mano (ConvertTo-Json de PS 5.1 destroza los arreglos anidados) ----
  # Fecha en que Sergio guardo por ultima vez el libro que alimenta esto.
  # Es lo que de verdad le interesa saber: no cuando corrio el proceso, sino
  # hasta cuando llegan los datos que esta viendo.
  $guardadoFuente = ($encontrados | Sort-Object LastWriteTime -Descending | Select-Object -First 1).LastWriteTime
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.Append('{"generado":"'); [void]$sb.Append((Get-Date -Format "yyyy-MM-dd"))
  [void]$sb.Append('","fuente":"'); [void]$sb.Append($guardadoFuente.ToString("yyyy-MM-dd HH:mm"))
  [void]$sb.Append('","corrida":"'); [void]$sb.Append((Get-Date -Format "yyyy-MM-dd HH:mm"))
  [void]$sb.Append('","recetas":[')
  $primero = $true
  foreach ($cod in ($ing.Keys | Sort-Object)) {
    $m = $meta[$cod]; $b = $base[$cod]; $nom = $hdr[$cod]
    if ($null -ne $m -and $m.nom -ne "") { $nom = $m.nom }
    if (-not $primero) { [void]$sb.Append(',') }
    $primero = $false
    [void]$sb.Append('{"c":"');   [void]$sb.Append((Esc $cod))
    [void]$sb.Append('","n":"');  [void]$sb.Append((Esc $nom))
    [void]$sb.Append('","um":"'); [void]$sb.Append((Esc $(if($m){$m.um}else{""})))
    [void]$sb.Append('","rd":');  [void]$sb.Append($(if($m){[math]::Round($m.rend,3)}else{0}))
    [void]$sb.Append(',"cs":');   [void]$sb.Append($(if($m){[math]::Round($m.cost,2)}else{0}))
    [void]$sb.Append(',"cat":"'); [void]$sb.Append((Esc $(if($b){$b.cat}else{""})))
    [void]$sb.Append('","lb":"'); [void]$sb.Append((Esc $(if($b){$b.libro}else{""})))
    [void]$sb.Append('","mp":"'); [void]$sb.Append((Esc $(if($b){$b.met}else{""})))
    [void]$sb.Append('","ut":"'); [void]$sb.Append((Esc $(if($b){$b.ute}else{""})))
    [void]$sb.Append('","mn":"'); [void]$sb.Append((Esc $(if($b){$b.men}else{""})))
    # alergenos marcados, separados por "|" — vacio si la receta no tiene ninguno
    [void]$sb.Append('","al":"'); [void]$sb.Append((Esc $(if($b){$b.ale}else{""})))
    # el POR QUE de cada marca, tal como quedo escrito en el comentario de la celda
    [void]$sb.Append('","an":"'); [void]$sb.Append((Esc $(if($b){$b.ane}else{""})))
    [void]$sb.Append('","fo":"'); [void]$sb.Append($(if($b){ FotoDataUri $b.foto $cod }else{ FotoDataUri "" $cod }))
    [void]$sb.Append('","el":"'); [void]$sb.Append((Esc $(if($b){$b.el}else{""})))
    [void]$sb.Append('","ap":"'); [void]$sb.Append((Esc $(if($b){$b.ap}else{""})))
    [void]$sb.Append('","pa":"'); [void]$sb.Append((Esc $(if($b){$b.pa}else{""})))
    [void]$sb.Append('","i":[')
    $p2 = $true
    foreach ($x in $ing[$cod]) {
      if (-not $p2) { [void]$sb.Append(',') }
      $p2 = $false
      $g = GramosLinea $x.a $x.u $x.q
      [void]$sb.Append('["'); [void]$sb.Append((Esc $x.a))
      [void]$sb.Append('","'); [void]$sb.Append((Esc $x.u))
      [void]$sb.Append('",');  [void]$sb.Append([math]::Round($x.q,4))
      [void]$sb.Append(',');   [void]$sb.Append([math]::Round($x.c,2))
      [void]$sb.Append(',');   [void]$sb.Append($(if ($null -eq $g) { "null" } else { [math]::Round($g,3) }))
      [void]$sb.Append(']')
    }
    [void]$sb.Append(']}')
  }
  [void]$sb.Append(']')

  # El catalogo de codigos va aparte y no repetido en cada linea: es un diccionario
  # nombre normalizado -> [codigo, nombre del grupo]. Con el se ordenan las listas
  # consolidadas por grupo y se muestra el codigo al lado del articulo.
  [void]$sb.Append(',"arts":{')
  $p3 = $true
  foreach ($k in ($codArt.Keys | Sort-Object)) {
    if (-not $p3) { [void]$sb.Append(',') }
    $p3 = $false
    [void]$sb.Append('"'); [void]$sb.Append((Esc (NormEnc $k))); [void]$sb.Append('":["')
    [void]$sb.Append((Esc $codArt[$k].cod)); [void]$sb.Append('","')
    [void]$sb.Append((Esc $codArt[$k].gru)); [void]$sb.Append('"]')
  }
  [void]$sb.Append('}}')
  $json = $sb.ToString()

  # ---- la version para operarios: sin un solo costo adentro ----
  # No basta con esconder el interruptor en pantalla: los numeros viajan dentro
  # del archivo que descarga el navegador y cualquiera que abra las herramientas
  # de desarrollo los ve. Aqui se ponen en cero ANTES de escribir el archivo,
  # asi que el operario recibe una pagina que no los tiene.
  #   "cs":NNN  -> el costo total de la receta
  #   ["ART","UM",cant,costo,gramos] -> el cuarto elemento de cada linea
  $jsonOp = $json -replace '"cs":-?[0-9.]+', '"cs":0'
  # Hay nombres con comillas adentro -PORTACOMIDA SIN DIVISIONES 8" ECOLOGICOS-
  # que en el JSON van escapadas. Un patron de "todo menos comilla" se corta ahi
  # y esa linea se queda con su costo. La barra se arma aparte porque escrita
  # literal se pierde al pasar por las capas de comillas.
  $bs = [char]92
  $cad = '(?:[^"' + $bs + $bs + ']|' + $bs + $bs + '.)*'
  $patron = '(\["' + $cad + '","' + $cad + '",-?[0-9.]+),-?[0-9.]+,'
  $jsonOp = $jsonOp -replace $patron, '$1,0,'

  # Y se COMPRUEBA que de verdad no quedo ninguno. Un reemplazo que falle en
  # silencio seria peor que no hacerlo: se estaria entregando a los operarios
  # una pagina que uno cree limpia y no lo esta. Si queda un solo costo, no se
  # escribe el archivo del operario y la corrida falla de frente.
  $comp = $jsonOp | ConvertFrom-Json
  $fugas = 0
  foreach ($r in $comp.recetas) {
    if ([double]$r.cs -ne 0) { $fugas++ }
    foreach ($l in $r.i) { if ($null -ne $l[3] -and [double]$l[3] -ne 0) { $fugas++ } }
  }
  if ($fugas -gt 0) {
    throw ("La version para operarios quedo con " + $fugas + " costos adentro. No se publica.")
  }

  # ---- huella del contenido, ignorando la fecha de generacion ----
  # La huella ignora las fechas: si no, toda corrida saldria distinta
  $paraHash = $json -replace '"generado":"[^"]*"', ''
  $paraHash = $paraHash -replace '"fuente":"[^"]*"', ''
  $paraHash = $paraHash -replace '"corrida":"[^"]*"', ''
  # La plantilla tambien entra en la huella. Antes solo contaban los datos, asi
  # que una mejora del aplicativo sin cambio de recetas salia SIN-CAMBIOS y no
  # se publicaba nunca: habia que borrar el archivo del hash a mano.
  $tplFn = Join-Path $raiz "plantilla.html"
  if (Test-Path $tplFn) { $paraHash += [System.IO.File]::ReadAllText($tplFn, [System.Text.Encoding]::UTF8) }
  $md5 = [System.Security.Cryptography.MD5]::Create()
  $hash = [BitConverter]::ToString($md5.ComputeHash([Text.Encoding]::UTF8.GetBytes($paraHash))).Replace("-","")
  $hashPrevio = ""
  if (Test-Path $hashFn) { $hashPrevio = (Get-Content $hashFn -Raw).Trim() }

  $conMetodo = ($ing.Keys | Where-Object { $null -ne $base[$_] -and $base[$_].met -ne "" }).Count
  $lineas = 0; foreach ($k in $ing.Keys) { $lineas += $ing[$k].Count }

  if ($rescatadas -gt 0) {
    "  {0} recetas con metodo se reconectaron POR NOMBRE (su columna FORMULA daba #N/A)" -f $rescatadas
  }
  if ($huerfanas.Count -gt 0) {
    "  {0} recetas tienen metodo escrito pero no se pudo emparejar con ninguna formula:" -f $huerfanas.Count
    foreach ($h in ($huerfanas | Sort-Object -Unique)) { "     - " + $h }
  }

  "  costos: {0} de costo estandar, {1} de ultima compra" -f $costoEstandar, $costoDeUltimaCompra
  $sinCosto = 0
  foreach ($k in $ing.Keys) { foreach ($x in $ing[$k]) { if ($x.c -le 0) { $sinCosto++ } } }
  if ($lineas -gt 0 -and $sinCosto -gt ($lineas * 0.5)) {
    throw ("La mitad o mas de las lineas quedaron sin costo (" + $sinCosto + " de " + $lineas + "). Revisa las columnas de costo del export. No se publica.")
  }

  $conFoto = ($cacheFoto.Values | Where-Object { $_ -ne "" }).Count
  # alergenos: revisadas = las que tienen la fila diligenciada en BASE (aunque
  # salgan sin ninguno); conAlergeno = las que declaran al menos uno
  $aleRevisadas = 0; $aleConAlguno = 0
  foreach ($b in $base.Values) {
    if ($b.ale -ne "") { $aleRevisadas++; if ($b.ale -ne "-") { $aleConAlguno++ } }
  }
  "recetas={0} lineas={1} conMetodo={2} conFoto={3} pesoFotos={4}KB alergenosRevisados={5} conAlergeno={6}" -f `
    $ing.Count, $lineas, $conMetodo, $conFoto, [math]::Round($pesoFotos/1KB,0), $aleRevisadas, $aleConAlguno

  if ($hash -eq $hashPrevio -and (Test-Path $salida)) {
    "ESTADO=SIN-CAMBIOS"
    exit 0
  }

  # ---- freno de mano: caida brusca contra la corrida anterior ----
  # Si Sergio esta editando el libro y la corrida lo agarra a medio camino, las cifras
  # se desploman. Antes de eso se prefiere NO publicar y avisar: el libro que ven en la
  # cocina no puede quedar mutilado por un guardado a destiempo.
  $conteoFn = Join-Path $raiz "ultimo conteo.txt"
  if (Test-Path $conteoFn) {
    $previo = @{}
    foreach ($linea in (Get-Content $conteoFn)) {
      $par = $linea -split '=', 2
      if ($par.Count -eq 2) { $previo[$par[0].Trim()] = [int]$par[1].Trim() }
    }
    $alertas = @()
    if ($previo.ContainsKey("lineas") -and $previo["lineas"] -gt 0 -and $lineas -lt ($previo["lineas"] * 0.85)) {
      $alertas += ("lineas de ingrediente: " + $previo["lineas"] + " -> " + $lineas)
    }
    if ($previo.ContainsKey("conMetodo") -and $previo["conMetodo"] -gt 0 -and $conMetodo -lt ($previo["conMetodo"] * 0.7)) {
      $alertas += ("recetas con metodo: " + $previo["conMetodo"] + " -> " + $conMetodo)
    }
    if ($previo.ContainsKey("recetas") -and $previo["recetas"] -gt 0 -and $ing.Count -lt ($previo["recetas"] * 0.9)) {
      $alertas += ("recetas: " + $previo["recetas"] + " -> " + $ing.Count)
    }
    if ($alertas.Count -gt 0) {
      "CAIDA BRUSCA respecto a la corrida anterior:"
      foreach ($a in $alertas) { "  - " + $a }
      "Lo mas probable: el libro se guardo a medias o se esta editando ahora."
      "No se toco el archivo publicado. Revisa el Excel y vuelve a correr."
      "ESTADO=REVISAR"
      exit 2
    }
  }

  # ---- inyectar en la plantilla ----
  $tpl = [System.IO.File]::ReadAllText((Join-Path $raiz "plantilla.html"), [System.Text.Encoding]::UTF8)
  if ($tpl -notmatch '__DATOS__') { throw "La plantilla no tiene el marcador __DATOS__." }
  # La plantilla se arma dos veces: una con los costos (el administrador) y
  # otra sin ellos (los operarios). Solo cambian los datos y el perfil; todo
  # lo demas -la libreria del PDF, el logo- es identico, asi que se sustituye
  # una sola vez y despues se derivan las dos paginas.
  $base0 = $tpl

  # Libreria para generar el PDF de una ficha desde el propio navegador.
  # Se incrusta como TEXTO, no como data-uri: asi pesa 357 KB en vez de 476.
  $pdfFn = Join-Path $raiz "jspdf.min.js"
  if (Test-Path $pdfFn) {
    $libPdf = [System.IO.File]::ReadAllText($pdfFn, [System.Text.Encoding]::UTF8)
    $base0 = $base0.Replace('__JSPDF__', ($libPdf -replace '</script>', '<\/script>'))
  } else {
    "  aviso: falta jspdf.min.js, el boton Compartir no podra armar el PDF"
    $base0 = $base0.Replace('__JSPDF__', '')
  }

  $logoFn = Join-Path $raiz "logo.txt"
  if (Test-Path $logoFn) {
    $base0 = $base0.Replace('__LOGO__', ([System.IO.File]::ReadAllText($logoFn, [System.Text.Encoding]::UTF8)).Trim())
  } else {
    $base0 = $base0.Replace('__LOGO__', '')
  }

  $html = $base0.Replace('__DATOS__', ($json   -replace '</','<\/')).Replace('__PERFIL__', "admin")
  $htmlOp = $base0.Replace('__DATOS__', ($jsonOp -replace '</','<\/')).Replace('__PERFIL__', "operario")

  [System.IO.File]::WriteAllText($salida, $html, (New-Object System.Text.UTF8Encoding($false)))
  [System.IO.File]::WriteAllText($salidaOp, $htmlOp, (New-Object System.Text.UTF8Encoding($false)))
  # Con -SinPublicar NO se deja la huella: si quedara, la siguiente corrida de
  # verdad diria SIN-CAMBIOS y el cambio no saldria nunca a Railway.
  if (-not $SinPublicar) {
    [System.IO.File]::WriteAllText($hashFn, $hash, (New-Object System.Text.UTF8Encoding($false)))
  }

  # Copia al repositorio, si existe. Sin esto la version de Railway se queda
  # atras sin que se note: el generador vive en OneDrive y el repo en Proyectos.
  $repo = "C:\Users\SergioValencia\Proyectos\fichas-tecnicas-caujaral"
  if (Test-Path $repo) {
    [System.IO.File]::WriteAllText((Join-Path $repo "Fichas Tecnicas Caujaral.html"), $html, (New-Object System.Text.UTF8Encoding($false)))
    [System.IO.File]::WriteAllText((Join-Path $repo "Fichas Tecnicas Caujaral - operarios.html"), $htmlOp, (New-Object System.Text.UTF8Encoding($false)))
    Copy-Item (Join-Path $raiz "plantilla.html") (Join-Path $repo "plantilla.html") -Force
    Copy-Item (Join-Path $raiz "Generar Fichas Tecnicas.ps1") (Join-Path $repo "Generar Fichas Tecnicas.ps1") -Force
    if (Test-Path $eqFn) { Copy-Item $eqFn (Join-Path $repo "Equivalencias UND.csv") -Force }
    # La tabla de codigos tambien va al repo: sin ella el proceso no se puede
    # reconstruir en otro equipo, que es justo lo que pide la entrega a TI.
    if (Test-Path $cdFn) { Copy-Item $cdFn (Join-Path $repo "Codigos articulos.csv") -Force }

    # Publicar en la web. Decision de Sergio del 06/08/2026: que cada cambio del
    # libro salga solo, sin tener que empujarlo a mano. Railway redespliega al
    # detectar el push. Si algo falla aqui NO se tumba la corrida: la pagina ya
    # quedo generada y el artefacto se publica igual.
    # git escribe avisos inofensivos por stderr ("LF will be replaced by CRLF").
    # Con ErrorActionPreference en Stop, PowerShell los convierte en excepcion y
    # abortaba la publicacion sin razon. Aqui se baja a Continue a proposito.
    $erroresAntes = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
      $tieneRemoto = $false
      $remotos = & git -C $repo remote 2>$null
      if ($LASTEXITCODE -eq 0 -and $remotos) { $tieneRemoto = $true }

      if ($SinPublicar) {
        "  -SinPublicar: la pagina quedo generada y copiada al repo, SIN commit ni push"
      } elseif (-not $tieneRemoto) {
        "  repositorio sin remoto todavia: no se publica en la web"
      } else {
        & git -C $repo add -A 2>&1 | Out-Null
        $pendiente = & git -C $repo status --porcelain 2>$null
        # Commits hechos que NO alcanzaron a subir (el push fallo por la red).
        # Sin esto quedaban varados para siempre: la carpeta ya estaba limpia,
        # asi que la corrida siguiente decia "sin cambios" y nunca reintentaba,
        # y Railway seguia sirviendo una version vieja sin que nada avisara.
        $varados = 0
        $cuenta = & git -C $repo rev-list --count "@{u}..HEAD" 2>$null
        if ($LASTEXITCODE -eq 0 -and $cuenta) { $varados = [int]$cuenta }

        if (-not $pendiente -and $varados -gt 0) {
          "  hay {0} commit(s) sin subir de una corrida anterior: se reintenta el push" -f $varados
          $salidaPush = & git -C $repo push 2>&1
          if ($LASTEXITCODE -eq 0) {
            "  publicado en la web: lo que estaba pendiente ya subio"
          } else {
            "  aviso: el push volvio a fallar. Siguen {0} commit(s) pendientes." -f $varados
            foreach ($l in $salidaPush) { "     " + $l }
          }
        } elseif (-not $pendiente) {
          "  repositorio sin cambios: no hay nada que publicar"
        } else {
          $mensaje = "Actualizacion del libro de recetas " + (Get-Date -Format "yyyy-MM-dd HH:mm") +
                     " - " + $ing.Count + " recetas, " + $conMetodo + " con metodo"
          & git -C $repo -c user.name="Sergio Valencia" -c user.email="svalencia536@gmail.com" commit -m $mensaje 2>&1 | Out-Null
          $salidaPush = & git -C $repo push 2>&1
          if ($LASTEXITCODE -eq 0) {
            "  publicado en la web: commit y push hechos, Railway redespliega solo"
          } else {
            "  aviso: el commit quedo hecho pero el push fallo. Queda pendiente de subir."
            foreach ($l in $salidaPush) { "     " + $l }
          }
        }
      }
    } catch {
      "  aviso: no se pudo publicar en la web ({0}). La pagina si quedo generada." -f $_.Exception.Message
    } finally {
      $ErrorActionPreference = $erroresAntes
    }
  }
  # se guardan las cifras de esta corrida para comparar en la siguiente
  $conteoFn = Join-Path $raiz "ultimo conteo.txt"
  $lineasConteo = @(
    ("recetas=" + $ing.Count),
    ("lineas=" + $lineas),
    ("conMetodo=" + $conMetodo)
  )
  if (-not $SinPublicar) {
    [System.IO.File]::WriteAllLines($conteoFn, $lineasConteo, (New-Object System.Text.UTF8Encoding($false)))
    # marca de los archivos fuente, para la salida temprana de la proxima corrida
    [System.IO.File]::WriteAllText($fuenteFn, $marcaActual, (New-Object System.Text.UTF8Encoding($false)))
  }

  "archivo={0}" -f $salida
  "ESTADO=ACTUALIZADO"
  exit 0
}
catch {
  "ERROR: {0}" -f $_.Exception.Message
  "ESTADO=ERROR"
  exit 1
}
