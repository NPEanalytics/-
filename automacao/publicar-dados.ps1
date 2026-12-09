# Publicador automático do Dashboard NPE Vale
# Lê as planilhas do PC, gera dados.json e ativos_prioritarios.json (no mesmo formato do botão
# "Exportar" do site) e envia para o GitHub (NPEanalytics/-, branch main). O site publicado e
# quem estiver com o painel aberto recebem os dados novos sozinhos.
#
# Lê o .xlsx/.xlsm direto (não precisa abrir o Excel).
#
# Uso (Windows PowerShell 5.1):
#   configurar.cmd                -> escolhe as planilhas, guarda o token e agenda a cada 15 min
#   publicar-dados.ps1 -Teste     -> só gera os arquivos em %LOCALAPPDATA%\DashboardNPE\saida
#   publicar-dados.ps1 -Forcar    -> publica mesmo sem mudança na planilha
#   publicar-dados.ps1 -Remover   -> apaga o agendamento, o token e a configuração
param([switch]$Configurar, [switch]$Teste, [switch]$Forcar, [switch]$Remover)

$ErrorActionPreference = 'Stop'
$Repo   = 'NPEanalytics/-'
$Branch = 'main'
$Tarefa = 'Dashboard NPE - publicar dados'
$Pasta  = Join-Path $env:LOCALAPPDATA 'DashboardNPE'
$CfgArq = Join-Path $Pasta 'config.json'
$TokArq = Join-Path $Pasta 'token.xml'
$LogArq = Join-Path $Pasta 'publicar.log'
$Abas   = @('Execucao Diaria','Registro Impactos','Efetivo','Wrench Time','Fato Tintas','Dim Tintas','Dim Misturas','Dim Sistemas','Carteira Atividades','Meta Mensal','Tabela Wrench Time','Sites')
$Inv    = [Globalization.CultureInfo]::InvariantCulture
$Utf8   = New-Object Text.UTF8Encoding $false
Add-Type -AssemblyName System.Web
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$NsRel  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

if (-not (Test-Path $Pasta)) { New-Item -ItemType Directory -Path $Pasta | Out-Null }

function Log([string]$m) {
  $l = (Get-Date).ToString('dd/MM/yyyy HH:mm:ss') + '  ' + $m
  Write-Host $l
  Add-Content -Path $LogArq -Value $l -Encoding UTF8
}

# ---------- JSON (escrito à mão para controlar o formato) ----------
function JStr($s) { [System.Web.HttpUtility]::JavaScriptStringEncode([string]$s, $true) }
function JVal($v) {
  if ($null -eq $v) { return 'null' }
  if ($v -is [string]) { return (JStr $v) }
  if ($v -is [bool]) { if ($v) { return 'true' } else { return 'false' } }
  if ($v -is [double] -or $v -is [single] -or $v -is [decimal]) {
    $d = [double]$v
    if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return 'null' }
    # menor forma que volta ao mesmo número (igual ao JavaScript); o 'R' do .NET Framework às vezes põe 17 dígitos
    foreach ($pr in 15, 16, 17) { $t = $d.ToString('G' + $pr, $Inv); if ([double]::Parse($t, $Inv) -eq $d) { return $t } }
    return $d.ToString('R', $Inv)
  }
  if ($v -is [int]) { return 'null' }   # no Excel, Int32 em Value2 é código de erro (#N/D, #REF!...)
  if ($v -is [datetime]) { return (JStr $v.ToString('yyyy-MM-dd')) }
  return (JStr ([string]$v))
}

# ---------- Leitura do .xlsx sem Excel (equivale a sheet_to_json header:1, raw:true, defval:null) ----------
function XmlDe($zip, [string]$nome) {
  $e = $zip.GetEntry($nome)
  if (-not $e) { return $null }
  $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
  try { $x = New-Object Xml.XmlDocument; $x.XmlResolver = $null; $x.LoadXml($sr.ReadToEnd()); return $x } finally { $sr.Close() }
}
function Desesc([string]$s) {
  if ($s.IndexOf('_x') -lt 0) { return $s }
  [regex]::Replace($s, '_x([0-9A-Fa-f]{4})_', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })
}
function TextoSi($si) {
  $sb = New-Object Text.StringBuilder
  foreach ($n in $si.ChildNodes) {
    if ($n.LocalName -eq 't') { [void]$sb.Append($n.InnerText) }
    elseif ($n.LocalName -eq 'r') { foreach ($m in $n.ChildNodes) { if ($m.LocalName -eq 't') { [void]$sb.Append($m.InnerText) } } }
  }
  return (Desesc $sb.ToString())
}
function Ref([string]$r) {   # "B12" -> @(12, 2)
  $c = 0; $i = 0
  while ($i -lt $r.Length -and [char]::IsLetter($r[$i])) { $c = $c * 26 + ([int][char]::ToUpper($r[$i]) - 64); $i++ }
  $l = 0; if ($i -lt $r.Length) { [void][int]::TryParse($r.Substring($i), [ref]$l) }
  return @($l, $c)
}
function LerFolha($x, $ss) {
  $lin = New-Object System.Collections.Generic.List[object]
  if (-not $x) { return ,$lin }
  $dados = $null; $dim = $null
  foreach ($n in $x.DocumentElement.ChildNodes) { if ($n.LocalName -eq 'sheetData') { $dados = $n } elseif ($n.LocalName -eq 'dimension') { $dim = $n.GetAttribute('ref') } }
  if (-not $dados) { return ,$lin }
  $cel = New-Object System.Collections.Generic.List[object]
  $r0 = [int]::MaxValue; $r1 = 0; $c0 = [int]::MaxValue; $c1 = 0; $rAuto = 0
  foreach ($row in $dados.ChildNodes) {
    if ($row.LocalName -ne 'row') { continue }
    $ra = $row.GetAttribute('r'); if ($ra) { $rn = [int]$ra } else { $rn = $rAuto + 1 }; $rAuto = $rn; $cAuto = 0
    foreach ($c in $row.ChildNodes) {
      if ($c.LocalName -ne 'c') { continue }
      $ca = $c.GetAttribute('r'); if ($ca) { $cn = (Ref $ca)[1] } else { $cn = $cAuto + 1 }; $cAuto = $cn
      $tp = $c.GetAttribute('t'); $v = $null; $vt = $null; $is = $null
      foreach ($k in $c.ChildNodes) { if ($k.LocalName -eq 'v') { $vt = $k.InnerText } elseif ($k.LocalName -eq 'is') { $is = $k } }
      if ($tp -eq 's') { if ($null -ne $vt) { $v = $ss[[int]$vt] } }
      elseif ($tp -eq 'inlineStr') { if ($is) { $v = TextoSi $is } }
      elseif ($tp -eq 'str') { if ($null -ne $vt) { $v = Desesc $vt } }
      elseif ($tp -eq 'b') { if ($null -ne $vt) { $v = ($vt -eq '1') } }
      elseif ($tp -eq 'e') { $v = $null }
      elseif ($tp -eq 'd') { $v = $vt }
      elseif ($null -ne $vt -and $vt -ne '') { $v = [double]::Parse($vt, [Globalization.NumberStyles]::Float, $Inv) }
      if ($null -eq $v) { continue }
      if ($rn -lt $r0) { $r0 = $rn }; if ($rn -gt $r1) { $r1 = $rn }; if ($cn -lt $c0) { $c0 = $cn }; if ($cn -gt $c1) { $c1 = $cn }
      $cel.Add(@($rn, $cn, $v))
    }
  }
  if (-not $cel.Count) { return ,$lin }
  if ($dim) {   # área declarada da aba (como o SheetJS), sem aceitar áreas absurdas
    $pp = $dim.Split(':'); $a = Ref $pp[0]; if ($pp.Length -gt 1) { $b = Ref $pp[1] } else { $b = $a }
    if ($a[0] -gt 0 -and $a[1] -gt 0) { $r0 = [math]::Min($r0, $a[0]); $c0 = [math]::Min($c0, $a[1]) }
    if ($b[0] -ge $r1 -and $b[0] -le $r1 + 1000) { $r1 = $b[0] }
    if ($b[1] -ge $c1 -and $b[1] -le $c1 + 50) { $c1 = $b[1] }
  }
  $nc = $c1 - $c0 + 1; $mapa = @{}
  foreach ($e in $cel) { $ri = $e[0]; if (-not $mapa.ContainsKey($ri)) { $mapa[$ri] = New-Object object[] $nc }; $mapa[$ri][$e[1] - $c0] = $e[2] }
  for ($r = $r0; $r -le $r1; $r++) { if ($mapa.ContainsKey($r)) { $lin.Add($mapa[$r]) } else { $lin.Add((New-Object object[] $nc)) } }
  return ,$lin
}
function LerXlsx([string]$arq) {
  # copia antes de ler: funciona com a planilha aberta no Excel e nunca altera o original
  $t = Join-Path $env:TEMP ('dashnpe_' + [guid]::NewGuid().ToString('N') + '.zip')
  Copy-Item -LiteralPath $arq -Destination $t
  $zip = $null
  try {
    $zip = [IO.Compression.ZipFile]::OpenRead($t)
    $wbx = XmlDe $zip 'xl/workbook.xml'
    if (-not $wbx) { throw 'não é um .xlsx/.xlsm válido (salve como Pasta de Trabalho do Excel)' }
    $rels = @{}; $rx = XmlDe $zip 'xl/_rels/workbook.xml.rels'
    foreach ($r in $rx.DocumentElement.ChildNodes) { if ($r.LocalName -eq 'Relationship') { $rels[$r.GetAttribute('Id')] = $r.GetAttribute('Target') } }
    $ss = New-Object System.Collections.Generic.List[string]
    $sx = XmlDe $zip 'xl/sharedStrings.xml'
    if ($sx) { foreach ($si in $sx.DocumentElement.ChildNodes) { if ($si.LocalName -eq 'si') { $ss.Add((TextoSi $si)) } } }
    $nomes = New-Object System.Collections.Generic.List[string]; $abas = @{}
    foreach ($sh in $wbx.SelectNodes("//*[local-name()='sheet']")) {
      $nome = $sh.GetAttribute('name'); $alvo = [string]$rels[$sh.GetAttribute('id', $NsRel)]
      if ($alvo.StartsWith('/')) { $alvo = $alvo.Substring(1) } else { $alvo = 'xl/' + $alvo }
      $nomes.Add($nome); $abas[$nome] = LerFolha (XmlDe $zip $alvo) $ss
    }
    return @{ nomes = $nomes; abas = $abas }
  } finally {
    if ($zip) { $zip.Dispose() }
    Remove-Item -LiteralPath $t -ErrorAction SilentlyContinue
  }
}
function LerAba($wb, [string]$nome, [bool]$tirarVazias) {
  $todas = $wb.abas[$nome]
  if (-not $tirarVazias) { return ,$todas }
  $lin = New-Object System.Collections.Generic.List[object]
  foreach ($row in $todas) { foreach ($x in $row) { if ($null -ne $x) { $lin.Add($row); break } } }
  return ,$lin
}

function JLinhas($linhas) {
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('[')
  for ($i = 0; $i -lt $linhas.Count; $i++) {
    if ($i) { [void]$sb.Append(',') }
    [void]$sb.Append('[')
    $row = $linhas[$i]
    for ($j = 0; $j -lt $row.Length; $j++) { if ($j) { [void]$sb.Append(',') }; [void]$sb.Append((JVal $row[$j])) }
    [void]$sb.Append(']')
  }
  [void]$sb.Append(']')
  return $sb.ToString()
}

# ---------- Mesmas regras do site para os ativos prioritários (parsePri, num, iso) ----------
function Num($v) {
  if ($v -is [double]) { return $v }
  $s = ([string]$v)
  $k = $s.IndexOf(','); if ($k -ge 0) { $s = $s.Substring(0, $k) + '.' + $s.Substring($k + 1) }
  $m = [regex]::Match($s, '^\s*[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?')
  if ($m.Success) { return [double]::Parse($m.Value.Trim(), $Inv) }
  return 0.0
}
function Iso($v) {
  if ($null -eq $v -or ($v -is [string] -and $v -eq '')) { return $null }
  if ($v -is [double]) {
    $ms = [math]::Floor(($v - 25569) * 86400000 + 0.5)
    return (New-Object DateTime 1970, 1, 1, 0, 0, 0, ([DateTimeKind]::Utc)).AddMilliseconds($ms).ToString('yyyy-MM-dd')
  }
  $s = ([string]$v).Trim()
  $m = [regex]::Match($s, '^(\d{4})-(\d{2})-(\d{2})'); if ($m.Success) { return $m.Value }
  $m = [regex]::Match($s, '^(\d{1,2})/(\d{1,2})/(\d{4})')
  if ($m.Success) { return $m.Groups[3].Value + '-' + $m.Groups[2].Value.PadLeft(2, '0') + '-' + $m.Groups[1].Value.PadLeft(2, '0') }
  return $null
}
function R2([double]$x) { [math]::Round($x, 2, [MidpointRounding]::AwayFromZero) }

function GerarAtivos($wb) {
  $itens = @()
  foreach ($nomeAba in $wb.nomes) {
    $rows = LerAba $wb $nomeAba $false
    $hi = -1
    for ($i = 0; $i -lt $rows.Count; $i++) {
      $b = if ($rows[$i].Length -gt 1) { $rows[$i][1] } else { $null }
      if ($null -ne $b -and ([string]$b).ToUpper().Contains('ESCOPO')) { $hi = $i; break }
    }
    if ($hi -lt 0 -or $hi + 1 -ge $rows.Count) { continue }
    $prim = $rows[$hi + 1]
    $nome = if ($null -ne $prim[0]) { ([string]$prim[0]).Trim() } else { '' }
    if (-not $nome) { continue }
    $med = @(); $n = 0
    for ($i = $hi + 1; $i -lt $rows.Count; $i++) {
      $r = $rows[$i]
      if ($r.Length -lt 6) { continue }
      $a = $r[5]
      if ($null -eq $a -or ($a -is [string] -and $a -eq '')) { continue }
      $d = Iso $r[4]
      $med += [pscustomobject]@{ d = $d; k = $(if ($d) { $d } else { '' }); a = (R2 (Num $a)); i = $n }; $n++
    }
    $med = @($med | Sort-Object -Property @{Expression = 'k'; Ascending = $true}, @{Expression = 'i'; Ascending = $true})
    $p = $nome -split ' - '
    $grupo = if ($p.Count -gt 1) { $p[0].Trim() } else { $nome }
    $jm = ($med | ForEach-Object { '{"d":' + (JVal $_.d) + ',"a":' + (JVal ([double]$_.a)) + '}' }) -join ','
    $itens += '{"aba":' + (JStr $nomeAba) + ',"grupo":' + (JStr $grupo) + ',"nome":' + (JStr $nome) + ',"escopo":' + (JVal (R2 (Num $prim[1]))) + ',"medicoes":[' + $jm + ']}'
  }
  return @{ corpo = '[' + ($itens -join ',') + ']'; n = $itens.Count }
}

function GerarDados($wb) {
  $nomes = @($wb.nomes)
  $faltam = @($Abas | Where-Object { $nomes -notcontains $_ })
  if ($faltam.Count) { throw ('faltam as abas: ' + ($faltam -join ', ')) }
  $partes = @(); $resumo = @()
  foreach ($a in $Abas) {
    $rows = LerAba $wb $a $true
    $partes += (JStr $a) + ':' + (JLinhas $rows)
    $resumo += "$a=$($rows.Count)"
  }
  return @{ corpo = '{' + ($partes -join ',') + '}'; resumo = ($resumo -join ', ') }
}

# ---------- GitHub ----------
function Token {
  if (-not (Test-Path $TokArq)) { throw 'token não configurado: rode configurar.cmd' }
  (New-Object System.Management.Automation.PSCredential 'x', (Import-Clixml $TokArq)).GetNetworkCredential().Password
}
function Cab([string]$tok) {
  @{ Authorization = "Bearer $tok"; Accept = 'application/vnd.github+json'; 'X-GitHub-Api-Version' = '2022-11-28'; 'User-Agent' = 'dashboard-npe-publicador' }
}
function Rede {
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  try { [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials } catch {}
}
function Enviar([string]$caminho, [string]$conteudo, [string]$tok) {
  $h = Cab $tok
  $u = "https://api.github.com/repos/$Repo/contents/$caminho"
  $sha = $null
  try { $sha = (Invoke-RestMethod -Uri ($u + '?ref=' + $Branch) -Headers $h -UseBasicParsing).sha }
  catch { if (-not ($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -eq 404)) { throw } }
  # corpo montado à mão: o ConvertTo-Json do PowerShell 5.1 tem limite de tamanho
  $json = '{"message":' + (JStr "Atualiza $caminho (publicação automática)") + ',"branch":' + (JStr $Branch) +
          ',"content":"' + [Convert]::ToBase64String($Utf8.GetBytes($conteudo)) + '"'
  if ($sha) { $json += ',"sha":' + (JStr $sha) }
  $json += '}'
  $r = Invoke-RestMethod -Method Put -Uri $u -Headers $h -Body $Utf8.GetBytes($json) -ContentType 'application/json; charset=utf-8' -UseBasicParsing
  return $r.commit.sha.Substring(0, 7)
}

function MsgErro($err) {   # junta a explicação que o GitHub manda no corpo da resposta
  $m = $err.Exception.Message
  try {
    $resp = $err.Exception.Response
    if ($resp) {
      $sr = New-Object IO.StreamReader($resp.GetResponseStream()); $b = $sr.ReadToEnd(); $sr.Close()
      $j = $b | ConvertFrom-Json
      if ($j.message) { $m += ' | GitHub: ' + $j.message }
    }
  } catch {}
  if ($m -match '\(403\)|\(404\)') { $m += ' | Confira o token: dono NPEanalytics, repositório NPEanalytics/-, Contents: Read and write e, se pedido, aprovado pela organização.' }
  return $m
}
function Hash([string]$s) {
  $sha = [Security.Cryptography.SHA256]::Create()
  ([BitConverter]::ToString($sha.ComputeHash($Utf8.GetBytes($s)))).Replace('-', '')
}
function LerCfg {
  if (Test-Path $CfgArq) { return (Get-Content -Raw -Encoding UTF8 $CfgArq | ConvertFrom-Json) }
  return $null
}
function SalvarCfg($c) { [IO.File]::WriteAllText($CfgArq, ($c | ConvertTo-Json), $Utf8) }

function EscolherArquivo([string]$titulo, [string]$atual) {
  try {
    Add-Type -AssemblyName System.Windows.Forms
    $d = New-Object System.Windows.Forms.OpenFileDialog
    $d.Title = $titulo; $d.Filter = 'Planilhas Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm'
    if ($atual -and (Test-Path $atual)) { $d.InitialDirectory = Split-Path $atual }
    if ($d.ShowDialog() -eq 'OK') { return $d.FileName }
  } catch {}
  $r = Read-Host "$titulo (caminho completo; Enter mantém '$atual')"
  if ($r) { return $r.Trim('"') } else { return $atual }
}

# ================= Remover =================
if ($Remover) {
  try { Unregister-ScheduledTask -TaskName $Tarefa -Confirm:$false } catch {}
  Remove-Item -LiteralPath $TokArq, $CfgArq, (Join-Path $Pasta 'rodar-oculto.vbs') -ErrorAction SilentlyContinue
  Write-Host 'Agendamento, token e configuração removidos.'
  return
}

# ================= Configurar =================
if ($Configurar) {
  $c = LerCfg
  $dAtual = if ($c) { $c.dados } else { '' }; $aAtual = if ($c) { $c.ativos } else { '' }
  Write-Host "`n1) Escolha a planilha do BI (abas Execucao Diaria, Wrench Time, Efetivo...)."
  $dados = EscolherArquivo 'Planilha do BI (gera dados.json)' $dAtual
  Write-Host "2) Escolha a planilha dos ativos prioritários (uma aba por ativo, com ESCOPO TOTAL PREVISTO)."
  $ativos = EscolherArquivo 'Planilha dos ativos prioritários (gera ativos_prioritarios.json)' $aAtual
  foreach ($f in @($dados, $ativos)) { if (-not (Test-Path -LiteralPath $f)) { throw "arquivo não encontrado: $f" } }

  Write-Host "`n3) Cole o token do GitHub (não aparece na tela). Enter mantém o atual."
  $s = Read-Host -AsSecureString 'Token'
  if ($s.Length -gt 0) { $s | Export-Clixml -Path $TokArq }   # criptografado: só este usuário neste PC lê
  Rede
  $repo = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo" -Headers (Cab (Token)) -UseBasicParsing
  if (-not $repo.permissions.push) { throw 'o token não tem permissão de escrita em NPEanalytics/-' }
  Write-Host 'Token ok, com permissão de escrita.'

  # mesmas planilhas: mantém o controle do que já foi publicado (não republica à toa)
  $mesmo = $c -and $c.dados -eq $dados -and $c.ativos -eq $ativos
  SalvarCfg ([pscustomobject]@{ dados = $dados; ativos = $ativos
    dadosData = $(if ($mesmo) { $c.dadosData } else { '' }); ativosData = $(if ($mesmo) { $c.ativosData } else { '' })
    dadosHash = $(if ($mesmo) { $c.dadosHash } else { '' }); ativosHash = $(if ($mesmo) { $c.ativosHash } else { '' }) })

  $dest = Join-Path $Pasta 'publicar-dados.ps1'
  if ($PSCommandPath -ne $dest) { Copy-Item -LiteralPath $PSCommandPath -Destination $dest -Force }
  # o agendamento chama um .vbs que abre o PowerShell totalmente oculto (sem a janela piscando a cada 15 min)
  $vbs = Join-Path $Pasta 'rodar-oculto.vbs'
  $cmd = 'powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File ""' + $dest + '""'
  [IO.File]::WriteAllText($vbs, ('CreateObject("WScript.Shell").Run "' + $cmd + '", 0, True' + "`r`n"), [Text.Encoding]::Default)
  $acao = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument "//B //NoLogo `"$vbs`""
  $gat  = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 15) -RepetitionDuration (New-TimeSpan -Days 3650)
  $conf = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 15)
  Register-ScheduledTask -TaskName $Tarefa -Action $acao -Trigger $gat -Settings $conf -Description 'Publica dados.json e ativos_prioritarios.json do Dashboard NPE Vale no GitHub' -Force | Out-Null
  Write-Host "Agendado: '$Tarefa', a cada 15 minutos enquanto você estiver logado."
  Write-Host "`nGerando um teste (nada é publicado)..."
  $Teste = $true
}

# ================= Rodar =================
$cfg = LerCfg
if (-not $cfg) { Write-Host 'Ainda não configurado: rode configurar.cmd'; exit 1 }

$jobs = @()
foreach ($k in @('dados', 'ativos')) {
  $f = $cfg.$k
  if (-not $f -or -not (Test-Path -LiteralPath $f)) { Log "ERRO: planilha de $k não encontrada: $f"; continue }
  $dt = (Get-Item -LiteralPath $f).LastWriteTimeUtc.ToString('o')
  if (-not $Teste -and -not $Forcar -and $cfg.($k + 'Data') -eq $dt) { continue }   # planilha não mudou
  $jobs += [pscustomobject]@{ k = $k; f = $f; dt = $dt }
}
if (-not $jobs.Count) { exit 0 }

$saidas = @{}
foreach ($j in $jobs) {
  try {
    $wb = LerXlsx $j.f
    if ($j.k -eq 'dados') {
      $g = GerarDados $wb
      $saidas.dados = @{ texto = $g.corpo; hash = (Hash $g.corpo); info = $g.resumo }
    } else {
      $g = GerarAtivos $wb
      if (-not $g.n) { throw 'nenhuma aba com ESCOPO TOTAL PREVISTO' }
      $ger = (Get-Date).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'")
      $txt = '{"fonte":' + (JStr ([IO.Path]::GetFileName($j.f))) + ',"gerado":' + (JStr $ger) + ',"ativos":' + $g.corpo + '}'
      $saidas.ativos = @{ texto = $txt; hash = (Hash $g.corpo); info = "$($g.n) ativos" }
    }
  } catch { Log "ERRO ao ler a planilha de $($j.k): $($_.Exception.Message)" }
}

$arq = @{ dados = 'dados.json'; ativos = 'ativos_prioritarios.json' }
if ($Teste) {
  $out = Join-Path $Pasta 'saida'; if (-not (Test-Path $out)) { New-Item -ItemType Directory -Path $out | Out-Null }
  foreach ($k in $saidas.Keys) { [IO.File]::WriteAllText((Join-Path $out $arq[$k]), $saidas[$k].texto, $Utf8); Log "TESTE $($arq[$k]): $($saidas[$k].info)" }
  Write-Host "Arquivos de teste em: $out"
  exit 0
}

Rede
$tok = Token
foreach ($j in $jobs) {
  $s = $saidas[$j.k]; if (-not $s) { continue }
  try {
    if ($Forcar -or $cfg.($j.k + 'Hash') -ne $s.hash) {
      $c = Enviar $arq[$j.k] $s.texto $tok
      Log "Publicado $($arq[$j.k]) ($($s.info)) commit $c"
    }
    $cfg.($j.k + 'Data') = $j.dt; $cfg.($j.k + 'Hash') = $s.hash
    SalvarCfg $cfg
  } catch { Log "ERRO ao publicar $($arq[$j.k]): $(MsgErro $_)" }
}
