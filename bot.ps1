<#
  Bot de Ofertas para Telegram
  Le as ofertas (do arquivo "ofertas.csv" ou de uma Planilha Google publicada) e publica
  uma por vez no seu canal, respeitando o horario de Brasilia definido em "config.json".

  Uso:
    powershell -ExecutionPolicy Bypass -File bot.ps1                 -> roda sem parar (no seu PC)
    powershell -ExecutionPolicy Bypass -File bot.ps1 -UmaVez         -> publica 1 oferta e sai (servidor/agendador)
    powershell -ExecutionPolicy Bypass -File bot.ps1 -Simular        -> mostra na tela, nao envia
    -IgnorarHorario                                                   -> publica mesmo fora do horario

  Configuracoes vem do config.json e podem ser substituidas por variaveis de ambiente
  (usado no servidor, para o token nao ficar salvo em arquivo):
    TELEGRAM_TOKEN, TELEGRAM_CHAT_ID, OFERTAS_URL
#>
param(
    [switch]$UmaVez,
    [switch]$Simular,
    [switch]$IgnorarHorario
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$pasta = $PSScriptRoot

$arqConfig   = Join-Path $pasta 'config.json'
$arqOfertas  = Join-Path $pasta 'ofertas.csv'
$arqPostadas = Join-Path $pasta 'postadas.txt'

# ---------- configuracao: padrao -> config.json -> variaveis de ambiente ----------
$cfg = @{
    token = ''; chat_id = ''; ofertas_url = ''
    intervalo_minutos = 60; hora_inicio = 8; hora_fim = 22
    repetir_quando_acabar = $false; rodape = ''
}
if (Test-Path $arqConfig) {
    $json = Get-Content $arqConfig -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($p in $json.PSObject.Properties) { $cfg[$p.Name] = $p.Value }
}
if ($env:TELEGRAM_TOKEN)   { $cfg.token = $env:TELEGRAM_TOKEN.Trim() }
if ($env:TELEGRAM_CHAT_ID) { $cfg.chat_id = $env:TELEGRAM_CHAT_ID.Trim() }
if ($env:OFERTAS_URL)      { $cfg.ofertas_url = $env:OFERTAS_URL.Trim() }

if (-not $Simular -and (-not $cfg.token -or $cfg.token -like 'COLE_AQUI*' -or -not $cfg.chat_id)) {
    Write-Host "Falta o token do bot ou o chat_id do canal (config.json ou variaveis TELEGRAM_TOKEN / TELEGRAM_CHAT_ID)." -ForegroundColor Red
    exit 1
}

# ---------- horario de Brasilia (funciona no Windows e no servidor Linux) ----------
function Agora-Brasil {
    foreach ($fuso in 'America/Sao_Paulo', 'E. South America Standard Time') {
        try { return [TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([DateTime]::UtcNow, $fuso) } catch { }
    }
    return (Get-Date)
}

function Dentro-Do-Horario {
    $h = (Agora-Brasil).Hour
    return ($h -ge [int]$cfg.hora_inicio -and $h -lt [int]$cfg.hora_fim)
}

# ---------- mensagem ----------
function Escapar([string]$t) {
    if (-not $t) { return '' }
    return $t.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
}

function Montar-Mensagem($o) {
    $linhas = @()
    $linhas += "🔥 <b>$(Escapar $o.titulo)</b>"
    $linhas += ''
    if ($o.preco_antigo) { $linhas += "De: <s>R$ $(Escapar $o.preco_antigo)</s>" }
    $linhas += "💰 Por: <b>R$ $(Escapar $o.preco)</b>"
    if ($o.cupom) { $linhas += "🎟️ Cupom: <code>$(Escapar $o.cupom)</code>" }
    $linhas += ''
    $linhas += "🛒 <a href=""$(Escapar $o.link)"">Comprar agora</a>"
    if ($cfg.rodape) { $linhas += ''; $linhas += (Escapar $cfg.rodape) }
    return ($linhas -join "`n")
}

function Enviar-Telegram($metodo, $dados) {
    $url = "https://api.telegram.org/bot$($cfg.token)/$metodo"
    $json = $dados | ConvertTo-Json -Compress
    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
    return Invoke-RestMethod -Uri $url -Method Post -Body $bytes -ContentType 'application/json; charset=utf-8'
}

function Publicar($o) {
    $texto = Montar-Mensagem $o
    if ($Simular) {
        Write-Host "----- SIMULACAO (nada foi enviado) -----" -ForegroundColor Yellow
        if ($o.imagem) { Write-Host "[foto] $($o.imagem)" }
        Write-Host $texto
        Write-Host "----------------------------------------" -ForegroundColor Yellow
        return
    }
    if ($o.imagem) {
        Enviar-Telegram 'sendPhoto' @{ chat_id = $cfg.chat_id; photo = $o.imagem; caption = $texto; parse_mode = 'HTML' } | Out-Null
    } else {
        Enviar-Telegram 'sendMessage' @{ chat_id = $cfg.chat_id; text = $texto; parse_mode = 'HTML' } | Out-Null
    }
}

# ---------- ofertas: Planilha Google publicada (ofertas_url) ou ofertas.csv ----------
function Ler-Ofertas {
    if ($cfg.ofertas_url) {
        $resp = Invoke-WebRequest -Uri $cfg.ofertas_url -UseBasicParsing
        $texto = [Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray())
    } else {
        $texto = [IO.File]::ReadAllText($arqOfertas, [Text.Encoding]::UTF8)
    }
    $texto = $texto.TrimStart([char]0xFEFF)
    $cabecalho = ($texto -split "`n")[0]
    $sep = ','
    if ($cabecalho.Contains(';')) { $sep = ';' }
    $linhas = $texto -split "\r?\n" | Where-Object { $_.Trim() -ne '' }
    return @($linhas | ConvertFrom-Csv -Delimiter $sep | Where-Object { $_.link -and $_.titulo })
}

function Ler-Postadas {
    if (-not (Test-Path $arqPostadas)) { return @() }
    return @(Get-Content $arqPostadas -Encoding UTF8 | ForEach-Object { $_.Trim([char]0xFEFF).Trim() } | Where-Object { $_ })
}

function Proxima-Oferta {
    $ofertas = Ler-Ofertas
    $postadas = Ler-Postadas
    $pendente = $ofertas | Where-Object { $postadas -notcontains $_.link.Trim() } | Select-Object -First 1
    if (-not $pendente -and $cfg.repetir_quando_acabar -and $ofertas) {
        Write-Host "Todas as ofertas ja foram postadas. Recomecando a lista." -ForegroundColor Cyan
        Set-Content $arqPostadas '' -Encoding UTF8
        $pendente = $ofertas | Select-Object -First 1
    }
    return $pendente
}

# ---------- laco principal ----------
Write-Host "Bot de ofertas iniciado ($(Get-Date -Date (Agora-Brasil) -Format 'dd/MM HH:mm'), horario de Brasilia)." -ForegroundColor Green
while ($true) {
    $falhou = $false
    if ($Simular -or $IgnorarHorario -or (Dentro-Do-Horario)) {
        $o = Proxima-Oferta
        if ($o) {
            try {
                Publicar $o
                if (-not $Simular) { Add-Content $arqPostadas $o.link.Trim() -Encoding UTF8 }
                $acao = 'publicado'; if ($Simular) { $acao = 'simulado' }
                Write-Host "$(Get-Date -Date (Agora-Brasil) -Format 'dd/MM HH:mm') ${acao}: $($o.titulo)"
            } catch {
                $falhou = $true
                Write-Host "Erro ao publicar '$($o.titulo)': $($_.Exception.Message)" -ForegroundColor Red
            }
        } else {
            Write-Host "Sem ofertas novas. Adicione mais linhas na planilha de ofertas." -ForegroundColor Yellow
        }
    } else {
        Write-Host "$(Get-Date -Date (Agora-Brasil) -Format 'HH:mm') fora do horario de postagem ($($cfg.hora_inicio)h as $($cfg.hora_fim)h)."
    }
    if ($UmaVez -or $Simular) { if ($falhou) { exit 1 } else { break } }
    Start-Sleep -Seconds ([int]$cfg.intervalo_minutos * 60)
}
