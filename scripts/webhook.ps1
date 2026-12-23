[CmdletBinding()]
param(
    [ValidateSet('info', 'set', 'delete')]
    [string]$Action = 'info',

    [string]$Url = '',

    [string]$EnvPath = (Join-Path (Split-Path -Parent $PSScriptRoot) '.env')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-BotToken {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Env file not found: $Path"
    }

    $token = $null
    foreach ($line in Get-Content -LiteralPath $Path) {
        if ($line -match '^\s*BOT_TOKEN\s*=\s*(.+?)\s*$') {
            $token = $Matches[1].Trim('"', "'")
            break
        }
    }

    if ([string]::IsNullOrWhiteSpace($token)) {
        throw "BOT_TOKEN is missing or empty in $Path"
    }

    return $token
}

function Invoke-TelegramApi {
    param(
        [string]$Token,
        [string]$Method,
        [hashtable]$Body = $null
    )

    $uri = "https://api.telegram.org/bot$Token/$Method"
    if ($null -ne $Body) {
        $json = $Body | ConvertTo-Json -Depth 5 -Compress
        return Invoke-RestMethod -Method Post -Uri $uri -ContentType 'application/json; charset=utf-8' -Body $json
    }

    return Invoke-RestMethod -Method Get -Uri $uri
}

$token = Get-BotToken -Path $EnvPath

switch ($Action) {
    'info' {
        $me = Invoke-TelegramApi -Token $token -Method 'getMe'
        $wh = Invoke-TelegramApi -Token $token -Method 'getWebhookInfo'

        Write-Output "=== Bot Info (getMe) ==="
        $me.result | Select-Object id, first_name, username, is_bot | ConvertTo-Json -Depth 3

        Write-Output "=== Webhook Info (getWebhookInfo) ==="
        $wh.result | ConvertTo-Json -Depth 5
    }

    'set' {
        if ([string]::IsNullOrWhiteSpace($Url) -or $Url -notmatch '^https://') {
            throw "Parameter -Url is required and must start with https://"
        }

        Write-Output "Setting webhook..."
        $setResp = Invoke-TelegramApi -Token $token -Method 'setWebhook' -Body @{
            url             = $Url
            allowed_updates = @('message')
        }
        $setResp | ConvertTo-Json -Depth 5

        Write-Output "=== Verification (getWebhookInfo) ==="
        $wh = Invoke-TelegramApi -Token $token -Method 'getWebhookInfo'
        $wh.result | ConvertTo-Json -Depth 5

        $hasError = ($wh.result.PSObject.Properties.Name -contains 'last_error_message') -and
                    -not [string]::IsNullOrWhiteSpace($wh.result.last_error_message)
        if ($hasError) {
            throw "Webhook reported last_error_message: $($wh.result.last_error_message)"
        }
    }

    'delete' {
        Write-Output "Deleting webhook..."
        $delResp = Invoke-TelegramApi -Token $token -Method 'deleteWebhook'
        $delResp | ConvertTo-Json -Depth 5

        Write-Output "=== Verification (getWebhookInfo) ==="
        $wh = Invoke-TelegramApi -Token $token -Method 'getWebhookInfo'
        $wh.result | ConvertTo-Json -Depth 5
    }
}
