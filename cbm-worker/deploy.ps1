# Run from PowerShell after npm ci and wrangler login.
$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    function Invoke-CbmWrangler {
        & .\node_modules\.bin\wrangler.cmd @args
        if ($LASTEXITCODE -ne 0) { throw 'Wrangler failed. See the message above.' }
    }
    function Get-CbmDatabase {
        $result = Invoke-CbmWrangler d1 list --json
        $databases = $result | Out-String | ConvertFrom-Json
        $databases | Where-Object { $_.name -eq 'cbm-formats' } | Select-Object -First 1
    }

    $database = Get-CbmDatabase
    if (!$database) {
        Invoke-CbmWrangler d1 create cbm-formats --no-update-config
        $database = Get-CbmDatabase
    }
    if (!$database.uuid) { throw 'Missing D1 database ID.' }

    $config = Get-Content -LiteralPath wrangler.jsonc -Raw | ConvertFrom-Json
    $config.d1_databases[0].database_id = $database.uuid
    $live = Join-Path $PSScriptRoot 'wrangler.live.jsonc'
    [IO.File]::WriteAllText($live, ($config | ConvertTo-Json -Depth 6))
    Invoke-CbmWrangler d1 execute cbm-formats --config $live --remote --file schema.sql --yes
    Invoke-CbmWrangler deploy --config $live
    $secrets = Invoke-CbmWrangler secret list --config $live
    $names = ($secrets | Out-String | ConvertFrom-Json).name
    foreach ($key in 'TEAM_TOKEN','GROQ_API_KEY') {
        if ($names -notcontains $key) {
            Write-Host "Enter $key at the Wrangler prompt."
            Invoke-CbmWrangler secret put $key --config $live
        }
    }
} finally {
    Pop-Location
}
