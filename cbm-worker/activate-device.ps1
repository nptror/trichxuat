$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    $bytes = New-Object byte[] 32
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create()
    $rng.GetBytes($bytes)
    $rng.Dispose()
    $code = [BitConverter]::ToString($bytes).Replace('-','').ToLowerInvariant()
    $sha = [Security.Cryptography.SHA256]::Create()
    $digest = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($code))).Replace('-','').ToLowerInvariant()
    $sha.Dispose()
    $sql = "DELETE FROM device_sessions WHERE expires<=unixepoch(); INSERT INTO device_sessions VALUES('$digest','invite',unixepoch()+300);"
    & .\node_modules\.bin\wrangler.cmd d1 execute cbm-formats --config wrangler.live.jsonc --remote --command $sql --json | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'Cloudflare login required or D1 unavailable.' }
    Start-Process -FilePath "https://cbm-formats.nptror-dongcont-ai-268.workers.dev/activate#$code"
} finally {
    Pop-Location
}
