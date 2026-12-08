param(
    [ValidateSet("antigravity", "claude", "cursor", "all")]
    [string]$Client = "antigravity"
)

$ErrorActionPreference = "Stop"

function ConvertTo-HashtableRecursive($InputObject) {
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [System.Collections.IDictionary]) {
        $ht = [ordered]@{}
        foreach ($k in $InputObject.Keys) { $ht[$k] = ConvertTo-HashtableRecursive $InputObject[$k] }
        return $ht
    }
    if ($InputObject -is [System.Collections.IEnumerable] -and -not ($InputObject -is [string])) {
        $arr = @()
        foreach ($item in $InputObject) { $arr += ,(ConvertTo-HashtableRecursive $item) }
        return $arr
    }
    if ($InputObject -is [psobject] -and $InputObject.PSObject.Properties.Count -gt 0 -and
        -not ($InputObject -is [ValueType]) -and -not ($InputObject -is [string])) {
        $ht = [ordered]@{}
        foreach ($prop in $InputObject.PSObject.Properties) { $ht[$prop.Name] = ConvertTo-HashtableRecursive $prop.Value }
        return $ht
    }
    return $InputObject
}

$targets = @()
if ($Client -in @("antigravity", "all")) {
    $targets += Join-Path $env:USERPROFILE ".gemini\config\mcp_config.json"
}
if ($Client -in @("claude", "all")) {
    $targets += Join-Path $env:APPDATA "Claude\claude_desktop_config.json"
}
if ($Client -in @("cursor", "all")) {
    $targets += Join-Path $env:USERPROFILE ".cursor\mcp.json"
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

foreach ($cfgPath in $targets) {
    if (Test-Path $cfgPath) {
        $raw = [System.IO.File]::ReadAllText($cfgPath)
        if (-not [string]::IsNullOrWhiteSpace($raw)) {
            $obj = ConvertTo-HashtableRecursive ($raw | ConvertFrom-Json)
            if ($obj.Contains("mcpServers") -and $null -ne $obj["mcpServers"]) {
                foreach ($key in @("excel-live", "word-live", "pptx-live")) {
                    if ($obj["mcpServers"].Contains($key)) {
                        $obj["mcpServers"].Remove($key)
                    }
                }
                $jsonOut = $obj | ConvertTo-Json -Depth 10
                [System.IO.File]::WriteAllText($cfgPath, $jsonOut, $utf8NoBom)
                Write-Host "Dihapus (excel-live, word-live, pptx-live) dari: $cfgPath" -ForegroundColor Yellow
            }
        }
    }
}
