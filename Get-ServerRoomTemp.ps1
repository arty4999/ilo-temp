
<# 
All-in-one: Collect Ambient-Inlet temps from multiple iLOs via curl(because RedFish did not want to cooperate with me),
append to CSV.

#>

param(
    [string] $OutputCsv  = "C:\Logs\ilo_ambient.csv",
    [int]    $TimeoutSec = 20
)

# --- Single-instance guard ---
$mutexName = "Global\ILO_Ambient_Inlet_Collector"
$mutex = New-Object System.Threading.Mutex($false, $mutexName)
$mutexAcquired = $false

# ====== EDIT YOUR ILOs HERE ======
$IloList = @(
    @{ IloHost="10.1.1.1"; User="REPLACEME"; Pass="REPLACEME"; Label="REPLACEME"; ThermalOverride="" },  # iLO5
    @{ IloHost="10.1.1.2"; User="REPLACEME"; Pass="REPLACEME"; Label="REPLACEME"   ; ThermalOverride="" },  # iLO5
    @{ IloHost="10.1.1.3"; User="REPLACEME"; Pass="REPLACEME"; Label="REPLACEME"   ; ThermalOverride="" },  # iLO4
    @{ IloHost="10.1.1.4"; User="REPLACEME"; Pass="REPLACEME"; Label="REPLACEME"  ; ThermalOverride="" }   # iLO4 (set override if discovery fails)
)
# Example override (if needed on iLO4):
# @{ ...; ThermalOverride="/redfish/v1/Chassis/System.Embedded.1/Thermal" }
# =================================

# Yes, very scary hardcoded passwords, but they are all should be service accounts that have no ability to change anything. just login and query ilo status.
# will update one day....

function Get-CurlPath {
    $cmd = $null
    try { $cmd = Get-Command -Name curl.exe -ErrorAction SilentlyContinue } catch { }
    if ($cmd -and $cmd.Source) { return $cmd.Source }
    $fallback = Join-Path $env:SystemRoot "System32\curl.exe"
    if (Test-Path $fallback) { return $fallback }
    throw "curl.exe not found. Install curl or ensure it's in PATH."
}
$curlPath = Get-CurlPath

# HTTP GET via curl.exe with redirects, parses JSON
function Invoke-CurlJson {
    param(
        [Parameter(Mandatory=$true)][string] $User,
        [Parameter(Mandatory=$true)][string] $Pass,
        [Parameter(Mandatory=$true)][string] $Uri,
        [int] $Timeout = 20
    )

    $credsArg = "${User}`:${Pass}"
    $args = @(
        '-k','-L','--silent','--show-error',
        '--connect-timeout','10','--max-time', $Timeout,
        '-H','Accept: application/json',
        '-u', $credsArg,
        $Uri
    )

    $stdout = & $curlPath @args
    $exit   = $LASTEXITCODE
    if ($exit -ne 0) { throw "curl exited $exit for ${Uri}. Output: $stdout" }
    if (-not $stdout) { throw "Empty response from ${Uri}." }

    try { return $stdout | ConvertFrom-Json } catch { throw "Invalid JSON from ${Uri}. Raw: $stdout" }
}

# Discover a working Thermal URI; tries trailing slash variants and ResourceDirectory
function Discover-ThermalUri {
    param([string] $Base,[string] $User,[string] $Pass,[int] $Timeout)

    # Chassis enumeration
    try {
        $chassis = Invoke-CurlJson -User $User -Pass $Pass -Uri "${Base}/redfish/v1/Chassis/" -Timeout $Timeout
        if ($chassis -and $chassis.Members) {
            foreach ($m in $chassis.Members) {
                $cid = $m.'@odata.id'; if (-not $cid) { continue }
                if ($cid -notmatch '/$') { $cid = "${cid}/" }
                foreach ($suffix in @('Thermal','Thermal/')) {
                    $tryUri = "${Base}${cid}${suffix}"
                    try {
                        $t = Invoke-CurlJson -User $User -Pass $Pass -Uri $tryUri -Timeout $Timeout
                        if ($t -and $t.Temperatures) { return $tryUri }
                    } catch { continue }
                }
            }
        }
    } catch { }

    # ResourceDirectory
    try {
        $rd = Invoke-CurlJson -User $User -Pass $Pass -Uri "${Base}/redfish/v1/ResourceDirectory/" -Timeout $Timeout
        if ($rd -and $rd.Instances) {
            foreach ($inst in $rd.Instances) {
                $path = $inst.'@odata.id'
                if ($path -and $path -match '/Chassis/.*/Thermal/?$') { return "${Base}${path}" }
            }
        }
    } catch { }

    # Fallbacks
    foreach ($uri in @(
        "${Base}/redfish/v1/Chassis/1/Thermal",
        "${Base}/redfish/v1/Chassis/1/Thermal/",
        "${Base}/redfish/v1/Chassis/System.Embedded.1/Thermal",
        "${Base}/redfish/v1/Chassis/System.Embedded.1/Thermal/",
        "${Base}/redfish/v1/Systems/1/Thermal",
        "${Base}/redfish/v1/Systems/1/Thermal/"
    )) {
        try {
            $t = Invoke-CurlJson -User $User -Pass $Pass -Uri $uri -Timeout $Timeout
            if ($t -and $t.Temperatures) { return $uri }
        } catch { }
    }
    return ""
}

# Fetch Thermal payload with **fallback on trailing slash**
function Get-ThermalWithFallback {
    param([string] $User,[string] $Pass,[string] $Uri,[int] $Timeout)

    try {
        $t = Invoke-CurlJson -User $User -Pass $Pass -Uri $Uri -Timeout $Timeout
        if ($t -and $t.Temperatures) { return @{ Payload=$t; UsedUri=$Uri } }
        throw "No Temperatures array."
    } catch {
        # Toggle trailing slash and retry
        $alt = if ($Uri -match '/$') { $Uri.TrimEnd('/') } else { $Uri + '/' }
        try {
            $t2 = Invoke-CurlJson -User $User -Pass $Pass -Uri $alt -Timeout $Timeout
            if ($t2 -and $t2.Temperatures) { return @{ Payload=$t2; UsedUri=$alt } }
            throw "No Temperatures array on alt."
        } catch {
            throw "Thermal GET failed on both variants: `$Uri` and `$alt`. Error: $($_.Exception.Message)"
        }
    }
}

# CSV append (tolerates readers(sometimes))
function Append-CsvSafe {
    param(
        [Parameter(Mandatory=$true)][object[]] $Rows,
        [Parameter(Mandatory=$true)][string]   $Path,
        [int] $MaxAttempts = 10,
        [int] $SleepMillis = 600
    )

    $lines = $Rows | ConvertTo-Csv -NoTypeInformation
    $writeHeader = $false
    if (-not (Test-Path $Path)) { $writeHeader = $true }
    elseif ($lines.Length -gt 1) { $lines = $lines[1..($lines.Length - 1)] }

    $dir = Split-Path -Path $Path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }

    if (Test-Path $Path) {
        $item = Get-Item $Path
        if ($item.Attributes -band [IO.FileAttributes]::ReadOnly) { $item.IsReadOnly = $false }
    }

    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            $fs = [IO.File]::Open($Path, [IO.FileMode]::Append, [IO.FileAccess]::Write, [IO.FileShare]::ReadWrite)
            try {
                $sw = New-Object IO.StreamWriter($fs, [Text.UTF8Encoding]::new($false))
                try { $lines | ForEach-Object { $sw.WriteLine($_) }; $sw.Flush(); return }
                finally { $sw.Close(); $sw.Dispose() }
            } finally { $fs.Close(); $fs.Dispose() }
        } catch {
            Write-Verbose ("Append attempt {0}/{1} failed: {2}" -f $attempt, $MaxAttempts, $_.Exception.Message)
            if ($attempt -eq $MaxAttempts) {
                throw ("Failed to append to {0} after {1} attempts. Last error: {2}" -f $Path, $MaxAttempts, $_.Exception.Message)
            }
            Start-Sleep -Milliseconds $SleepMillis
        }
    }
}


try {
    $mutexAcquired = $mutex.WaitOne(30000)
    if (-not $mutexAcquired) { Write-Warning "Another collector instance is running. Exiting."; return }

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $allRows = @()

    foreach ($h in $IloList) {
        $iloHost  = $h.IloHost
        $user     = $h.User
        $pass     = $h.Pass
        $label    = $h.Label
        $override = $h.ThermalOverride
        $base     = "https://${iloHost}"

        $thermalUri = $override
        if (-not $thermalUri) {
            $thermalUri = Discover-ThermalUri -Base $base -User $user -Pass $pass -Timeout $TimeoutSec
        }

        if (-not $thermalUri) {
            Write-Warning "[$label] Thermal discovery failed. Set ThermalOverride."
            continue
        }

        Write-Host "[$label] Using Thermal endpoint: $thermalUri"

        # Fetch with trailing-slash fallback
        $therm = $null
        try {
            $therm = Get-ThermalWithFallback -User $user -Pass $pass -Uri $thermalUri -Timeout $TimeoutSec
            if ($therm.UsedUri -ne $thermalUri) { Write-Host "[$label] Switched to variant: $($therm.UsedUri)" }
        } catch {
            Write-Warning "[$label] Thermal GET failed: $($_.Exception.Message)"
            continue
        }

        # Strict 'Inlet Ambient' filter
        $inletAmbient = @()
        foreach ($t in ($therm.Payload.Temperatures | Where-Object { $_ })) {
            $name = [string]$t.Name
            if (($name -match '(?i)\bInlet\b') -and ($name -match '(?i)\bAmbient\b')) { $inletAmbient += $t }
        }

        if (-not $inletAmbient -or $inletAmbient.Count -eq 0) {
            Write-Warning "[$label] No 'Inlet Ambient' sensors found."
            continue
        }

        foreach ($t in $inletAmbient) {
            $allRows += [pscustomobject]@{
                Timestamp     = $timestamp
                Host          = $label
                Sensor        = $t.Name
                Location      = $t.PhysicalContext
                Temperature_C = $t.ReadingCelsius
            }
        }
    }

    if ($allRows.Count -gt 0) {
        Append-CsvSafe -Rows $allRows -Path $OutputCsv
        Write-Host "Appended $($allRows.Count) inlet ambient rows to $OutputCsv at $timestamp."
    } else {
        Write-Warning "No inlet ambient data collected from any host."
    }

}
finally {
    if ($mutexAcquired) { $mutex.ReleaseMutex() | Out-Null }
    $mutex.Dispose()
}
