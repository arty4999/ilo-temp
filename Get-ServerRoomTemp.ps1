<# 
.SYNOPSIS
    Just a way to abuse the ilo functionality and not buy a thermometer
    1. Collects iLO temps via curl and saves to a CSV file
    2. Generates Dashboard for easy data viewing (yes I would rather write HTML than import this into excel)
#>

param(
    [string] $LogDir     = "C:\Logs",
    [string] $CsvFile    = "ilo_ambient.csv",
    [string] $HtmlFile   = "Dashboard.html",
    [int]    $TimeoutSec  = 20,
    [int]    $DaysHistory = 7
)

$CsvPath  = Join-Path $LogDir $CsvFile
$HtmlPath = Join-Path $LogDir $HtmlFile

$mutexName = "Global\ILO_Master_Script"
$mutex = New-Object System.Threading.Mutex($false, $mutexName)
if (-not $mutex.WaitOne(0, $false)) { Write-Warning "Script running. Exiting."; return }

try {
    # --- PART 1: DATA COLLECTION ---
    Write-Host "--- STEP 1: Collecting Data ---" -ForegroundColor Cyan
    
    $CurlPath = "curl.exe"
    try { if (Get-Command curl.exe -ErrorAction SilentlyContinue) { $CurlPath = (Get-Command curl.exe).Source } } catch {}
    
    $User = "REPLACEME"; $Pass = "REPLACEME"
    $IloList = @(
        @{ Host="10.x.x.1"; Label="REPLACEME" },
        @{ Host="10.x.x.2"; Label="REPLACEME" },
        @{ Host="10.x.x.3"; Label="REPLACEME" },
        @{ Host="10.x.x.4"; Label="REPLACEME" }
    )
    $Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'

    $Jobs = @()
    foreach ($Server in $IloList) {
        $Jobs += Start-Job -ArgumentList $Server, $User, $Pass, $CurlPath, $TimeoutSec, $Timestamp -ScriptBlock {
            param($Server, $User, $Pass, $CurlPath, $Timeout, $Ts)
            $BaseUri = "https://$($Server.Host)"; $ThermalData = $null
            function Invoke-CurlJson {
                param($Uri)
                $credsArg = "${User}:${Pass}"
                $args = @('-k','-L','--silent','--show-error','--connect-timeout','10','--max-time',$Timeout,'-H','Accept: application/json','-u',$credsArg,$Uri)
                $out = & $CurlPath @args 2>&1
                if ($LASTEXITCODE -ne 0) { throw "Curl Error" }
                return $out | ConvertFrom-Json
            }
            try {
                $Chassis = Invoke-CurlJson "$BaseUri/redfish/v1/Chassis/"
                if ($Chassis.Members) {
                    foreach ($m in $Chassis.Members) {
                        $cid = $m.'@odata.id'.TrimEnd('/')
                        foreach ($suf in @('/Thermal','/Thermal/')) {
                            try { $t = Invoke-CurlJson "$BaseUri$cid$suf"; if ($t.Temperatures) { $ThermalData = $t; break } } catch {}
                        }
                        if ($ThermalData) { break }
                    }
                }
            } catch {}
            if (-not $ThermalData) {
                foreach ($path in @("/redfish/v1/Chassis/1/Thermal","/redfish/v1/Chassis/System.Embedded.1/Thermal")) {
                    try { $t = Invoke-CurlJson "$BaseUri$path"; if ($t.Temperatures) { $ThermalData = $t; break } } catch {}
                }
            }
            if (-not $ThermalData) { return $null }
            $Result = @()
            $Sensors = $ThermalData.Temperatures | Where-Object { ([string]$_.Name -match 'Inlet') -and ([string]$_.Name -match 'Ambient') }
            foreach ($S in $Sensors) {
                $Result += [PSCustomObject]@{ Timestamp=$Ts; Host=$Server.Label; Sensor=$S.Name; Temperature_C=$S.ReadingCelsius }
            }
            return $Result
        }
    }

    $Jobs | Wait-Job -Timeout 45 | Out-Null
    $NewRows = @()
    foreach ($Job in $Jobs) { $Data = Receive-Job -Job $Job -ErrorAction SilentlyContinue; if ($Data) { $NewRows += $Data } }
    $Jobs | Remove-Job -Force

    if ($NewRows.Count -gt 0) {
        $NewRows | Export-Csv -Path $CsvPath -Append -NoTypeInformation -Force
        Write-Host "Appended $($NewRows.Count) rows." -ForegroundColor Green
    }
    
    Start-Sleep -Seconds 2

    # --- PART 2: DASHBOARD GENERATION ---
    # if you only want the .csv, you can omit this next part
    Write-Host "--- STEP 2: Updating Dashboard ---" -ForegroundColor Cyan

    # making sure we have the dependencies, some env doesn't allow cdn downloads, so save locally
    $ChartJsPath   = Join-Path $LogDir "chart.min.js"
    $AdapterJsPath = Join-Path $LogDir "chartjs-adapter-date-fns.bundle.min.js"
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        if (-not (Test-Path $ChartJsPath)) { Invoke-WebRequest "https://cdn.jsdelivr.net/npm/chart.js" -OutFile $ChartJsPath }
        if (-not (Test-Path $AdapterJsPath)) { Invoke-WebRequest "https://cdn.jsdelivr.net/npm/chartjs-adapter-date-fns/dist/chartjs-adapter-date-fns.bundle.min.js" -OutFile $AdapterJsPath }
    } catch {}

    $CutoffDate = (Get-Date).AddDays(-$DaysHistory)
    $RawData = Import-Csv $CsvPath | Where-Object { try { [DateTime]$_.Timestamp -ge $CutoffDate } catch { $false } }

    if ($RawData.Count -gt 0) {
        $ChartData = $RawData | Select-Object *, @{Name='RoundTime'; Expression={([DateTime]$_.Timestamp).ToString("yyyy-MM-ddTHH:mm:00")}} | 
            Group-Object RoundTime | ForEach-Object {
                $Avg = ($_.Group | Measure-Object -Property Temperature_C -Average).Average
                [PSCustomObject]@{ x = $_.Name; y = [Math]::Round($Avg, 1) }
            } | Sort-Object x

        $LastEntry   = $ChartData | Select-Object -Last 1
        $CurrentTemp = $LastEntry.y
        $LastUpdate  = $LastEntry.x -replace 'T', ' '
        $JsonData    = $ChartData | ConvertTo-Json -Depth 3 -Compress

        # Stats Calculations
        $YStart = (Get-Date).Date.AddDays(-1); $YEnd = (Get-Date).Date
        $YRows = $RawData | Where-Object { $t = [DateTime]$_.Timestamp; $t -ge $YStart -and $t -lt $YEnd }
        if ($YRows.Count -gt 0) { $YestAvg = [Math]::Round(($YRows | Measure-Object -Property Temperature_C -Average).Average, 1) } 
        else { $YestAvg = "N/A" }
        
        # 24H High/Low Logic
        $H24Start = (Get-Date).AddHours(-24)
        $H24Rows = $RawData | Where-Object { [DateTime]$_.Timestamp -ge $H24Start }
        if ($H24Rows.Count -gt 0) {
            $H24Stats = $H24Rows | Measure-Object -Property Temperature_C -Maximum -Minimum
            $H24Max = $H24Stats.Maximum
            $H24Min = $H24Stats.Minimum
        } else { $H24Max="-"; $H24Min="-" }

        # Logic: Status Badge
        if ($CurrentTemp -gt 24) { 
            $StatusText = "CRITICAL"
            $StatusColor = "#f43f5e" # Rose
            $StatColor = "#f43f5e"
        } elseif ($CurrentTemp -gt 22) {
            $StatusText = "WARNING"
            $StatusColor = "#f59e0b" # Amber
            $StatColor = "#f59e0b"
        } else {
            $StatusText = "NORMAL"
            $StatusColor = "#10b981" # Emerald
            $StatColor = "#10b981"
        }

        # HTML BLOCK (sorta PWA but not really, just enough to get a shortcut)
        $HtmlContent = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
    <meta http-equiv="X-UA-Compatible" content="IE=edge">
    
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
    <meta name="apple-mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
    <meta name="apple-mobile-web-app-title" content="ServerMon">
    <meta name="mobile-web-app-capable" content="yes">
    <meta name="theme-color" content="#0f172a">
    <meta name="application-name" content="Server Monitor">
    <title>Server Room Temp</title>
    <link rel="icon" href="data:image/svg+xml,<svg xmlns=%22http://www.w3.org/2000/svg%22 viewBox=%220 0 100 100%22><rect width=%22100%22 height=%22100%22 rx=%2220%22 fill=%22%230f172a%22/><path d=%22M30 30h40v10H30zM30 50h40v10H30zM30 70h40v10H30z%22 fill=%22%2310b981%22/><circle cx=%2260%22 cy=%2235%22 r=%223%22 fill=%22%2310b981%22/><circle cx=%2260%22 cy=%2255%22 r=%223%22 fill=%22%2310b981%22/><circle cx=%2260%22 cy=%2275%22 r=%223%22 fill=%22%2310b981%22/></svg>">
    <link rel="apple-touch-icon" href="data:image/svg+xml,<svg xmlns=%22http://www.w3.org/2000/svg%22 viewBox=%220 0 100 100%22><rect width=%22100%22 height=%22100%22 rx=%2220%22 fill=%22%230f172a%22/><path d=%22M30 30h40v10H30zM30 50h40v10H30zM30 70h40v10H30z%22 fill=%22%2310b981%22/><circle cx=%2260%22 cy=%2235%22 r=%223%22 fill=%22%2310b981%22/><circle cx=%2260%22 cy=%2255%22 r=%223%22 fill=%22%2310b981%22/><circle cx=%2260%22 cy=%2275%22 r=%223%22 fill=%22%2310b981%22/></svg>">
    
    <script src="chart.min.js"></script>
    <script src="chartjs-adapter-date-fns.bundle.min.js"></script>

    <style>
        :root {
            --bg-color: #0f172a; --card-bg: #1e293b; --text-primary: #f8fafc; --text-secondary: #94a3b8;
            --border-color: #334155; --accent-green: #10b981; --accent-red: #f43f5e; --accent-blue: #3b82f6;
        }
        body { background-color: var(--bg-color); color: var(--text-primary); font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; margin: 0; padding: 20px; min-height: 100vh; display: flex; flex-direction: column; }
        .container { max-width: 1100px; margin: 0 auto; width: 100%; flex: 1; }

        /* HEADER & BADGE */
        .header-row { display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 20px; }
        .title-block h1 { margin: 0 0 5px 0; font-size: 1.5rem; font-weight: 700; }
        .title-block span { font-size: 0.875rem; color: var(--text-secondary); }
        .status-badge { 
            background-color: ${StatusColor}20; /* 20% opacity */
            color: $StatusColor;
            border: 1px solid $StatusColor;
            padding: 6px 12px; border-radius: 20px;
            font-size: 0.75rem; font-weight: 700; letter-spacing: 0.05em;
            display: inline-block;
        }

        /* GRID */
        .stats-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 20px; margin-bottom: 25px; }
        .card { background-color: var(--card-bg); border: 1px solid var(--border-color); border-radius: 12px; padding: 24px; box-shadow: 0 4px 6px -1px rgba(0,0,0,0.1); }
        
        .metric-label { font-size: 0.75rem; color: var(--text-secondary); font-weight: 600; text-transform: uppercase; letter-spacing: 0.05em; }
        .metric-value { font-size: 2.25rem; font-weight: 700; margin-top: 8px; line-height: 1; }
        .sub-metric { font-size: 0.8rem; color: var(--text-secondary); margin-top: 8px; }
        .sub-metric b { color: var(--text-primary); }

        .chart-container { background-color: var(--card-bg); border: 1px solid var(--border-color); border-radius: 12px; padding: 24px; }
        .controls { display: flex; gap: 8px; margin-bottom: 20px; flex-wrap: wrap; }
        button { background: transparent; color: var(--text-secondary); border: 1px solid var(--border-color); padding: 6px 16px; border-radius: 6px; cursor: pointer; font-size: 0.875rem; font-weight: 500; transition: all 0.2s; }
        button:hover { background: var(--border-color); color: var(--text-primary); }
        button.active { background: var(--accent-blue); color: white; border-color: var(--accent-blue); }
        .canvas-wrapper { position: relative; height: 400px; width: 100%; }
        
        .footer { text-align: center; color: var(--border-color); font-size: 0.75rem; margin-top: 40px; padding-bottom: 20px; }
        
        @media (max-width: 600px) { .header-row { flex-direction: column; gap: 15px; } .canvas-wrapper { height: 300px; } }
    </style>
</head>
<body>

<main class="container">
    <div class="header-row">
        <div class="title-block">
            <h1>Server Room Temp</h1>
            <span>Last Update: $LastUpdate</span>
            <div style="margin-top:8px; font-size:0.8rem; color:var(--text-secondary);" id="timer">Refreshing...</div>
        </div>
        <div class="status-badge">$StatusText</div>
    </div>

    <section class="stats-grid">
        <div class="card">
            <div class="metric-label">Latest Temp</div>
            <div class="metric-value" style="color: $StatColor;">$CurrentTemp&deg;C</div>
            <div class="sub-metric">24h Range: <b>$H24Min - $H24Max&deg;C</b></div>
        </div>
        
        <div class="card">
            <div class="metric-label">Yesterday Avg</div>
            <div class="metric-value">$YestAvg&deg;C</div>
            <div class="sub-metric">Baseline Comparison</div>
        </div>
    </section>

    <section class="chart-container">
        <nav class="controls">
            <button onclick="updateTimeRange(24)" class="active">24 Hours</button>
            <button onclick="updateTimeRange(72)">3 Days</button>
            <button onclick="updateTimeRange(168)">7 Days</button>
            <button onclick="resetZoom()">All Data</button>
        </nav>
        <div class="canvas-wrapper">
            <canvas id="tempChart"></canvas>
        </div>
    </section>
    
    <footer class="footer">
        Not copyrighted at all &bull; built for me, maybe useful to you
    </footer>
</main>

<script>
    if (typeof Chart === 'undefined') { alert("Chart.js missing."); }
    let timeLeft = 300; 
    setInterval(function() { timeLeft--; document.getElementById('timer').innerText = "Refreshing in " + timeLeft + "s"; if (timeLeft <= 0) window.location.reload(); }, 1000);

    const rawData = $JsonData;
    const ctx = document.getElementById('tempChart').getContext('2d');
    const gradient = ctx.createLinearGradient(0, 0, 0, 400);
    gradient.addColorStop(0, 'rgba(59, 130, 246, 0.2)');
    gradient.addColorStop(1, 'rgba(59, 130, 246, 0)');

    const config = {
        type: 'line',
        data: {
            datasets: [{
                label: 'Temp (°C)', data: rawData, borderWidth: 2, pointRadius: 0, pointHoverRadius: 6, fill: true, backgroundColor: gradient, tension: 0.3,
                segment: { borderColor: ctx => (ctx.p0.parsed.y > 22 || ctx.p1.parsed.y > 22) ? '#f43f5e' : '#3b82f6' }
            }]
        },
        options: {
            responsive: true, maintainAspectRatio: false, interaction: { mode: 'index', intersect: false },
            scales: {
                x: { type: 'time', time: { unit: 'hour', displayFormats: { hour: 'HH:mm' } }, grid: { color: '#334155', tickLength: 0 }, ticks: { color: '#94a3b8', maxTicksLimit: 8 } },
                y: { grid: { color: '#334155', borderDash: [4, 4] }, ticks: { color: '#94a3b8' }, suggestedMin: 14, suggestedMax: 24 }
            },
            plugins: { legend: { display: false } }
        }
    };
    const myChart = new Chart(ctx, config);
    function updateTimeRange(h) {
        const now = new Date(); const cut = new Date(now.getTime() - (h*3600000));
        myChart.options.scales.x.min = cut.toISOString(); myChart.options.scales.x.max = now.toISOString();
        myChart.update(); document.querySelectorAll('button').forEach(b => b.classList.remove('active')); event.target.classList.add('active');
    }
    function resetZoom() { myChart.options.scales.x.min = undefined; myChart.options.scales.x.max = undefined; myChart.update(); }
    updateTimeRange(24);
</script>
</body>
</html>
"@
        $HtmlContent | Out-File -FilePath $HtmlPath -Encoding UTF8
        Write-Host "Dashboard Updated: $HtmlPath" -ForegroundColor Green
    }
} finally {
    if ($mutex) { $mutex.ReleaseMutex(); $mutex.Dispose() }
}
