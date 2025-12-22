<# 
.SYNOPSIS
    Just a way to abuse the ilo functionality and not buy a thermometer
    1. Collects iLO temps via curl and saves to a CSV file
    2. Generates Dashboard for easy data viewing (yes I would rather write HTML than import this into excel)
    3. 1 year retention and archive, with full human readable csv download.
#>

param(
    [string]  $LogDir         = "C:\Logs",
    [string]  $ArchiveDir     = "C:\Logs\Archive",
    [string]  $CsvFile        = "ilo_ambient.csv",
    [string]  $HtmlFile       = "Dashboard.html",
    [int]     $RetentionDays  = 365,
    [switch]  $SkipCollection
)

$CsvPath  = Join-Path $LogDir $CsvFile
$HtmlPath = Join-Path $LogDir $HtmlFile

Write-Host "`n[$(Get-Date -Format 'HH:mm:ss')] Initializing Monitor..." -ForegroundColor Cyan
Write-Host "----------------------------------------------------------------------" -ForegroundColor Cyan

$mutex = New-Object System.Threading.Mutex($false, "Global\ILO_Master_Script")
if (-not $mutex.WaitOne(0, $false)) { 
    Write-Host "[!] ABORT: Another instance is already running." -ForegroundColor Red; return 
}

try {
    # --- PART 1: DATA COLLECTION ---
    $StatusLogs = @()
    if ($SkipCollection) {
        Write-Host "[SKIP] Data collection bypassed via flag." -ForegroundColor Yellow
    } else {
        $IloList = @(
            @{ Host="10.0.0.0"; Label="REPLACEME" },
            @{ Host="10.0.0.0"; Label="REPLACEME" },
            @{ Host="10.0.0.0"; Label="REPLACEME" },
            @{ Host="10.0.0.0"; Label="REPLACEME" }
        )
        $Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        $NewRows = @()
        $User = "REPLACEME"; $Pass = "REPLACEME" # yes... hardcoded creds... DPAPI was not working with me...

        Write-Host "[STEP 1] Polling iLO Cluster..." -ForegroundColor White
        foreach ($Server in $IloList) {
            Write-Host "  > Querying $($Server.Label)..." -NoNewline -ForegroundColor Gray
            $json = & curl.exe -k -L --silent --connect-timeout 8 -u "${User}:${Pass}" "https://$($Server.Host)/redfish/v1/Chassis/1/Thermal"
            
            $StatusEntry = @{ Name=$Server.Label; Status="Offline"; Val="N/A" }
            if ($json -and $json -notmatch "<html") {
                try {
                    $data = $json | ConvertFrom-Json
                    $val = ($data.Temperatures | Where-Object { $_.Name -match 'Ambient' }).ReadingCelsius
                    if ($val -is [array]) { $val = $val[0] }
                    if ($val -as [double]) { 
                        Write-Host " [ONLINE] $val°C" -ForegroundColor Green
                        $NewRows += [PSCustomObject]@{ Timestamp=$Timestamp; Host=$Server.Label; Temperature_C=$val } 
                        $StatusEntry.Status = "Online"; $StatusEntry.Val = "$val°C"
                    }
                } catch { Write-Host " [PARSE ERROR]" -ForegroundColor Red }
            } else { Write-Host " [TIMEOUT]" -ForegroundColor Red }
            $StatusLogs += $StatusEntry
        }
        if ($NewRows) { $NewRows | Export-Csv $CsvPath -Append -NoTypeInformation -Force }
    }

    # --- PART 2:  WE GOT DATA!! YIPPIEE ---
    Write-Host "[STEP 2] Analyzing Data..." -ForegroundColor White
    $ProcessedData = @()
    if (Test-Path $CsvPath) {
        $DateFormat = "yyyy-MM-dd HH:mm:ss"
        $RawImport = Import-Csv $CsvPath | ForEach-Object {
            try {
                $pDate = [DateTime]::ParseExact($_.Timestamp, $DateFormat, $null)
                $temp  = $_.Temperature_C -as [double]
                if ($null -ne $temp) { [PSCustomObject]@{ Timestamp=$pDate; Temperature_C=$temp; Host=$_.Host } }
            } catch {}
        }
        
        $CutoffDate = (Get-Date).AddDays(-$RetentionDays)
        $ActiveData = $RawImport | Where-Object { $_.Timestamp -ge $CutoffDate }
        $StaleData  = $RawImport | Where-Object { $_.Timestamp -lt $CutoffDate }

        if ($StaleData.Count -gt 0) {
            Write-Host "  > Found $($StaleData.Count) stale records. Archiving..." -ForegroundColor Yellow
            if (-not (Test-Path $ArchiveDir)) { New-Item -ItemType Directory -Path $ArchiveDir | Out-Null }
            $ArchiveFile = Join-Path $ArchiveDir "ilo_archive_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
            $StaleData | Export-Csv $ArchiveFile -NoTypeInformation
            $ActiveData | Export-Csv $CsvPath -NoTypeInformation -Force
            Write-Host "  > Archived to $ArchiveFile" -ForegroundColor Green
        } else {
            Write-Host "  > All data within 365-day retention window." -ForegroundColor Gray
        }
        $ProcessedData = $ActiveData
    }

    # --- PART 3: ANALYTICS ---
    $LiveChartData = $ProcessedData | Where-Object { $_.Timestamp -ge (Get-Date).AddDays(-14) } | 
        Group-Object { $_.Timestamp.ToString("yyyy-MM-ddTHH:mm:00") } | ForEach-Object {
            $Avg = ($_.Group | Measure-Object -Property Temperature_C -Average).Average
            [PSCustomObject]@{ x = $_.Name; y = [Math]::Round($Avg, 1) }
        } | Sort-Object x

    $HistoryData = $ProcessedData | Group-Object { $_.Timestamp.ToString("yyyy-MM-dd") } | ForEach-Object {
            $Stats = $_.Group | Measure-Object -Property Temperature_C -Average -Maximum -Minimum
            [PSCustomObject]@{ Date=$_.Name; Avg=[Math]::Round($Stats.Average,1); Max=$Stats.Maximum; Min=$Stats.Minimum }
        } | Sort-Object Date -Descending

    $LastEntry = $LiveChartData | Select-Object -Last 1
    $CurrentTemp = if ($LastEntry) { $LastEntry.y } else { 0 }
    $YestStr = (Get-Date).Date.AddDays(-1).ToString("yyyy-MM-dd")
    $YestRows = $ProcessedData | Where-Object { $_.Timestamp.ToString("yyyy-MM-dd") -eq $YestStr }
    $YestAvg = if ($YestRows) { [Math]::Round(($YestRows | Measure-Object -Property Temperature_C -Average).Average, 1) } else { "N/A" }

    $LiveJson = $LiveChartData | ConvertTo-Json -Compress
    $HistoryChartJson = $HistoryData | Sort-Object Date | Select-Object @{N='x';E={$_.Date}}, @{N='y';E={$_.Avg}} | ConvertTo-Json -Compress
    $HistoryTableJson = $HistoryData | ConvertTo-Json -Compress
    $StatusJson = $StatusLogs | ConvertTo-Json -Compress

    if ($CurrentTemp -gt 24) { $Status="CRITICAL"; $SCol="#f43f5e" } elseif ($CurrentTemp -gt 22) { $Status="WARNING"; $SCol="#f59e0b" } else { $Status="NORMAL"; $SCol="#10b981" }

    $HtmlContent = @"
<!DOCTYPE html>
<html lang="en">
<head>
    <meta name="title" content="Server Room Temp">
    <meta name="description" content="A webpage designed to make life easier by getting the temps and logging them daily">
    <meta name="keywords" content="server, temps, server room">
    <meta name="robots" content="noindex, nofollow">
    <meta http-equiv="Content-Type" content="text/html; charset=utf-8">
    <meta name="language" content="English">
    <meta name="author" content="">
    <meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
    <title>Server Room Temp</title>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/chartjs-adapter-date-fns/dist/chartjs-adapter-date-fns.bundle.min.js"></script>
    <style>
        :root { --bg: #0f172a; --card: #1e293b; --border: #334155; --text: #f8fafc; --sub: #94a3b8; --blue: #3b82f6; --green: #10b981; --red: #f43f5e; }
        body { background: var(--bg); color: var(--text); font-family: system-ui, sans-serif; margin: 0; padding: 20px; padding-bottom: 95px; }
        .container { max-width: 1000px; margin: 0 auto; }
        .tab-content { display: none; } .tab-content.active { display: block; animation: fadeIn 0.4s ease; }
        @keyframes fadeIn { from { opacity: 0; transform: translateY(10px); } to { opacity: 1; transform: translateY(0); } }
        .header { display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 25px; }
        .badge { background: ${SCol}20; color: $SCol; border: 1px solid $SCol; padding: 6px 14px; border-radius: 20px; font-size: 0.75rem; font-weight: 800; text-transform: uppercase; }
        .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(160px, 1fr)); gap: 20px; margin-bottom: 25px; }
        .card { background: var(--card); border: 1px solid var(--border); border-radius: 16px; padding: 24px; box-shadow: 0 10px 15px -3px rgba(0,0,0,0.3); margin-bottom: 20px; }
        .m-val { font-size: 2.5rem; font-weight: 800; line-height: 1; } .m-lbl { font-size: 0.75rem; color: var(--sub); font-weight: 600; text-transform: uppercase; margin-bottom: 8px; display: block; }
        .controls button { background: transparent; border: 1px solid var(--border); color: var(--sub); padding: 8px 16px; border-radius: 10px; cursor: pointer; font-weight: 700; margin-right: 5px; }
        .controls button.active { background: var(--blue); border-color: var(--blue); color: white; }
        .nav { position: fixed; bottom: 0; left: 0; right: 0; background: var(--card); border-top: 1px solid var(--border); display: flex; padding: 12px 0; padding-bottom: calc(12px + env(safe-area-inset-bottom)); z-index: 100; box-shadow: 0 -4px 20px rgba(0,0,0,0.4); }
        .nav-item { flex: 1; text-align: center; color: var(--sub); cursor: pointer; transition: 0.2s; } .nav-item.active { color: var(--blue); }
        .nav-item svg { width: 22px; height: 22px; margin-bottom: 4px; }
        .nav-lbl { font-size: 0.65rem; font-weight: 700; text-transform: uppercase; display: block; }
        .status-row { display: flex; justify-content: space-between; padding: 12px 0; border-bottom: 1px solid var(--border); font-size: 0.85rem; }
        .dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; margin-right: 8px; }
        .dot-Online { background: var(--green); box-shadow: 0 0 8px var(--green); }
        .dot-Offline { background: var(--red); box-shadow: 0 0 8px var(--red); }
        .history-table { width: 100%; border-collapse: collapse; }
        .history-table td, .history-table th { padding: 14px; border-bottom: 1px solid var(--border); font-size: 0.95rem; }
    </style>
</head>
<body>
    <div class="container">
        <div id="t-live" class="tab-content active">
            <div class="header"><div><h1>Environment</h1><span style="color:var(--sub); font-size:0.85rem;">Last Poll: $Timestamp</span></div><div class="badge">$Status</div></div>
            <div class="grid">
                <div class="card"><div class="m-lbl">Latest Average</div><div class="m-val" style="color:$SCol">$CurrentTemp&deg;</div></div>
                <div class="card"><div class="m-lbl">Yesterday Average</div><div class="m-val">$YestAvg&deg;</div></div>
            </div>
            <div class="card" style="padding:15px;">
                <div class="controls"><button onclick="ur(24, this)" class="active">24H</button><button onclick="ur(72, this)">3D</button><button onclick="ur(168, this)">7D</button></div>
                <div style="height:350px;"><canvas id="c-live"></canvas></div>
            </div>
            <div class="card"><div class="m-lbl">Node temp</div><div id="status-feed"></div></div>
        </div>
        <div id="t-hist" class="tab-content">
            <div class="header"><h1>Daily Log</h1></div>
            <div class="card" style="height:280px; margin-bottom:20px; padding:15px;"><canvas id="c-hist"></canvas></div>
            <div class="card" style="padding:0; overflow-x:auto;"><table class="history-table" id="h-table"><thead><tr><th>DATE</th><th>AVG</th><th>MAX</th><th>MIN</th></tr></thead><tbody></tbody></table></div>
            <button style="background:var(--blue); color:white; border:none; padding:16px; border-radius:12px; width:100%; font-weight:800; cursor:pointer;" onclick="dl()">Download Summary CSV</button>
        </div>
    </div>
    <nav class="nav">
        <div class="nav-item active" onclick="go('live', this)">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="22 12 18 12 15 21 9 3 6 12 2 12"></polyline></svg>
            <span class="nav-lbl">Monitor</span>
        </div>
        <div class="nav-item" onclick="go('hist', this)">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="18" rx="2" ry="2"></rect><line x1="16" y1="2" x2="16" y2="6"></line><line x1="8" y1="2" x2="8" y2="6"></line><line x1="3" y1="10" x2="21" y2="10"></line></svg>
            <span class="nav-lbl">History</span>
        </div>
    </nav>
    <script>
        const liveD = $LiveJson; const histD = $HistoryChartJson; const tableD = $HistoryTableJson; const statD = $StatusJson;
        function go(t, el) {
            document.querySelectorAll('.tab-content').forEach(c => c.classList.remove('active'));
            document.getElementById('t-' + t).classList.add('active');
            document.querySelectorAll('.nav-item').forEach(i => i.classList.remove('active'));
            el.classList.add('active');
        }
        const ctxL = document.getElementById('c-live').getContext('2d');
        const lChart = new Chart(ctxL, {
            type: 'line',
            data: { datasets: [{ data: liveD, borderColor: '#3b82f6', backgroundColor: 'rgba(59,130,246,0.1)', fill: true, pointRadius: 0, tension: 0.3 }] },
            options: { responsive: true, maintainAspectRatio: false, scales: { x: { type: 'time', grid: { color: '#334155' }, ticks: { color: '#94a3b8' } }, y: { grid: { color: '#334155' }, ticks: { color: '#94a3b8' } } }, plugins: { legend: { display: false } } }
        });
        function ur(h, el) {
            const cut = new Date(new Date().getTime() - (h*3600000));
            lChart.options.scales.x.min = cut.toISOString(); lChart.update();
            document.querySelectorAll('.controls button').forEach(b => b.classList.remove('active')); el.classList.add('active');
        }
        ur(24, document.querySelector('.controls button'));
        new Chart(document.getElementById('c-hist').getContext('2d'), {
            type: 'bar',
            data: { datasets: [{ data: histD, backgroundColor: '#10b981', borderRadius: 6 }] },
            options: { responsive: true, maintainAspectRatio: false, scales: { x: { type: 'time', time: { unit: 'day', displayFormats: { day: 'MMM d' } }, ticks: { color: '#94a3b8' } }, y: { grid: { color: '#334155', borderDash: [5,5] }, ticks: { color: '#94a3b8' }, suggestedMax: 30 } }, plugins: { legend: { display: false } } }
        });
        const feed = document.getElementById('status-feed');
        if(statD) {
            statD.forEach(function(s) {
                const row = document.createElement('div'); row.className = 'status-row';
                const nSpan = document.createElement('span');
                const dot = document.createElement('span'); dot.className = 'dot dot-' + s.Status;
                nSpan.appendChild(dot); nSpan.appendChild(document.createTextNode(s.Name));
                const vSpan = document.createElement('span'); vSpan.style.color = 'var(--sub)'; vSpan.textContent = s.Val;
                row.appendChild(nSpan); row.appendChild(vSpan); feed.appendChild(row);
            });
        }
        const tb = document.querySelector('#h-table tbody');
        tableD.forEach(function(r) {
            const tr = document.createElement('tr');
            const c1 = document.createElement('td'); c1.textContent = r.Date; tr.appendChild(c1);
            const c2 = document.createElement('td'); const b = document.createElement('b'); b.textContent = r.Avg + '°'; c2.appendChild(b); tr.appendChild(c2);
            const c3 = document.createElement('td'); c3.style.color = 'var(--red)'; c3.textContent = r.Max + '°'; tr.appendChild(c3);
            const c4 = document.createElement('td'); c4.style.color = 'var(--blue)'; c4.textContent = r.Min + '°'; tr.appendChild(c4);
            tb.appendChild(tr);
        });
        function dl() {
            let csv = 'Date,Avg,Max,Min\n';
            for (let i = 0; i < tableD.length; i++) { csv += tableD[i].Date + ',' + tableD[i].Avg + ',' + tableD[i].Max + ',' + tableD[i].Min + '\n'; }
            const blob = new Blob([csv], { type: 'text/csv' });
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a'); a.setAttribute('href', url); a.setAttribute('download', 'summary.csv'); a.click();
        }
        setTimeout(function(){ location.reload(); }, 300000);
    </script>
</body>
</html>
"@

    $HtmlContent | Out-File -FilePath $HtmlPath -Encoding UTF8
    Write-Host "[SUCCESS] Dashboard v30-Archive-Icons Published." -ForegroundColor Cyan
} finally {
    if ($mutex) { $mutex.ReleaseMutex(); $mutex.Dispose() }
}
