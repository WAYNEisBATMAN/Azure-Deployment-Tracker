# =============================================
# Azure DevOps Deployment Tracker
# =============================================

param([string]$ConfigFile = ".\config.json")

$ProgressPreference = 'SilentlyContinue'
$executionStartTime = Get-Date

# ============================================
# LOAD & VALIDATE CONFIGURATION
# ============================================
if (-not (Test-Path $ConfigFile)) { Write-Error "Configuration file not found: $ConfigFile"; exit 1 }

$config = Get-Content -Path $ConfigFile -Raw | ConvertFrom-Json
Write-Host "Configuration loaded successfully" -ForegroundColor Green

# Validate required fields
@('organizationUrl', 'projectName', 'pat') | ForEach-Object {
    if ([string]::IsNullOrWhiteSpace($config.azureDevOps.$_)) { Write-Error "$_ is missing in config"; exit 1 }
}

# Test Azure DevOps connection
try {
    $testUrl = "$($config.azureDevOps.organizationUrl)/_apis/projects?api-version=7.1"
    $base64Pat = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(":$($config.azureDevOps.pat)"))
    Invoke-RestMethod -Uri $testUrl -Headers @{Authorization = "Basic $base64Pat" } -Method Get -ErrorAction Stop | Out-Null
    Write-Host "Azure DevOps connection successful" -ForegroundColor Green
}
catch {
    Write-Error "Azure DevOps authentication failed. Check your organization URL and PAT"
    exit 1
}

Write-Host "Configuration validated successfully" -ForegroundColor Green

# Extract configuration
$orgUrl, $project, $pat = $config.azureDevOps.organizationUrl, $config.azureDevOps.projectName, $config.azureDevOps.pat
$headers = @{ Authorization = "Basic $([Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(":$pat")))" }
$istTimeZone = [System.TimeZoneInfo]::FindSystemTimeZoneById("India Standard Time")

# Parse and convert dates
$startDateTimeIST = [DateTime]::Parse($config.dateRange.startDate)
$endDateTimeIST = [DateTime]::Parse($config.dateRange.endDate)
$startDateTimeUTC = [System.TimeZoneInfo]::ConvertTimeToUtc($startDateTimeIST, $istTimeZone)
$endDateTimeUTC = [System.TimeZoneInfo]::ConvertTimeToUtc($endDateTimeIST, $istTimeZone)

# Get progress mode (default to consolidated)
$useConsolidated = if ($config.PSObject.Properties['consolidatedProgressMode']) { $config.consolidatedProgressMode } else { $true }

# ============================================
# HELPER FUNCTIONS
# ============================================
function Get-EnvironmentId($envName) {
    try {
        $response = Invoke-RestMethod -Uri "$orgUrl/$project/_apis/distributedtask/environments?name=$envName&api-version=7.1-preview.1" -Headers $headers -Method Get
        return $response.value[0].id
    }
    catch { return $null }
}

function Get-UniqueFilePath($filePath) {
    if (-not (Test-Path $filePath)) { return $filePath }
    $dir, $name, $ext = [System.IO.Path]::GetDirectoryName($filePath), [System.IO.Path]::GetFileNameWithoutExtension($filePath), [System.IO.Path]::GetExtension($filePath)
    $counter = 1
    while (Test-Path ($newPath = Join-Path $dir "$name($counter)$ext")) { $counter++ }
    return $newPath
}

function Get-DeploymentStats($deployments) {
    $apps = @(
        @{Name = 'AEM'; Pattern = '^aem-' }, @{Name = 'ECM'; Pattern = '^hybris-.*-ecm-' },
        @{Name = 'OMS'; Pattern = '^hybris-.*-oms-' }, @{Name = 'SIS'; Pattern = '^sis-' },
        @{Name = 'CIS'; Pattern = '^cis-' }, @{Name = 'RR'; Pattern = '^reviews-' },
        @{Name = 'Notification'; Pattern = '^notification-gateway-' }, @{Name = 'ApptusGW'; Pattern = '^apptus-gateway-' }
    )
    $envTypes = @('SYT', 'INT', 'AMS', 'PRD')
    $stats = @()
    
    foreach ($app in $apps) {
        $row = [PSCustomObject]@{ Application = $app.Name; SYT = 0; INT = 0; AMS = 0; PRD = 0; 'Total Per App' = 0 }
        foreach ($envType in $envTypes) {
            $count = ($deployments | Where-Object { $_.Environment.ToLower() -match $app.Pattern -and $_.Environment.ToLower() -match "-$($envType.ToLower())-|$($envType.ToLower())`$" }).Count
            $row.$envType = $count
            $row.'Total Per App' += $count
        }
        $stats += $row
    }
    
    $stats += [PSCustomObject]@{
        Application     = 'Total Per Env'
        SYT             = ($stats | Measure-Object -Property SYT -Sum).Sum
        INT             = ($stats | Measure-Object -Property INT -Sum).Sum
        AMS             = ($stats | Measure-Object -Property AMS -Sum).Sum
        PRD             = ($stats | Measure-Object -Property PRD -Sum).Sum
        'Total Per App' = ($stats | Measure-Object -Property 'Total Per App' -Sum).Sum
    }
    return $stats
}

function Show-Progress($current, $total, $label, [switch]$complete) {
    $percent = [math]::Round(($current / $total) * 100)
    $barLength = 40
    $filled = if ($complete) { 40 } else { [math]::Round(($percent / 100) * $barLength) }
    $bar = ("#" * $filled) + ("-" * ($barLength - $filled))
    $color = if ($complete) { 'Green' } else { 'Cyan' }
    Write-Host "`r[$bar] $percent% | [$current/$total] $label".PadRight(120) -ForegroundColor $color -NoNewline
    if ($complete) { Write-Host "" }
}

$finalPath = Get-UniqueFilePath $config.output.excelOutputPath

# Display execution plan
Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "       Deployment History Tracker" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Organization:      $($orgUrl -replace 'https://dev.azure.com/', '')" -ForegroundColor White
Write-Host "Project:           $project" -ForegroundColor White
Write-Host "Date Range (IST):  $($startDateTimeIST.ToString('dd-MM-yyyy HH:mm:ss')) to $($endDateTimeIST.ToString('dd-MM-yyyy HH:mm:ss'))" -ForegroundColor White
Write-Host "Environments:      $($config.environmentNames.Count) to process" -ForegroundColor White
Write-Host "Progress Mode:     $(if ($useConsolidated) { 'Consolidated' } else { 'Detailed' })" -ForegroundColor White
Write-Host "Output File:       $finalPath" -ForegroundColor White
Write-Host "========================================`n" -ForegroundColor Cyan

# ============================================
# FETCH ENVIRONMENT IDs
# ============================================
$environments = @()
$totalEnvs = $config.environmentNames.Count
Write-Host "Fetching environment IDs..." -ForegroundColor Cyan

for ($envCounter = 0; $envCounter -lt $config.environmentNames.Count; $envCounter++) {
    $envName = $config.environmentNames[$envCounter]
    if ($useConsolidated) {
        Show-Progress ($envCounter + 1) $totalEnvs "Resolving..."
    }
    elseif (($envCounter + 1) % 10 -eq 0) {
        Write-Host "  Resolved $($envCounter + 1) / $totalEnvs..." -ForegroundColor Gray
    }
    $envId = Get-EnvironmentId $envName
    if ($envId) { $environments += @{ name = $envName; id = $envId } }
}

if ($useConsolidated) {
    Show-Progress $totalEnvs $totalEnvs "Complete!" -complete
}
else {
    Write-Host "  Successfully mapped: $($environments.Count) environments" -ForegroundColor Green
    Write-Host ""
}
Write-Host "Successfully mapped: $($environments.Count) environments" -ForegroundColor Green
Write-Host ""

# ============================================
# FETCH DEPLOYMENTS
# ============================================
$results = @()
Write-Host "Fetching deployment history..." -ForegroundColor Cyan

for ($envProcessed = 0; $envProcessed -lt $environments.Count; $envProcessed++) {
    $env = $environments[$envProcessed]
    
    if ($useConsolidated) {
        Show-Progress ($envProcessed + 1) $environments.Count "Processing..."
    }
    else {
        Write-Host "`r[$($envProcessed + 1)/$($environments.Count)] $($env.name)".PadRight(10) -ForegroundColor Cyan -NoNewline
    }
    
    $baseUrl = "$orgUrl/$project/_apis/distributedtask/environments/$($env.id)/environmentdeploymentrecords"
    $allDeployments = @()
    $continuationToken = $null
    
    try {
        do {
            $url = "$baseUrl`?api-version=7.1-preview.1&`$top=100$(if ($continuationToken) { "&continuationToken=$continuationToken" })"
            $response = Invoke-WebRequest -Uri $url -Headers $headers -Method Get
            $data = ($response.Content | ConvertFrom-Json).value
            $allDeployments += $data
            
            $oldestInPage = ($data | Where-Object { $_.finishTime } | ForEach-Object { [DateTime]::Parse($_.finishTime) } | Measure-Object -Minimum).Minimum
            if ($oldestInPage -and $oldestInPage -lt $startDateTimeUTC) { break }
            
            $continuationToken = $response.Headers['x-ms-continuationtoken']
        } while ($continuationToken)
        
        $seenRuns = @{}
        $filteredCount = 0
        
        foreach ($deployment in $allDeployments) {
            if (-not $deployment.finishTime -or $deployment.result -in $config.filters.excludeStatuses) { continue }
            
            $deploymentFinishTimeUTC = [DateTime]::SpecifyKind([DateTime]::Parse($deployment.finishTime), [DateTimeKind]::Utc)
            if ($deploymentFinishTimeUTC -lt $startDateTimeUTC -or $deploymentFinishTimeUTC -gt $endDateTimeUTC) { continue }
            
            $runKey = "$($deployment.definition.id)-$($deployment.owner.id)"
            if ($seenRuns.ContainsKey($runKey)) { continue }
            
            $seenRuns[$runKey] = $true
            $filteredCount++
            
            $script:results += [PSCustomObject]@{
                Environment    = $env.name
                DeploymentDate = ([System.TimeZoneInfo]::ConvertTimeFromUtc($deploymentFinishTimeUTC, $istTimeZone)).ToString("yyyy-MM-dd")
                Status         = $deployment.result
                PipelineName   = $deployment.definition.name
                RunName        = if ($deployment.owner) { $deployment.owner.name } else { "N/A" }
                DeploymentId   = $deployment.id
            }
        }
        
        if (-not $useConsolidated) {
            Write-Host "`r[$($envProcessed + 1)/$($environments.Count)] $($env.name)".PadRight(10) -NoNewline
            Write-Host " -> $filteredCount deployments" -ForegroundColor Green
        }
    }
    catch {
        if (-not $useConsolidated) {
            Write-Host "`r[$($envProcessed + 1)/$($environments.Count)] $($env.name)".PadRight(10) -NoNewline
            Write-Host " -> FAILED: $($_.Exception.Message)" -ForegroundColor Red
        }
    }
}

if ($useConsolidated) { Show-Progress $environments.Count $environments.Count "Complete!" -complete }
Write-Host "Total deployments collected: $($results.Count)" -ForegroundColor Green

# ============================================
# EXPORT TO EXCEL
# ============================================
if ($results.Count -eq 0) { Write-Host "[WARNING] No deployments found in date range" -ForegroundColor Yellow; exit }

Write-Host "`nGenerating statistics..." -ForegroundColor Cyan
$statsData = Get-DeploymentStats $results

Write-Host "Exporting to Excel..." -ForegroundColor Cyan
$outputDir = Split-Path -Path $finalPath
if ($outputDir -and -not (Test-Path $outputDir)) { New-Item -ItemType Directory -Path $outputDir -Force | Out-Null }

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Add()
    
    # SHEET 1: Deployments
    $sheet1 = $workbook.Worksheets.Item(1)
    $sheet1.Name = "Deployments"
    
    $headers = @("Environment", "DeploymentDate", "Status", "PipelineName", "RunName", "DeploymentId")
    for ($i = 0; $i -lt $headers.Count; $i++) {
        $sheet1.Cells.Item(1, $i + 1) = $headers[$i]
        $sheet1.Cells.Item(1, $i + 1).Font.Bold = $true
        $sheet1.Cells.Item(1, $i + 1).Interior.Color = 12632256
    }
    
    $sortedResults = $results | Sort-Object DeploymentDate
    for ($rowNum = 0; $rowNum -lt $sortedResults.Count; $rowNum++) {
        $dep = $sortedResults[$rowNum]
        $excelRow = $rowNum + 2
        $sheet1.Cells.Item($excelRow, 1) = $dep.Environment
        $sheet1.Cells.Item($excelRow, 2) = $dep.DeploymentDate
        $sheet1.Cells.Item($excelRow, 3) = $dep.Status
        $sheet1.Cells.Item($excelRow, 4) = $dep.PipelineName
        $sheet1.Cells.Item($excelRow, 5) = $dep.RunName
        $sheet1.Cells.Item($excelRow, 6) = $dep.DeploymentId
    }
    
    $usedRange = $sheet1.UsedRange
    $usedRange.Borders.LineStyle = 1
    $usedRange.HorizontalAlignment = -4108
    $usedRange.VerticalAlignment = -4108
    $sheet1.Columns.AutoFit() | Out-Null
    $sheet1.Columns.Item(2).ColumnWidth = 20
    $sheet1.Columns.Item(3).ColumnWidth = 10
    $sheet1.Columns.Item(5).ColumnWidth = 25
    $sheet1.Columns.Item(6).ColumnWidth = 20
    $usedRange.AutoFilter() | Out-Null
    $excel.ActiveWindow.SplitRow = 1
    $excel.ActiveWindow.FreezePanes = $true
    
    # SHEET 2: Stats
    $sheet2 = $workbook.Worksheets.Add([System.Reflection.Missing]::Value, $sheet1)
    $sheet2.Name = "Stats"
    
    $startRow, $startCol = 5, 5
    $statsHeaders = @("Application", "SYT", "INT", "AMS", "PRD", "Total Per App")
    
    for ($i = 0; $i -lt $statsHeaders.Count; $i++) {
        $sheet2.Cells.Item($startRow, $startCol + $i) = $statsHeaders[$i]
        $sheet2.Cells.Item($startRow, $startCol + $i).Font.Bold = $true
        $sheet2.Cells.Item($startRow, $startCol + $i).Interior.Color = 5287936
    }
    
    $orderedApps = @('AEM', 'ECM', 'OMS', 'CIS', 'SIS', 'RR', 'ApptusGW', 'Notification')
    $orderedStats = $orderedApps | ForEach-Object { $app = $_; $statsData | Where-Object { $_.Application -eq $app } | Select-Object -First 1 } | Where-Object { $_ }
    $orderedStats += $statsData | Where-Object { $_.Application -eq 'TOTAL Per Env' }
    
    for ($statsRow = 0; $statsRow -lt $orderedStats.Count; $statsRow++) {
        $stat = $orderedStats[$statsRow]
        $excelRow = $startRow + 1 + $statsRow
        
        $sheet2.Cells.Item($excelRow, $startCol) = $stat.Application
        $sheet2.Cells.Item($excelRow, $startCol + 1) = $stat.SYT
        $sheet2.Cells.Item($excelRow, $startCol + 2) = $stat.INT
        $sheet2.Cells.Item($excelRow, $startCol + 3) = $stat.AMS
        $sheet2.Cells.Item($excelRow, $startCol + 4) = $stat.PRD
        $sheet2.Cells.Item($excelRow, $startCol + 5) = $stat.'Total Per App'
        $sheet2.Cells.Item($excelRow, $startCol).Interior.Color = 5287936
        
        if ($stat.Application -eq 'TOTAL Per Env') {
            for ($col = $startCol; $col -le ($startCol + 5); $col++) {
                $sheet2.Cells.Item($excelRow, $col).Font.Bold = $true
                $sheet2.Cells.Item($excelRow, $col).Interior.Color = 65535
            }
        }
    }
    
    $lastStatsRow = $startRow + $orderedStats.Count
    $tableRange = $sheet2.Range($sheet2.Cells.Item($startRow, $startCol), $sheet2.Cells.Item($lastStatsRow, $startCol + 5))
    $tableRange.Borders.LineStyle = 1
    $tableRange.HorizontalAlignment = -4108
    $sheet2.Range("E:J").Columns.AutoFit() | Out-Null
    
    # Save and cleanup
    $workbook.SaveAs($finalPath)
    $workbook.Close()
    $excel.Quit()
    
    @($sheet2, $sheet1, $workbook, $excel) | ForEach-Object { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($_) | Out-Null }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    
    Write-Host "Excel file created: $finalPath" -ForegroundColor Green
}
catch {
    Write-Error "Failed to export Excel: $_"
    $csvPath = $finalPath -replace '\.xlsx$', '.csv'
    $results | Export-Csv -Path $csvPath -NoTypeInformation
    Write-Host "CSV file created: $csvPath" -ForegroundColor Green
}

# ============================================
# EXECUTION COMPLETED
# ============================================
$executionEndTime = Get-Date
$duration = $executionEndTime - $executionStartTime

Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "         EXECUTION COMPLETED" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Total Time Taken:   $([math]::Floor($duration.TotalHours))h $($duration.Minutes)m $($duration.Seconds)s" -ForegroundColor White
Write-Host "Started at:         $($executionStartTime.ToString('dd-MM-yyyy HH:mm:ss'))" -ForegroundColor White
Write-Host "Completed at:       $($executionEndTime.ToString('dd-MM-yyyy HH:mm:ss'))" -ForegroundColor White
Write-Host "========================================" -ForegroundColor Cyan
