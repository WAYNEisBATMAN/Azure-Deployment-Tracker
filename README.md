# Azure DevOps Deployment Tracker

A powerful PowerShell script to fetch, analyze, and export Azure DevOps environment deployment history with comprehensive statistics and Excel reporting.

## ✨ Features

- 📊 **Automated Deployment History Retrieval** - Fetch deployment records from multiple Azure DevOps environments
- 📈 **Statistical Analysis** - Generate deployment statistics by application and environment type (SYT, INT, AMS, PRD)
- 📑 **Excel Export** - Professional Excel reports with two sheets: detailed deployments and statistics summary
- 🕐 **Timezone Support** - Automatic IST to UTC conversion for accurate date filtering
- 🎯 **Smart Filtering** - Exclude specific deployment statuses and filter by date range
- 🔄 **Duplicate Detection** - Removes duplicate pipeline runs automatically
- 📊 **Progress Tracking** - Choose between consolidated progress bar or detailed per-environment display
- 💾 **Auto-naming** - Prevents file overwrites with automatic numbering (file(1).xlsx, file(2).xlsx)
- ✅ **Connection Validation** - Tests Azure DevOps authentication before processing

## 📋 Prerequisites

- Windows PowerShell 5.1 or PowerShell Core 7+
- Microsoft Excel (for Excel export functionality)
- Azure DevOps Personal Access Token (PAT) with read permissions for:
  - Environment (Read)
  - Build (Read)

## 🚀 Quick Start

### 1. Clone the Repository

```bash
git clone https://github.com/username/Env-Deployment-Tracker.git
cd azdo-deployment-tracker
```

### 2. Configure the Script

Create a `config.json` file in the script directory:

```json
{
  "azureDevOps": {
    "organizationUrl": "https://dev.azure.com/your-organization",
    "projectName": "YourProjectName",
    "pat": "your-personal-access-token"
  },
  "environmentNames": [
    "aem-syt-ap1",
    "aem-int-ap1",
    "hybris-ecm-syt-ap1",
    "cis-syt",
    "sis-int"
  ],
  "dateRange": {
    "startDate": "2025-11-01 00:00:00",
    "endDate": "2025-11-30 23:59:59"
  },
  "filters": {
    "excludeStatuses": ["canceled", "skipped", "failed"]
  },
  "output": {
    "excelOutputPath": "./output/deployment-stats.xlsx"
  },
  "consolidatedProgressMode": true
}
```

### 3. Run the Script

```powershell
.\Env-Deployment-Tracker.ps1
```

Or specify a custom config file:

```powershell
.\Env-Deployment-Tracker.ps1 -ConfigFile ".\custom-config.json"
```

## 📊 Output

### Excel Report Structure

The script generates an Excel workbook with two sheets:

#### **Sheet 1: Deployments**
Contains detailed deployment records with columns:
- **Environment** - Environment name (e.g., aem-syt-ap1)
- **DeploymentDate** - Date of deployment in yyyy-MM-dd format (IST)
- **Status** - Deployment status (succeeded, failed, etc.)
- **PipelineName** - Name of the pipeline
- **RunName** - Pipeline run identifier
- **DeploymentId** - Unique deployment ID

Features:
- Auto-filter enabled on all columns
- Frozen header row for easy scrolling
- Center-aligned cells
- Custom column widths for readability
- Sorted by deployment date (oldest to newest)
- Borders for all cells

#### **Sheet 2: Stats**
Application-wise deployment statistics:

| Application | SYT | INT | AMS | PRD | Total Per App |
|-------------|-----|-----|-----|-----|---------------|
| AEM         | 174 | 85  | 16  | 17  | 292           |
| ECM         | 172 | 104 | 17  | 36  | 329           |
| OMS         | 0   | 0   | 19  | 26  | 45            |
| CIS         | 1   | 6   | 2   | 14  | 23            |
| SIS         | 1   | 6   | 2   | 14  | 23            |
| RR          | 3   | 6   | 2   | 14  | 25            |
| ApptusGW    | 0   | 5   | 2   | 14  | 21            |
| Notification| 2   | 3   | 2   | 2   | 9             |
| **Total Per Env** | **353** | **215** | **62** | **137** | **767** |

Features:
- Table positioned at E5 for professional layout
- Color-coded headers (green) and application column
- Bold and highlighted totals row (yellow)
- Center-aligned data
- Auto-fitted columns

## ⚙️ Configuration Options

### Required Settings

| Setting | Description | Example |
|---------|-------------|---------|
| `organizationUrl` | Your Azure DevOps organization URL | `https://dev.azure.com/myorg` |
| `projectName` | Project name in Azure DevOps | `MyProject` |
| `pat` | Personal Access Token | `abcdef123456...` |
| `environmentNames` | Array of environment names to track | `["env-1", "env-2"]` |
| `startDate` | Start date in IST (yyyy-MM-dd HH:mm:ss) | `2025-11-01 00:00:00` |
| `endDate` | End date in IST (yyyy-MM-dd HH:mm:ss) | `2025-11-30 23:59:59` |

### Optional Settings

| Setting | Description | Default |
|---------|-------------|---------|
| `excludeStatuses` | Deployment statuses to exclude | `["canceled", "skipped"]` |
| `consolidatedProgressMode` | Use single-line progress bar | `true` |
| `excelOutputPath` | Output file path | `./deployment-stats.xlsx` |

## 🎯 Application Pattern Matching

The script automatically categorizes deployments by application using regex patterns:

| Application | Pattern | Example Environments |
|-------------|---------|---------------------|
| AEM | `^aem-` | aem-syt-ap1, aem-int-eu1 |
| ECM | `^hybris-.*-ecm-` | hybris-ecm-syt-ap1 |
| OMS | `^hybris-.*-oms-` | hybris-oms-int-ap1 |
| SIS | `^sis-` | sis-syt, sis-int |
| CIS | `^cis-` | cis-syt, cis-int |
| RR | `^reviews-` | reviews-int |
| Notification | `^notification-gateway-` | notification-gateway-syt |
| ApptusGW | `^apptus-gateway-` | apptus-gateway-int |

### Environment Type Matching

Environments are categorized by type based on naming patterns:
- **SYT** - Matches `-syt` or `-syt-` in environment name
- **INT** - Matches `-int` or `-int-` in environment name
- **AMS** - Matches `-ams` or `-ams-` in environment name
- **PRD** - Matches `-prd` or `-prd-` in environment name

## 🔧 Advanced Usage

### Progress Display Modes

**Consolidated Mode** (Default - `consolidatedProgressMode: true`):
```
[####################--------------------] 50% | [58/116] Processing...
```
- Shows single-line progress bar
- Updates in real-time
- Clean, minimal output

**Detailed Mode** (`consolidatedProgressMode: false`):
```
[58/116] hybris-ecm-int-ap1 -> 23 deployments
[59/116] hybris-oms-int-ap1 -> 15 deployments
```
- Shows individual environment progress
- Displays deployment count per environment
- Useful for debugging

### Custom Date Ranges

The script accepts dates in IST timezone and automatically converts to UTC for API queries:

```json
"dateRange": {
  "startDate": "2025-01-01 00:00:00",
  "endDate": "2025-12-31 23:59:59"
}
```

**Note:** All dates in the configuration are in IST (India Standard Time). The script handles UTC conversion internally.

### Filtering Deployments

Exclude specific deployment statuses from the report:

```json
"filters": {
  "excludeStatuses": ["canceled", "skipped", "failed"]
}
```

Common statuses:
- `succeeded` - Successful deployments
- `failed` - Failed deployments
- `canceled` - Canceled deployments
- `skipped` - Skipped deployments

### Unique File Naming

If the output file already exists, the script automatically appends a number:
- `deployment-stats.xlsx` → `deployment-stats(1).xlsx`
- `deployment-stats(1).xlsx` → `deployment-stats(2).xlsx`

This prevents accidental overwrites and keeps historical exports.

## 📝 Sample Output

```
Configuration loaded successfully
Azure DevOps connection successful
Configuration validated successfully

========================================
       Deployment History Tracker
========================================
Organization:      myorg
Project:           MyProject
Date Range (IST):  01-11-2025 00:00:00 to 30-11-2025 23:59:59
Environments:      116 to process
Progress Mode:     Consolidated
Output File:       C:\output\deployment-stats.xlsx
========================================

Fetching environment IDs...
[########################################] 100% | [116/116] Complete!
Successfully mapped: 116 environments

Fetching deployment history...
[########################################] 100% | [116/116] Complete!
Total deployments collected: 767

Generating statistics...
Exporting to Excel...
Excel file created: C:\output\env-deployment-tracker.xlsx

========================================
         EXECUTION COMPLETED
========================================
Total Time Taken:   0h 2m 34s
Started at:         10-11-2025 14:30:15
Completed at:       10-11-2025 14:32:49
========================================
```

## 🔒 Security Best Practices

1. **Never commit `config.json` with PAT** - Add to `.gitignore`
   ```gitignore
   config.json
   *.xlsx
   *.csv
   ```

2. **Use environment variables** for sensitive data:
   ```powershell
   $config.azureDevOps.pat = $env:AZDO_PAT
   ```

3. **Rotate PATs regularly** - Set expiration dates in Azure DevOps

4. **Grant minimum permissions** - Only Environment (Read) and Build (Read)

5. **Protect config files** - Use file system permissions to restrict access

## 🐛 Troubleshooting

### Common Issues

**Error: "Configuration file not found"**
- Ensure `config.json` exists in the script directory
- Check the file path if using `-ConfigFile` parameter
- Verify file extension is `.json`

**Error: "Azure DevOps authentication failed"**
- Verify PAT is correct and not expired
- Check organization URL format: `https://dev.azure.com/orgname`
- Ensure PAT has required permissions (Environment Read, Build Read)
- Test PAT manually in a browser

**Error: "Failed to export Excel"**
- Verify Microsoft Excel is installed
- Check if output directory exists and is writable
- Close any open Excel files with the same name

**No deployments found**
- Verify date range is correct (dates should be in IST timezone)
- Check environment names match exactly in Azure DevOps (case-sensitive)
- Ensure PAT has access to the environments
- Try a wider date range to test

**Progress bar not updating / flashing**
- This is normal behavior - PowerShell native progress is disabled
- Custom progress bar updates in real-time
- Try setting `consolidatedProgressMode: false` for detailed view
- Try setting `consolidatedProgressMode: true` for consolidated view

**Stats table showing zeros**
- Check if environment names match the expected patterns
- Verify deployments exist in the date range
- Review the "Application Pattern Matching" section above

## 🎓 How It Works

1. **Configuration Loading** - Reads and validates `config.json`
2. **Connection Test** - Verifies Azure DevOps authentication
3. **Environment Resolution** - Maps environment names to internal IDs
4. **Deployment Fetching** - Retrieves deployment history with pagination
5. **Duplicate Removal** - Filters out duplicate pipeline runs
6. **Date Filtering** - Applies IST date range (converts to UTC internally)
7. **Statistical Analysis** - Groups deployments by application and environment type
8. **Excel Export** - Generates formatted Excel workbook with two sheets

## 📊 Version History

- **v2.0** (2025-11-10)
  - Added connection validation before processing
  - Improved progress display modes
  - Enhanced error handling
  - Added automatic file naming
  - Simplified configuration validation

- **v1.0** (Initial Release)
  - Basic deployment tracking
  - Excel export functionality
  - Statistical analysis

---

Made with ❤️ for Release Team
