<#
.SYNOPSIS
    Commits all changes, pushes them, and emails a "new version" notice.

.EXAMPLE
    .\release.ps1 "Added the export to PDF button and fixed the date bug"
#>
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string]$Message,

    [switch]$NoPush   # use -NoPush if you only want to commit locally
)

# ======================= CONFIGURATION =======================
$To          = @("charton.r78330@gmail.com")   # one or more addresses
$From        = "charton.r78330@gmail.com"
$SmtpServer  = "smtp.gmail.com"             # Outlook/Hotmail: smtp-mail.outlook.com
$SmtpPort    = 587
$ProjectName = "Genopresse project"
$CredFile    = Join-Path $env:USERPROFILE ".git-notify-cred.xml"
# =============================================================

$ErrorActionPreference = "Stop"

function Invoke-Git {
    param([Parameter(ValueFromRemainingArguments = $true)][string[]]$GitArgs)
    & git @GitArgs
    if ($LASTEXITCODE -ne 0) {
        throw "git $($GitArgs -join ' ') failed (exit code $LASTEXITCODE)."
    }
}

# --- 1. Sanity checks -------------------------------------------------------
if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
    throw "git is not installed or not in PATH."
}
& git rev-parse --is-inside-work-tree *> $null
if ($LASTEXITCODE -ne 0) {
    throw "This folder is not a git repository. Run the script from your project folder."
}
if (-not (Test-Path $CredFile)) {
    throw "Email credentials not found. Run this once first:`n  Get-Credential | Export-Clixml `"$CredFile`""
}

$changes = & git status --porcelain
if (-not $changes) {
    Write-Host "Nothing to commit - no email sent." -ForegroundColor Yellow
    exit 0
}

# --- 2. Commit (and push) ---------------------------------------------------
Invoke-Git add -A
Invoke-Git commit -m $Message

$hash = (& git rev-parse --short HEAD).Trim()
$date = Get-Date -Format "dd/MM/yyyy HH:mm"

if (-not $NoPush) {
    if (& git remote) {
        Invoke-Git push
    } else {
        Write-Host "No remote configured - skipping push." -ForegroundColor Yellow
    }
}

# --- 3. Send the email ------------------------------------------------------
$body = @"
Hello,

A new version of $ProjectName is available.

What's new:
$Message

Version: $hash ($date)
"@
$cred = Import-Clixml $CredFile
$mail = New-Object System.Net.Mail.MailMessage
$smtp = New-Object System.Net.Mail.SmtpClient($SmtpServer, $SmtpPort)
try {
    $mail.From = $From
    foreach ($addr in $To) { $mail.To.Add($addr) }
    $mail.Subject         = "[$ProjectName] New version available"
    $mail.Body            = $body
    $mail.BodyEncoding    = [System.Text.Encoding]::UTF8
    $mail.SubjectEncoding = [System.Text.Encoding]::UTF8

    $smtp.EnableSsl   = $true
    $smtp.Credentials = $cred.GetNetworkCredential()
    $smtp.Send($mail)
    Write-Host "Committed $hash and notified: $($To -join ', ')" -ForegroundColor Green
}
catch {
    Write-Host "Commit $hash was made, but the email failed: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
finally {
    $mail.Dispose()
    $smtp.Dispose()
}
