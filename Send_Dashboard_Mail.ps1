# ============================================================
#  MTN Dashboard CRBT+Lyrics and Callerfeel - send by e-mail
# ============================================================
#  Sends "MTN Dashboard CRBT+Lyrics and Callerfeel.html" as an attachment
#  through the Outlook desktop app (already signed in on this PC), with the
#  Key Insight / Highlights / Lowlights screenshots shown in the mail body.
#
#  Screenshots are read from the Mail_Screenshots subfolder (PNG files, shown
#  in file-name order):
#     1_CRBT_Lyrics_Key_Insight.png
#     1_CRBT_Lyrics_Highlights_Lowlights.png
#     2_Callerfeel_Key_Insight.png
#     2_Callerfeel_Highlights_Lowlights.png
#  Replace these PNGs whenever the dashboard data is refreshed.
#
#  Usage:  Send_Dashboard_Mail.ps1            -> sends the mail
#          Send_Dashboard_Mail.ps1 -Preview   -> opens the mail for review, does not send
# ============================================================
param([switch]$Preview)

$ErrorActionPreference = 'Stop'
$dir      = Split-Path -Parent $MyInvocation.MyCommand.Path
$htmlFile = Join-Path $dir 'MTN Dashboard CRBT+Lyrics and Callerfeel.html'
$shotDir  = Join-Path $dir 'Mail_Screenshots'

# Recipients are read from Mail_Recipients.txt (one e-mail address per line, '#' = comment).
# That file is NOT stored in git - copy Mail_Recipients.example.txt to Mail_Recipients.txt and edit it.
$recipFile = Join-Path $dir 'Mail_Recipients.txt'
if (-not (Test-Path -LiteralPath $recipFile)) {
    Write-Host "[ERROR] Mail_Recipients.txt not found next to this script. Copy Mail_Recipients.example.txt to Mail_Recipients.txt and add the addresses." -ForegroundColor Red
    exit 1
}
$recipients = @(Get-Content -LiteralPath $recipFile | ForEach-Object { $_.Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') })
$subject    = 'MTN Dashboard CRBT+Lyrics and Callerfeel - ' + (Get-Date -Format 'dd-MMM-yyyy')

if (-not (Test-Path -LiteralPath $htmlFile)) {
    Write-Host "[ERROR] Dashboard file not found: $htmlFile" -ForegroundColor Red
    Write-Host "        Run Run_Dashboards.bat first so the dashboard is generated." -ForegroundColor Red
    exit 1
}

# Screenshot -> section heading shown above it in the mail
$sections = @(
    @{ File = '1_CRBT_Lyrics_Key_Insight.png';              Title = 'CRBT + LYRICS - Key Insight' },
    @{ File = '1_CRBT_Lyrics_Highlights_Lowlights.png';     Title = 'CRBT + LYRICS - Highlights / Lowlights' },
    @{ File = '2_Callerfeel_Key_Insight.png';               Title = 'CALLERFEEL - Key Insight' },
    @{ File = '2_Callerfeel_Highlights_Lowlights.png';      Title = 'CALLERFEEL - Highlights / Lowlights' }
)

try {
    $outlook = New-Object -ComObject Outlook.Application
} catch {
    Write-Host "[ERROR] Could not connect to Outlook. Make sure Outlook desktop is installed and signed in." -ForegroundColor Red
    exit 1
}

# Builds the mail. $withSignature loads the default signature through the inspector;
# $inline puts the screenshots in the body (otherwise they are attached as plain files).
function New-DashboardMail([bool]$withSignature, [bool]$inline) {
    $m = $outlook.CreateItem(0)         # olMailItem
    $m.Subject = $subject
    foreach ($r in $recipients) {
        $rcp = $m.Recipients.Add($r)
        $rcp.Type = 1                   # olTo
    }
    $null = $m.Recipients.ResolveAll()

    $signatureHtml = ''
    if ($withSignature) {
        try { $null = $m.GetInspector; $signatureHtml = $m.HTMLBody } catch { $signatureHtml = '' }
    }

    $m.Attachments.Add($htmlFile) | Out-Null

    $body  = '<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#000000;">'
    $body += '<p>Hi,</p>'
    $body += '<p>Please find attached the Dashboard of CRBT+Lyrics and Callerfeel.</p>'
    $i = 0
    foreach ($s in $sections) {
        $png = Join-Path $shotDir $s.File
        if (-not (Test-Path -LiteralPath $png)) {
            Write-Host "[WARN] Screenshot missing, skipped: $($s.File)" -ForegroundColor Yellow
            continue
        }
        $i++
        $att = $m.Attachments.Add($png, 1, 0, $s.File)     # olByValue
        if ($inline) {
            $cid = "shot$i@dashboard"
            $att.PropertyAccessor.SetProperty('http://schemas.microsoft.com/mapi/proptag/0x3712001F', $cid)   # Content-ID
            $body += "<p style=`"margin:14px 0 4px 0;`"><b>$($s.Title)</b></p>"
            $body += "<img src=`"cid:$cid`" width=`"900`" style=`"width:900px;max-width:100%;border:1px solid #d6e2e6;`" alt=`"$($s.Title)`">"
        }
    }
    if (-not $inline) { $body += '<p>(Key Insight / Highlights / Lowlights screenshots are attached.)</p>' }
    $body += '</div>'

    if ($signatureHtml -match '(?is)<body[^>]*>') {
        $insertAt = $signatureHtml.IndexOf($Matches[0]) + $Matches[0].Length
        $m.HTMLBody = $signatureHtml.Insert($insertAt, $body)
    } else {
        $m.HTMLBody = $body + $signatureHtml
    }
    return $m
}

if ($Preview) {
    $mail = New-DashboardMail $true $true
    $mail.Display()
    Write-Host "Mail opened for review (not sent)." -ForegroundColor Cyan
    exit 0
}

# Try the full version first; if Outlook refuses to send it, retry in simpler forms.
$attempts = @(
    @{ Sig = $true;  Inline = $true;  Name = 'with signature + screenshots in body' },
    @{ Sig = $false; Inline = $true;  Name = 'screenshots in body (no signature)' },
    @{ Sig = $false; Inline = $false; Name = 'screenshots as attachments' }
)
foreach ($t in $attempts) {
    $mail = $null
    try {
        $mail = New-DashboardMail $t.Sig $t.Inline
        $mail.Send()
        Write-Host "Mail sent to: $($recipients -join ', ')  [$($t.Name)]" -ForegroundColor Green
        exit 0
    } catch {
        Write-Host "[WARN] Send failed ($($t.Name)): $($_.Exception.Message)" -ForegroundColor Yellow
        try { if ($mail) { $mail.Delete() } } catch { }
    }
}

# Last resort: open the finished mail so it can be sent with one click.
Write-Host "[WARN] Automatic send did not work - opening the mail in Outlook, please click Send." -ForegroundColor Yellow
try { $mail = New-DashboardMail $true $true; $mail.Display(); exit 0 }
catch { Write-Host "[ERROR] $($_.Exception.Message)" -ForegroundColor Red; exit 1 }
