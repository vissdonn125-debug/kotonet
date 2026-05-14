<#
.SYNOPSIS
  メール送信ラッパー（Outlook COM / SMTP / Graph API 切替）
.DESCRIPTION
  appsettings.json の mail.method で送信方式を切り替える。
  Phase 1 MVP は outlook_com と smtp を実装。graph_api は Phase 4 で追加。

  Send-DocumentMail は成功時に下記ハッシュテーブルを返す。失敗時は throw。
    @{
      Success      = $true
      Method       = "outlook_com" | "smtp"
      Confirmation = "OutboxOnly" | "Delivered"
      Notes        = "ログ備考欄に残す文字列"
    }
  Outlook COM の Send() はサーバー送信ではなく送信トレイ投入までの確認である点を
  Notes に明記する（実送信は Outlook 側で行われる）。
#>

function Send-DocumentMail {
    param(
        [Parameter(Mandatory)]$RoutingEntry,
        [Parameter(Mandatory)][string]$AttachmentPath,
        [Parameter(Mandatory)]$AppSettings,
        [hashtable]$TemplateVars = @{}
    )
    $method = $AppSettings.mail.method
    $subject = [string]$RoutingEntry.subject
    $body = [string]$RoutingEntry.body
    foreach ($k in $TemplateVars.Keys) {
        $val = [string]$TemplateVars[$k]
        $subject = $subject.Replace("{$k}", $val)
        $body = $body.Replace("{$k}", $val)
    }

    $sizeMb = (Get-Item $AttachmentPath).Length / 1MB
    $maxMb = [double]$AppSettings.mail.max_attachment_mb
    if ($sizeMb -gt $maxMb) {
        throw "AttachmentTooLarge: $([math]::Round($sizeMb, 1)) MB > $maxMb MB"
    }

    $toList = @($RoutingEntry.to)
    $ccList = if ($RoutingEntry.cc) { @($RoutingEntry.cc) } else { @() }

    switch ($method) {
        "outlook_com" {
            Send-ViaOutlookCom -To $toList -Cc $ccList -Subject $subject -Body $body -Attachment $AttachmentPath
            return @{
                Success      = $true
                Method       = "outlook_com"
                Confirmation = "OutboxOnly"
                Notes        = "Outlook 送信トレイ投入まで確認（実送信は Outlook 側）"
            }
        }
        "smtp" {
            Send-ViaSmtp -To $toList -Cc $ccList -Subject $subject -Body $body -Attachment $AttachmentPath -SmtpConfig $AppSettings.smtp -From $AppSettings.mail.from
            return @{
                Success      = $true
                Method       = "smtp"
                Confirmation = "Delivered"
                Notes        = "SMTP サーバー引渡し完了"
            }
        }
        "graph_api" {
            throw "graph_api method not implemented yet (Phase 4 で追加予定)"
        }
        "mock" {
            # テスト用: 何もせず成功を返す
            return @{
                Success      = $true
                Method       = "mock"
                Confirmation = "Mocked"
                Notes        = "mock 送信 (テスト専用・実送信なし)"
            }
        }
        default {
            throw "Unknown mail method: $method (期待: outlook_com | smtp | graph_api | mock)"
        }
    }
}

function Send-ViaOutlookCom {
    param(
        [Parameter(Mandatory)][string[]]$To,
        [string[]]$Cc,
        [Parameter(Mandatory)][string]$Subject,
        [Parameter(Mandatory)][string]$Body,
        [Parameter(Mandatory)][string]$Attachment
    )
    $ol = $null
    $mail = $null
    try {
        $ol = New-Object -ComObject Outlook.Application
        $mail = $ol.CreateItem(0)
        $mail.To = ($To -join ";")
        if ($Cc -and $Cc.Count -gt 0) { $mail.Cc = ($Cc -join ";") }
        $mail.Subject = $Subject
        $mail.Body = $Body
        $mail.Attachments.Add($Attachment) | Out-Null
        $mail.Send()
    } finally {
        if ($mail) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) | Out-Null }
        if ($ol)   { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ol)   | Out-Null }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

function Send-ViaSmtp {
    param(
        [Parameter(Mandatory)][string[]]$To,
        [string[]]$Cc,
        [Parameter(Mandatory)][string]$Subject,
        [Parameter(Mandatory)][string]$Body,
        [Parameter(Mandatory)][string]$Attachment,
        [Parameter(Mandatory)]$SmtpConfig,
        [Parameter(Mandatory)][string]$From
    )
    $msg = New-Object System.Net.Mail.MailMessage
    $smtp = $null
    $att = $null
    try {
        $msg.From = New-Object System.Net.Mail.MailAddress($From)
        foreach ($t in $To) { $msg.To.Add($t) }
        if ($Cc) { foreach ($c in $Cc) { $msg.CC.Add($c) } }
        $msg.Subject = $Subject
        $msg.Body = $Body
        $msg.SubjectEncoding = [System.Text.Encoding]::UTF8
        $msg.BodyEncoding = [System.Text.Encoding]::UTF8
        $att = New-Object System.Net.Mail.Attachment($Attachment)
        $msg.Attachments.Add($att)

        $smtp = New-Object System.Net.Mail.SmtpClient($SmtpConfig.server, [int]$SmtpConfig.port)
        if ($SmtpConfig.use_tls) { $smtp.EnableSsl = $true }
        if ($SmtpConfig.use_auth) {
            $pw = [Environment]::GetEnvironmentVariable($SmtpConfig.password_env)
            if (-not $pw) { throw "SMTP password env var '$($SmtpConfig.password_env)' is not set" }
            $smtp.Credentials = New-Object System.Net.NetworkCredential($SmtpConfig.username, $pw)
        }
        $smtp.Send($msg)
    } finally {
        if ($att)  { $att.Dispose() }
        if ($msg)  { $msg.Dispose() }
        if ($smtp) { $smtp.Dispose() }
    }
}

function Send-ErrorNotification {
    param(
        [Parameter(Mandatory)][string]$To,
        [Parameter(Mandatory)][string]$Subject,
        [Parameter(Mandatory)][string]$Body,
        [Parameter(Mandatory)]$AppSettings
    )
    $method = $AppSettings.mail.method
    try {
        switch ($method) {
            "outlook_com" {
                $ol = New-Object -ComObject Outlook.Application
                $mail = $ol.CreateItem(0)
                $mail.To = $To
                $mail.Subject = $Subject
                $mail.Body = $Body
                $mail.Send()
            }
            "smtp" {
                $msg = New-Object System.Net.Mail.MailMessage
                $msg.From = $AppSettings.mail.from
                $msg.To.Add($To)
                $msg.Subject = $Subject
                $msg.Body = $Body
                $msg.SubjectEncoding = [System.Text.Encoding]::UTF8
                $msg.BodyEncoding = [System.Text.Encoding]::UTF8
                $smtp = New-Object System.Net.Mail.SmtpClient($AppSettings.smtp.server, [int]$AppSettings.smtp.port)
                if ($AppSettings.smtp.use_tls) { $smtp.EnableSsl = $true }
                $smtp.Send($msg)
                $msg.Dispose(); $smtp.Dispose()
            }
            "mock" {
                Write-Host "[mock] error notification skipped"
            }
        }
    } catch {
        Write-Warning "Failed to send error notification: $_"
    }
}
