# 階層化フォーム (Kaiso) を PowerShell から外す台本
#
# 使い方 (PowerShell に 1 行貼って Enter):
#   $f="$env:TEMP\kaiso-uninstall.ps1"; irm https://yujifukami.github.io/IKI-Kaiso-VSTO/uninstall.ps1 -OutFile $f; powershell -NoProfile -ExecutionPolicy Bypass -File $f
#
# することは次の 3 つだけです (管理者の権限は要りません)。
#   1. Excel が開いていれば、閉じてもらう
#   2. Office に付いている VSTO の入れ道具 (VSTOInstaller.exe) で、アドインを外す
#   3. 聞いてから、署名の証明書を外す
# Excel の「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」と、
# 設定のファイル (%LOCALAPPDATA%\Kaiso) は、ほかでも使うことがあるので変えません。
param([switch]$DryRun)   # -DryRun: 何も変えずに、することだけを出す

$ErrorActionPreference = 'Stop'
$Base     = 'https://yujifukami.github.io/IKI-Kaiso-VSTO'
$Manifest = "$Base/IkiKaiso.vsto"
$Thumb    = '4683B7EF9A1A3A07B05D59D732388F8C87613500'
$AddinKey = 'HKCU:\Software\Microsoft\Office\Excel\Addins\IkiKaiso'

function Say([string]$t, [string]$c = 'Gray') { Write-Host $t -ForegroundColor $c }
function Step([string]$t) { Write-Host ''; Write-Host $t -ForegroundColor Cyan }

Write-Host '============================================================' -ForegroundColor Cyan
Write-Host ' 階層化フォーム (Kaiso) を外します' -ForegroundColor Cyan
if ($DryRun) { Write-Host ' (お試し: 何も変えません)' -ForegroundColor Yellow }
Write-Host '============================================================' -ForegroundColor Cyan

# --- 1. Excel を閉じる ---
Step '[1/3] Excel が閉じているかを確かめます'
while (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    Say '  Excel が開いています。保存してから Excel を全部閉じて、Enter を押してください。' 'Yellow'
    if ($DryRun) { Say '  (お試しなので先へ進みます)'; break }
    [void](Read-Host '  ')
}
Say '  OK'

# --- 2. アドイン ---
Step '[2/3] アドインを外します'
$installer = @(
    (Join-Path $env:CommonProgramFiles 'microsoft shared\VSTO\10.0\VSTOInstaller.exe'),
    (Join-Path ${env:CommonProgramFiles(x86)} 'microsoft shared\VSTO\10.0\VSTOInstaller.exe')
) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
if (-not (Test-Path $AddinKey)) {
    Say '  入っていません (何もしません)'
} elseif (-not $installer) {
    Say '  VSTO Runtime が見つからないため、ここでは外せません。' 'Yellow'
    Say '  Windows の 設定 → アプリ → インストールされているアプリ で「階層化フォーム」を探して外してください。' 'Yellow'
} elseif ($DryRun) {
    Say "  (お試し) 次を動かす所です: VSTOInstaller.exe /uninstall $Manifest /silent"
} else {
    $p = Start-Process -FilePath $installer -ArgumentList @('/uninstall', $Manifest, '/silent') -Wait -PassThru
    if (Test-Path $AddinKey) {
        Say "  外れませんでした (VSTOInstaller の終わりの番号 $($p.ExitCode))。" 'Red'
        Say '  Windows の 設定 → アプリ → インストールされているアプリ で「階層化フォーム」を探して外してください。' 'Yellow'
    } else {
        Say '  OK'
    }
}

# --- 3. 証明書 ---
Step '[3/3] 署名の証明書'
$inRoot = Get-ChildItem Cert:\CurrentUser\Root | Where-Object Thumbprint -eq $Thumb
$inPub  = Get-ChildItem Cert:\CurrentUser\TrustedPublisher | Where-Object Thumbprint -eq $Thumb
if (-not $inRoot -and -not $inPub) {
    Say '  入っていません (何もしません)'
} else {
    Say '  また入れる予定があるなら、残しておいてかまいません。'
    $ans = if ($DryRun) { 'n' } else { Read-Host '  証明書も外しますか? (Y = 外す / N = 残す)' }
    if ($ans -match '^[Yy]') {
        if ($inRoot) {
            Say '  「この証明書を削除しますか?」が出たら［はい］を押してください。' 'Yellow'
            & "$env:SystemRoot\System32\certutil.exe" -user -delstore Root $Thumb | Out-Null
        }
        if ($inPub) { & "$env:SystemRoot\System32\certutil.exe" -user -delstore TrustedPublisher $Thumb | Out-Null }
        Say '  外しました'
    } else {
        Say '  残しました'
    }
}

Write-Host ''
Write-Host '============================================================' -ForegroundColor Green
if ($DryRun) { Write-Host ' お試しが終わりました (何も変えていません)' -ForegroundColor Green }
else         { Write-Host ' 外し終わりました。' -ForegroundColor Green }
Write-Host '============================================================' -ForegroundColor Green
