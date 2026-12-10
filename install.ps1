# 階層化フォーム (Kaiso) を PowerShell から入れる台本
#
# 使い方 (PowerShell に 1 行貼って Enter):
#   $f="$env:TEMP\kaiso-install.ps1"; irm https://yujifukami.github.io/IKI-Kaiso-VSTO/install.ps1 -OutFile $f; powershell -NoProfile -ExecutionPolicy Bypass -File $f
#
# することは次の 4 つだけです (管理者の権限は要りません。今のユーザーの場所だけを変えます)。
#   1. Excel が開いていれば、閉じてもらう
#   2. 署名の証明書を、今のユーザーの「信頼されたルート証明機関」と「信頼された発行元」に入れる
#   3. Office に付いている VSTO の入れ道具 (VSTOInstaller.exe) で、アドインを入れる
#   4. 聞いてから、Excel の「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を入れる
param([switch]$DryRun)   # -DryRun: 何も変えずに、することだけを出す

$ErrorActionPreference = 'Stop'
$Base     = 'https://yujifukami.github.io/IKI-Kaiso-VSTO'
$Manifest = "$Base/IkiKaiso.vsto"
$Thumb    = '4683B7EF9A1A3A07B05D59D732388F8C87613500'   # IkiKaiso.cer の指紋 (違う証明書は入れない)

function Say([string]$t, [string]$c = 'Gray') { Write-Host $t -ForegroundColor $c }
function Step([string]$t) { Write-Host ''; Write-Host $t -ForegroundColor Cyan }
function Fail([string]$t) {
    Write-Host ''; Write-Host "[止めました] $t" -ForegroundColor Red
    Write-Host 'ファイルをダウンロードして入れる方法も使えます:' -ForegroundColor Yellow
    Write-Host "  $Base/" -ForegroundColor Yellow
    exit 1
}

Write-Host '============================================================' -ForegroundColor Cyan
Write-Host ' 階層化フォーム (Kaiso) を入れます' -ForegroundColor Cyan
if ($DryRun) { Write-Host ' (お試し: 何も変えません)' -ForegroundColor Yellow }
Write-Host '============================================================' -ForegroundColor Cyan

# --- 0. 要る物があるか ---
Step '[0/4] 要る物を確かめます'
$rel = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue).Release
if (-not $rel -or $rel -lt 528040) { Fail '.NET Framework 4.8 が見つかりません。ファイルをダウンロードする方法 (setup.exe) なら、自動で入ります。' }
Say '  .NET Framework 4.8 : あり'
$installer = @(
    (Join-Path $env:CommonProgramFiles 'microsoft shared\VSTO\10.0\VSTOInstaller.exe'),
    (Join-Path ${env:CommonProgramFiles(x86)} 'microsoft shared\VSTO\10.0\VSTOInstaller.exe')
) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
if (-not $installer) { Fail 'VSTO Runtime が見つかりません。ファイルをダウンロードする方法 (setup.exe) なら、自動で入ります。' }
Say "  VSTO Runtime       : あり"

# --- 1. Excel を閉じる ---
Step '[1/4] Excel が閉じているかを確かめます'
while (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    Say '  Excel が開いています。保存してから Excel を全部閉じて、Enter を押してください。' 'Yellow'
    if ($DryRun) { Say '  (お試しなので先へ進みます)'; break }
    [void](Read-Host '  ')
}
Say '  OK'

# --- 2. 証明書 ---
Step '[2/4] 署名の証明書を入れます'
$inRoot = Get-ChildItem Cert:\CurrentUser\Root | Where-Object Thumbprint -eq $Thumb
$inPub  = Get-ChildItem Cert:\CurrentUser\TrustedPublisher | Where-Object Thumbprint -eq $Thumb
if ($inRoot -and $inPub) {
    Say '  もう入っています (何もしません)'
} else {
    $cer = Join-Path $env:TEMP 'IkiKaiso.cer'
    Invoke-WebRequest "$Base/IkiKaiso.cer" -OutFile $cer -UseBasicParsing
    $got = (New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 $cer).Thumbprint
    if ($got -ne $Thumb) { Remove-Item $cer -Force; Fail "取ってきた証明書が、決まった物と違います ($got)。" }
    if ($DryRun) {
        Say '  (お試し) 証明書を「信頼されたルート証明機関」と「信頼された発行元」に入れる所です'
    } else {
        if (-not $inRoot) {
            Say '  「セキュリティ警告 (この証明書をインストールしますか?)」が出たら［はい］を押してください。' 'Yellow'
            & "$env:SystemRoot\System32\certutil.exe" -user -addstore -f Root $cer | Out-Null
        }
        if (-not $inPub) { & "$env:SystemRoot\System32\certutil.exe" -user -addstore -f TrustedPublisher $cer | Out-Null }
        if (-not (Get-ChildItem Cert:\CurrentUser\Root | Where-Object Thumbprint -eq $Thumb)) {
            Remove-Item $cer -Force; Fail '証明書が入りませんでした (［いいえ］を押した場合は、もう一度やり直してください)。'
        }
    }
    Remove-Item $cer -Force -ErrorAction SilentlyContinue
    Say '  OK'
}

# --- 3. アドイン ---
Step '[3/4] アドインを入れます (少し時間がかかります)'
if ($DryRun) {
    Say "  (お試し) 次を動かす所です: VSTOInstaller.exe /install $Manifest /silent"
} else {
    $p = Start-Process -FilePath $installer -ArgumentList @('/install', $Manifest, '/silent') -Wait -PassThru
    $key = Get-ItemProperty 'HKCU:\Software\Microsoft\Office\Excel\Addins\IkiKaiso' -ErrorAction SilentlyContinue
    if (-not $key -or $key.Manifest -notlike "$Manifest*") { Fail "アドインが入りませんでした (VSTOInstaller の終わりの番号 $($p.ExitCode))。" }
}
Say '  OK'

# --- 4. VBA プロジェクトへのアクセス ---
Step '[4/4] Excel の設定「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」'
$sec = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
$now = (Get-ItemProperty $sec -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
if ($now -eq 1) {
    Say '  もう入っています'
} else {
    Say '  階層化フォームが VBA を読むのに要る設定です (Excel のオプション → トラスト センター → マクロの設定 と同じ物)。'
    $ans = if ($DryRun) { 'n' } else { Read-Host '  入れますか? (Y = 入れる / N = 入れない。後で Excel のオプションから入れてもよい)' }
    if ($ans -match '^[Yy]') {
        if (-not (Test-Path $sec)) { New-Item $sec -Force | Out-Null }
        Set-ItemProperty $sec -Name AccessVBOM -Value 1 -Type DWord
        Say '  入れました'
    } else {
        Say '  入れませんでした (Excel のオプション → トラスト センター → トラスト センターの設定 → マクロの設定 で入れられます)'
    }
}

Write-Host ''
Write-Host '============================================================' -ForegroundColor Green
if ($DryRun) { Write-Host ' お試しが終わりました (何も変えていません)' -ForegroundColor Green }
else         { Write-Host ' 入れ終わりました。Excel を開くと、リボンに「階層化」タブが出ます。' -ForegroundColor Green }
Write-Host ' 使い方: https://softex-celware-tech-blog.vercel.app/tools/kaiso' -ForegroundColor Green
Write-Host '============================================================' -ForegroundColor Green
