param(
    [Parameter(Mandatory=$true)]
    [string]$RootDir
)

$ErrorActionPreference = "SilentlyContinue"
$exe = Join-Path $RootDir "DataSniper.exe"
$app = Join-Path $RootDir "app"
$ini = Join-Path $RootDir "desktop.ini"

if (-not (Test-Path $exe)) { exit 0 }

# 1. Cap nhat desktop.ini voi duong dan tuong doi de thu muc DataSniper hien logo STRONG DATA
if (Test-Path $ini) { attrib -h -s $ini }
$content = "[.ShellClassInfo]`r`nIconResource=DataSniper.exe,0`r`nIconFile=DataSniper.exe`r`nIconIndex=0`r`n"
Set-Content -Path $ini -Value $content -Encoding ASCII

# 2. Dat thuoc tinh an / he thong cho desktop.ini va app/, +r cho thu muc goc
attrib +h +s $ini
if (Test-Path $app) { attrib +h $app }
attrib +r $RootDir

# 3. Tao shortcut DataSniper (logo STRONG DATA) ngay ngoai Desktop cua nguoi dung
$desktop = [Environment]::GetFolderPath("Desktop")
if ($desktop -and (Test-Path $desktop)) {
    $lnkPath = Join-Path $desktop "DataSniper.lnk"
    $ws = New-Object -ComObject WScript.Shell
    $sc = $ws.CreateShortcut($lnkPath)
    $sc.TargetPath = $exe
    $sc.WorkingDirectory = $RootDir
    $sc.IconLocation = "$exe,0"
    $sc.Description = "DataSniper - Cong cu cao Sale Leads"
    $sc.Save()
}

# 4. Lam moi bo nho dem icon cua Windows
Start-Process -FilePath "ie4uinit.exe" -ArgumentList "-show" -NoNewWindow
