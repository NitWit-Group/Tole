<#
.SYNOPSIS
  Clean Temps + Prefetch + Empty Recycle Bin
  Save as Clean-Temps-Prefetch-Recycle.ps1
#>

# -------------------- Elevate to Admin if needed --------------------
function Ensure-RunAsAdministrator {
    $currentUser = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
    if (-not $currentUser.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        Write-Host "السكريبت يحتاج صلاحيات المسؤول. سيعاد تشغيله بصلاحيات مرتفعة..." -ForegroundColor Yellow
        $scriptPath = $MyInvocation.MyCommand.Path
        if (-not $scriptPath) {
            Write-Host "تعذر تحديد مسار الملف. شغّل السكريبت من ملف محفوظ (*.ps1)." -ForegroundColor Red
            exit 1
        }
        Start-Process -FilePath "powershell" -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$scriptPath`"" -Verb RunAs
        exit
    }
}

# -------------------- Helpers --------------------
function Clear-FolderContents {
    param(
        [Parameter(Mandatory=$true)][string]$Folder,
        [switch]$IncludeSubfolders
    )
    if (-not (Test-Path $Folder)) {
        Write-Host "المسار غير موجود: $Folder" -ForegroundColor DarkYellow
        return
    }

    Write-Host "جارٍ تنظيف: $Folder"
    Get-ChildItem -Path $Folder -File -Recurse:$IncludeSubfolders -Force -ErrorAction SilentlyContinue |
        ForEach-Object {
            try { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction Stop } catch {}
        }

    Get-ChildItem -Path $Folder -Directory -Recurse:$IncludeSubfolders -Force -ErrorAction SilentlyContinue |
        Sort-Object FullName -Descending |
        ForEach-Object {
            try {
                if ((Get-ChildItem -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue | Measure-Object).Count -eq 0) {
                    Remove-Item -LiteralPath $_.FullName -Force -ErrorAction Stop
                }
            } catch {}
        }
    Write-Host "انتهى تنظيف: $Folder"
}

function Empty-RecycleBin {
    Write-Host "تفريغ سلة المهملات (Recycle Bin) — جاري التنفيذ..." -ForegroundColor Cyan
    try {
        # طريقة COM (أفضل دعم)
        $shell = New-Object -ComObject Shell.Application
        $recycle = $shell.Namespace(0xA)
        # Invoke the Empty Recycle Bin verb if available
        $verbs = $recycle.Self.Verbs() 2>$null
        $emptyVerb = $null
        if ($verbs) {
            foreach ($v in $verbs) {
                if ($v.Name -match "Empty") { $emptyVerb = $v; break }
            }
        }
        if ($emptyVerb) {
            $emptyVerb.DoIt()
        } else {
            # Fallback: enumerate items and delete
            $items = $recycle.Items()
            if ($items.Count -gt 0) {
                $items | ForEach-Object {
                    try { $recycle.InvokeVerb("delete") } catch {}
                }
            }
        }
        Write-Host "انتهى تفريغ سلة المهملات." -ForegroundColor Green
    } catch {
        Write-Host "فشل تفريغ سلة المهملات عبر COM. محاولة بديلة..." -ForegroundColor Yellow
        try {
            # بديل: استخدم Shell32 RecycleBinView (powerShell doesn't offer direct API otherwise)
            $shell.Namespace(0xA).Items() | ForEach-Object { }
            $shell.Namespace(0xA).InvokeVerb("Empty Recycle &Bin") 2>$null
            Write-Host "تمت محاولة التفريغ الاحتياطية (قد تطلب إذن)." -ForegroundColor Green
        } catch {
            Write-Host "فشل تفريغ سلة المهملات: $_" -ForegroundColor Red
        }
    }
}

# -------------------- Main --------------------
Ensure-RunAsAdministrator

$userTemp = $env:TEMP
$windowsTemp = Join-Path $env:windir "Temp"
$prefetch = Join-Path $env:windir "Prefetch"

Write-Host ""
Write-Host "=== Clean Temps + Prefetch + Recycle ===" -ForegroundColor Cyan
Write-Host "1) %TEMP% => $userTemp"
Write-Host "2) C:\Windows\Temp => $windowsTemp"
Write-Host "3) C:\Windows\Prefetch => $prefetch"
Write-Host "4) سلة المهملات (Recycle Bin)"
Write-Host "5) تنظيف الكل"
Write-Host "6) خروج"
Write-Host ""

$choice = Read-Host "اختر رقم الخيار (1-6)"
switch ($choice) {
    "1" {
        $c = Read-Host "تأكيد لمسح %TEMP%؟ اكتب 'نعم' للتأكيد"
        if ($c -eq "نعم") { Clear-FolderContents -Folder $userTemp -IncludeSubfolders } else { Write-Host "تم الإلغاء." }
    }
    "2" {
        $c = Read-Host "تأكيد لمسح Windows Temp؟ اكتب 'نعم' للتأكيد"
        if ($c -eq "نعم") { Clear-FolderContents -Folder $windowsTemp -IncludeSubfolders } else { Write-Host "تم الإلغاء." }
    }
    "3" {
        if (-not (Test-Path $prefetch)) { Write-Host "Prefetch غير موجود: $prefetch" -ForegroundColor DarkYellow; break }
        $c = Read-Host "تأكيد لمسح ملفات Prefetch؟ اكتب 'نعم' للتأكيد"
        if ($c -eq "نعم") {
            Write-Host "تنظيف Prefetch..." -ForegroundColor Yellow
            Get-ChildItem -Path $prefetch -File -Force -ErrorAction SilentlyContinue |
                ForEach-Object { try { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction Stop } catch {} }
            Write-Host "انتهى تنظيف Prefetch."
        } else { Write-Host "تم الإلغاء." }
    }
    "4" {
        $c = Read-Host "تأكيد تفريغ سلة المهملات؟ اكتب 'نعم' للتأكيد"
        if ($c -eq "نعم") { Empty-RecycleBin } else { Write-Host "تم الإلغاء." }
    }
    "5" {
        $c = Read-Host "تأكيد عام: تبي تمسح %TEMP%, Windows Temp, Prefetch و تفريغ السلة؟ اكتب 'نعم' للتأكيد"
        if ($c -eq "نعم") {
            Clear-FolderContents -Folder $userTemp -IncludeSubfolders
            Clear-FolderContents -Folder $windowsTemp -IncludeSubfolders
            if (Test-Path $prefetch) {
                Write-Host "تنظيف Prefetch..." -ForegroundColor Yellow
                Get-ChildItem -Path $prefetch -File -Force -ErrorAction SilentlyContinue |
                    ForEach-Object { try { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction Stop } catch {} }
                Write-Host "انتهى تنظيف Prefetch."
            }
            Empty-RecycleBin
        } else { Write-Host "تم الإلغاء." }
    }
    default {
        Write-Host "خروج أو اختيار غير صالح. لا شيء تم."
    }
}

Write-Host "`nانتهى." -ForegroundColor Cyan
