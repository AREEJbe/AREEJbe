<#
  ترتيب ملفات مشاريع الإعمار الجديد
  ----------------------------------
  السكربت يدور على كل الملفات اللي في المجلد (ومجلداته الفرعية)، ويعرف كل ملف لأي مشروع
  ولأي تخصص من اسمه أو من اسم المجلد اللي هو فيه، ويحطه في مكانه.

  1) معاينة فقط (ما يحرك حتى ملف، يطلع تقرير Excel):
       .\organize-projects.ps1 -Source "D:\Projects"

  2) تنفيذ النقل فعلياً:
       .\organize-projects.ps1 -Source "D:\Projects" -Apply

  3) تراجع عن النقل (يرجع كل ملف لمكانه الأصلي):
       .\organize-projects.ps1 -Undo "D:\Projects\مشاريع الإعمار الجديد - مرتبة\سجل-النقل-....csv"

  الملفات اللي ما يعرفش مشروعها تقعد في مكانها وتطلع في التقرير.
  السكربت ما يمسح حتى ملف. لو فيه ملفين بنفس الاسم يضيف رقم: file (2).dwg
#>
[CmdletBinding()]
param(
    [string]$Source,
    [string]$Destination,
    [switch]$Apply,
    [string]$Undo
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

# ================== الإعدادات (تقدري تعدليها) ==================
# كل مشروع وكلماته (Regex، الحروف الكبيرة والصغيرة سواء).
# لو أسماء ملفاتك فيها اختصار ثاني للمشروع ضيفيه هنا بعد علامة |
$Projects = [ordered]@{
    'معسكر 17'              = '(معسكر|camp|mu?ask?ar)\s*[-_.]?\s*17(?!\d)'
    'مطار الويغ'            = 'ويغ|ويق|waigh|wigh|weig(?!ht)|wa?ig(?![a-z])'
    'كتيبة الصاعقة 51'      = 'صاعق|sa[ae]?[\x27]?i?qa|sa[\x27]?eqa|(كتيبة|battalion|katiba)\s*[-_.]?\s*51(?!\d)'
    'النيابة العسكرية'      = 'نياب|niyab|prosecut'
    'الشرطة العسكرية'       = 'شرط|police|shorta'
    'الاستخبارات العسكرية'  = 'استخبار|intellig|istikhbar'
}

# التخصصات. (?<![a-z]) و (?![a-z]) معناها الاختصار لازم يكون كلمة لحاله، مثل AR-01 أو STR_02
$Disciplines = [ordered]@{
    '01 معماري'  = 'معمار|arch|(?<![a-z])ar(?![a-z])'
    '02 إنشائي'  = 'إنشائ|انشائ|خرسان|struct|(?<![a-z])(str|st)(?![a-z])'
    '03 كهربائي' = 'كهرب|elec|lighting|(?<![a-z])el(?![a-z])'
    '04 صحي'     = 'صحي|صرف|plumb|sanit|drain|(?<![a-z])(pl|san)(?![a-z])'
}
$Unclassified = '00 غير مصنف'

# ملفات ما نلمسوهاش (ملفات نظام وملفات قفل الأوتوكاد والأوفيس المؤقتة)
$SkipPattern = '^(desktop\.ini|thumbs\.db)$|^~\$|\.(dwl2?|tmp)$|^(تقرير|سجل)-.*\.csv$'
# ===============================================================
$Sep = [IO.Path]::DirectorySeparatorChar
$CsvEnc = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }

function Find-Matches([string]$text, $table) {
    $hits = @()
    foreach ($k in $table.Keys) { if ($text -match $table[$k]) { $hits += $k } }
    return ,$hits
}

# يدور أولاً في اسم الملف، ولو ما لقاش يدور في أسماء المجلدات من الأقرب للأبعد
function Classify([string]$fileName, [string[]]$folders, $table) {
    $levels = @([IO.Path]::GetFileNameWithoutExtension($fileName))
    if ($folders) { $f2 = @($folders); [array]::Reverse($f2); $levels += $f2 }
    foreach ($lvl in $levels) {
        $hits = Find-Matches $lvl $table
        if ($hits.Count -eq 1) { return @{ Key = $hits[0]; Note = '' } }
        if ($hits.Count -gt 1) { return @{ Key = $null; Note = 'يطابق أكثر من واحد: ' + ($hits -join ' / ') } }
    }
    return @{ Key = $null; Note = '' }
}

function Get-FreePath([string]$path, $reserved) {
    $dir  = Split-Path $path -Parent
    $base = [IO.Path]::GetFileNameWithoutExtension($path)
    $ext  = [IO.Path]::GetExtension($path)
    $candidate = $path; $n = 2
    while ((Test-Path -LiteralPath $candidate) -or $reserved.Contains($candidate)) {
        $candidate = Join-Path $dir ("{0} ({1}){2}" -f $base, $n, $ext); $n++
    }
    [void]$reserved.Add($candidate)
    return $candidate
}

# ---------------- التراجع ----------------
if ($Undo) {
    $log = Import-Csv -LiteralPath $Undo -Encoding UTF8
    [array]::Reverse($log)
    $ok = 0; $fail = 0
    foreach ($row in $log) {
        try {
            $parent = Split-Path $row.From -Parent
            if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
            Move-Item -LiteralPath $row.To -Destination $row.From
            $ok++
        } catch { Write-Warning "ما قدرتش نرجع: $($row.To) — $($_.Exception.Message)"; $fail++ }
    }
    Write-Host "تم إرجاع $ok ملف. فشل: $fail" -ForegroundColor Green
    return
}

# ---------------- الترتيب ----------------
if (-not $Source) { $Source = Read-Host 'اكتبي مسار المجلد اللي فيه الملفات (مثلاً D:\Projects)' }
$Source = (Resolve-Path -LiteralPath $Source.Trim('"')).Path.TrimEnd($Sep)
if (-not $Destination) { $Destination = Join-Path $Source 'مشاريع الإعمار الجديد - مرتبة' }
$Destination = $Destination.TrimEnd($Sep)

Write-Host "المصدر:   $Source"
Write-Host "الوجهة:   $Destination"
Write-Host ($(if ($Apply) { 'الوضع: تنفيذ النقل' } else { 'الوضع: معاينة فقط (ما يتحرك شي)' })) -ForegroundColor Yellow
Write-Host 'جاري قراءة الملفات...'

$files = Get-ChildItem -LiteralPath $Source -Recurse -File -Force -ErrorAction SilentlyContinue |
    Where-Object { -not $_.FullName.StartsWith($Destination + $Sep, [StringComparison]::OrdinalIgnoreCase) -and
                   $_.Name -notmatch $SkipPattern }

$reserved = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
$report = New-Object System.Collections.Generic.List[object]
$moveLog = New-Object System.Collections.Generic.List[object]

foreach ($f in $files) {
    $rel = $f.FullName.Substring($Source.Length).TrimStart($Sep)
    $folders = @(Split-Path $rel -Parent) -split [regex]::Escape($Sep) | Where-Object { $_ }

    $p = Classify $f.Name $folders $Projects
    if (-not $p.Key) {
        $status = if ($p.Note) { $p.Note } else { 'ما عرفناش المشروع' }
        $report.Add([pscustomobject]@{ 'الملف' = $f.FullName; 'المشروع' = ''; 'التخصص' = ''; 'المسار الجديد' = ''; 'الحالة' = "$status — لم يُنقل" })
        continue
    }
    $d = Classify $f.Name $folders $Disciplines
    $disc = if ($d.Key) { $d.Key } else { $Unclassified }

    $target = Get-FreePath (Join-Path (Join-Path (Join-Path $Destination $p.Key) $disc) $f.Name) $reserved
    $status = if ($Apply) { 'نُقل' } else { 'سيُنقل' }
    if ($d.Note) { $status += " ($($d.Note))" }

    if ($Apply) {
        try {
            $dir = Split-Path $target -Parent
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            Move-Item -LiteralPath $f.FullName -Destination $target
            $moveLog.Add([pscustomobject]@{ From = $f.FullName; To = $target })
        } catch {
            $status = "فشل النقل (ممكن الملف مفتوح): $($_.Exception.Message)"
        }
    }
    $report.Add([pscustomobject]@{ 'الملف' = $f.FullName; 'المشروع' = $p.Key; 'التخصص' = $disc; 'المسار الجديد' = $target; 'الحالة' = $status })
}

# ---------------- التقارير ----------------
$stamp = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
$reportDir = if ($Apply) { $Destination } else { $Source }
if (-not (Test-Path -LiteralPath $reportDir)) { New-Item -ItemType Directory -Path $reportDir -Force | Out-Null }
$reportPath = Join-Path $reportDir ("تقرير-{0}-{1}.csv" -f $(if ($Apply) { 'التنفيذ' } else { 'المعاينة' }), $stamp)
$report | Export-Csv -LiteralPath $reportPath -NoTypeInformation -Encoding $CsvEnc

if ($Apply -and $moveLog.Count) {
    $logPath = Join-Path $Destination "سجل-النقل-$stamp.csv"
    $moveLog | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding $CsvEnc
}

Write-Host ''
Write-Host '================ الملخص ================' -ForegroundColor Cyan
$report | Where-Object { $_.'المشروع' } | Group-Object 'المشروع' | Sort-Object Name | ForEach-Object {
    Write-Host ("{0,-25} {1} ملف" -f $_.Name, $_.Count)
    $_.Group | Group-Object 'التخصص' | Sort-Object Name | ForEach-Object { Write-Host ("      {0,-15} {1}" -f $_.Name, $_.Count) }
}
$unknown = @($report | Where-Object { -not $_.'المشروع' }).Count
Write-Host ("غير معروف المشروع (قاعد في مكانه): {0} ملف" -f $unknown) -ForegroundColor Yellow
Write-Host ''
Write-Host "التقرير: $reportPath" -ForegroundColor Green
if ($Apply -and $moveLog.Count) { Write-Host "سجل النقل (للتراجع): $logPath" -ForegroundColor Green }
if (-not $Apply) { Write-Host 'هذي معاينة بس. افتحي التقرير وراجعيه، ولو تمام شغلي السكربت مرة ثانية مع -Apply' -ForegroundColor Yellow }
