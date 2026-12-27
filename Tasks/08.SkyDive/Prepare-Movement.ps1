#requires -Version 7.0
function Copy-MovementBooks {
    param([string]$Source, [string]$Workspace, [string]$Accounting)

    $name = 'РУХ_last.xlsx'
    $date = Get-Date -Format 'yyyy.MM.dd'
    $targets = @(
        (Join-Path $Workspace $name)
        (Join-Path $Workspace "Хронологія\РУХ\РУХ_$date.xlsx")
        (Join-Path $Accounting $name)
    )
    foreach ($target in $targets) {
        $folder = [IO.Path]::GetDirectoryName($target)
        if (![IO.Directory]::Exists($folder)) { throw "Недоступна папка $folder" }
    }

    # Читаем сохранённую версию один раз для всех трёх копий.
    $bytes = [IO.File]::ReadAllBytes($Source)
    $zip = [IO.Compression.ZipArchive]::new([IO.MemoryStream]::new($bytes))
    try {
        if (!$zip.GetEntry('xl/workbook.xml') -or !($zip.Entries.FullName -like 'xl/worksheets/sheet*.xml')) {
            throw 'В книге отсутствуют обязательные файлы Excel.'
        }
    } finally { $zip.Dispose() }

    foreach ($target in $targets) {
        [IO.File]::WriteAllBytes($target, $bytes)
        if ([IO.FileInfo]::new($target).Length -ne $bytes.Length) { throw "Ошибка размера $target" }
        Write-Host "OK $target"
    }
    [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
}

function Wait-MovementResult {
    param([string]$Accounting, [string]$Expected, [int]$Seconds = 300)

    $prepared = Join-Path $Accounting 'РУХ_last.xlsx'
    $published = Join-Path $Accounting 'РУХ.xlsx'
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while ($timer.Elapsed.TotalSeconds -lt $Seconds) {
        if (![IO.File]::Exists($prepared) -and [IO.File]::Exists($published)) {
            if ((Get-FileHash -LiteralPath $published -ErrorAction Stop).Hash -ne $Expected) {
                throw 'Содержимое итоговой книги отличается от исходника.'
            }
            return
        }
        Start-Sleep -Seconds 1
    }
    throw 'Замена не подтверждена за 5 минут. Проверь Облік. Не повторяй удаление.'
}

if ($MyInvocation.InvocationName -eq '.') { return }
$ErrorActionPreference = 'Stop'
$mutex = [Threading.Mutex]::new($false, 'Local\SkyDive.PrepareMovement')
$owned = $false
try {
    try { $owned = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $owned = $true }
    if (!$owned) { throw 'Обновление уже запущено.' }
    $source = Join-Path ([Environment]::GetFolderPath('Desktop')) 'РУХ_last.xlsx'
    $accounting = '\\athenaps\Облік'
    $hash = Copy-MovementBooks $source '\\athenaps\Чернетки\Александ Бондаренко\Workspace' $accounting
    Write-Host 'ГОТОВО К ЗАМЕНЕ. Ожидаю переименования в File Station.'
    Start-Process -FilePath "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe" -ArgumentList 'https://athenaps:7578'
    Wait-MovementResult $accounting $hash
    Write-Host 'РУХ ОБНОВЛЁН. SHA256 совпадает.' -ForegroundColor Green
} catch {
    Write-Host "СТОП. $($_.Exception.Message)" -ForegroundColor Red
    exit 1
} finally {
    if ($owned) { $mutex.ReleaseMutex() }
    $mutex.Dispose()
}