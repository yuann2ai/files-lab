<#
  파일정리 파이프라인
  survey     : 폴더별 소속 단서 표 (읽기만)
  inventory  : 속성 조사 (읽기만)
  duplicates : 중복 목록 (읽기만)
  preview    : 분류 미리보기 (organize sim)
  apply      : 실제 이동 (organize run, -Yes 필요)
  undo       : 마지막 apply 되돌리기 (-Yes 없으면 미리보기)
#>
param(
    [Parameter(Mandatory)]
    [ValidateSet('survey', 'inventory', 'duplicates', 'preview', 'apply', 'undo')]
    [string]$Step,
    [Parameter(Mandatory)][string]$Root,
    [string]$Dest,
    [string]$Out,
    [switch]$Yes
)

$ErrorActionPreference = 'Stop'

function Get-FullDir([string]$Path) {
    $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path).TrimEnd('\') + '\'
}

function Test-Inside([string]$Child, [string]$Parent) {
    $Child.StartsWith($Parent, [StringComparison]::OrdinalIgnoreCase)
}

function Test-Tool([string]$Name) {
    [bool](Get-Command $Name -ErrorAction SilentlyContinue)
}

if (-not (Test-Path -LiteralPath $Root -PathType Container)) { throw "대상 폴더가 없습니다: $Root" }
$rootDir = Get-FullDir $Root
if (-not $Out)  { $Out  = $rootDir.TrimEnd('\') + '_logs' }
if (-not $Dest) { $Dest = $rootDir.TrimEnd('\') + '_sorted' }
$outDir  = Get-FullDir $Out
$destDir = Get-FullDir $Dest

# 드라이브 루트, 시스템 폴더는 거부
if ($rootDir -match '^[A-Za-z]:\\$') { throw "드라이브 전체는 대상으로 지정할 수 없습니다." }
foreach ($p in $env:SystemRoot, $env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:APPDATA, $env:LOCALAPPDATA) {
    if ($p -and (Test-Inside $rootDir (Get-FullDir $p)) -and -not (Test-Inside $rootDir (Get-FullDir $env:TEMP))) {
        throw "시스템 폴더는 대상으로 지정할 수 없습니다: $Root"
    }
}
if (Test-Inside $outDir $rootDir)  { throw "-Out 은 대상 폴더 밖이어야 합니다." }
if (Test-Inside $destDir $rootDir) { throw "-Dest 는 대상 폴더 밖이어야 합니다." }

# GUI 는 '[액세스 거부]' 표시를 보고 관리자 권한 버튼을 띄운다
function Write-ReadProblem([string]$Path) {
    $why = '읽기 실패'
    try { [IO.File]::OpenRead($Path).Dispose() }
    catch {
        $e = $_.Exception.GetBaseException()
        if ($e -is [UnauthorizedAccessException]) { Write-Host "[액세스 거부] $Path"; return }
        $why = $e.Message
    }
    Write-Host "[읽기 실패] $Path : $why"
}

function Write-ScanErrors($Errors) {
    foreach ($err in $Errors) {
        if ($err.Exception -is [UnauthorizedAccessException]) { Write-Host "[액세스 거부] $($err.TargetObject)" }
    }
}

try { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
catch [UnauthorizedAccessException] { Write-Host "[액세스 거부] $outDir"; throw }
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'

function Get-TargetFiles {
    $scanErrors = @()
    Get-ChildItem -LiteralPath $rootDir -Recurse -File -ErrorAction SilentlyContinue -ErrorVariable scanErrors
    if ($scanErrors.Count) { Write-Warning "읽지 못한 항목 $($scanErrors.Count)개"; Write-ScanErrors $scanErrors }
}

function Invoke-Inventory {
    $files = @(Get-TargetFiles)
    $csv = "${outDir}inventory_$stamp.csv"
    $files | Select-Object FullName, Extension, Length, CreationTime, LastWriteTime |
        Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8

    $files | Group-Object Extension | ForEach-Object {
        [pscustomobject]@{
            Ext   = $_.Name
            Count = $_.Count
            MB    = [math]::Round(($_.Group | Measure-Object Length -Sum).Sum / 1MB, 2)
        }
    } | Sort-Object MB -Descending | Format-Table -AutoSize | Out-Host
    Write-Host "파일 $($files.Count)개 -> $csv"

    if (Test-Tool 'exiftool') {
        $exif = "${outDir}exif_$stamp.csv"
        [Console]::OutputEncoding = [Text.Encoding]::UTF8
        $ErrorActionPreference = 'Continue'
        & exiftool -r -csv $rootDir.TrimEnd('\') | Out-File -LiteralPath $exif -Encoding utf8
        Write-Host "ExifTool 속성 -> $exif"
    } else {
        Write-Host "(exiftool 없음: 촬영일 등 상세 속성은 건너뜀)"
    }
}

function Invoke-Duplicates {
    $report = "${outDir}duplicates_$stamp.txt"
    if (Test-Tool 'czkawka_cli') {
        $ErrorActionPreference = 'Continue'
        & czkawka_cli dup -d $rootDir.TrimEnd('\') -f $report
        if (-not (Test-Path -LiteralPath $report)) { throw "czkawka_cli 결과 파일이 생성되지 않았습니다." }
    } else {
        Write-Host "(czkawka_cli 없음: PowerShell 해시 비교 사용)"
        $groups = @(Get-TargetFiles | Where-Object Length -gt 0 |
            Group-Object Length | Where-Object Count -gt 1 |
            ForEach-Object { $_.Group | ForEach-Object {
                    $path = $_.FullName
                    try { Get-FileHash -LiteralPath $path -Algorithm SHA256 -ErrorAction Stop } catch { Write-ReadProblem $path }
                } } |
            Group-Object Hash | Where-Object Count -gt 1)
        $lines = @("중복 그룹: $($groups.Count)")
        foreach ($g in $groups) { $lines += ''; $lines += $g.Group.Path }
        $lines | Out-File -LiteralPath $report -Encoding utf8
        Write-Host "중복 그룹 $($groups.Count)개"
    }
    Write-Host "-> $report  (삭제는 하지 않았습니다)"
}

# 문서 파일(docx, xlsx, pptx)에 저장된 작성자, 회사 속성
function Get-OfficeProperty([string]$Path) {
    $result = @{}
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($name in 'docProps/core.xml', 'docProps/app.xml') {
            $entry = $zip.GetEntry($name)
            if (-not $entry -or $entry.Length -gt 1MB) { continue }
            $xml = New-Object Xml.XmlDocument
            $xml.XmlResolver = $null
            $stream = $entry.Open()
            try { $xml.Load($stream) } finally { $stream.Dispose() }
            foreach ($tag in 'dc:creator', 'cp:lastModifiedBy', 'Company') {
                $node = $xml.GetElementsByTagName($tag) | Select-Object -First 1
                if ($node -and $node.InnerText.Trim()) { $result[$tag] = $node.InnerText.Trim() }
            }
        }
    } finally { $zip.Dispose() }
    $result
}

function Add-Count($Table, [string]$Key) { if ($Key) { $Table[$Key] = 1 + $Table[$Key] } }

function Format-Top($Table, [int]$Count) {
    ($Table.GetEnumerator() | Sort-Object @{ Expression = 'Value'; Descending = $true }, Name |
        Select-Object -First $Count | ForEach-Object { "$($_.Name)($($_.Value))" }) -join ', '
}

# 엑셀이 수식으로 해석하지 않게 한다
function Protect-Cell([string]$Text) { if ($Text -match '^[=+\-@]') { "'$Text" } else { $Text } }

# 폴더별 소속 단서를 표로 만든다. 파일은 읽기만 한다
function Invoke-Survey {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $skipDir = '\\(\.git|node_modules|\.venv|__pycache__)\\'
    $noise = 'copy', 'final', 'new', 'img', 'dsc', 'screenshot', 'kakaotalk', '복사본', '최종', '수정', '수정본', '사본', '폴더', '스크린샷'
    $files = @(Get-TargetFiles | Where-Object { $_.FullName.Substring($rootDir.Length - 1) -notmatch $skipDir })
    $groups = @($files | Group-Object DirectoryName)
    $cloud = 0

    $rows = foreach ($g in $groups) {
        $words = @{}; $exts = @{}; $authors = @{}; $savers = @{}; $companies = @{}; $hosts = @{}
        foreach ($f in $g.Group) {
            Add-Count $exts $f.Extension.ToLower()
            $f.BaseName.ToLower() -split '[^\p{L}\p{Nd}]+' |
                Where-Object { $_.Length -ge 2 -and $_ -notmatch '^\d+$' -and $noise -notcontains $_ } |
                Select-Object -Unique | ForEach-Object { Add-Count $words $_ }

            # 클라우드에만 있는 파일은 열면 내려받으므로 이름과 날짜만 본다
            if ([int]$f.Attributes -band 0x441000) { $cloud++; continue }

            try {
                $zone = Get-Content -LiteralPath $f.FullName -Stream Zone.Identifier -ErrorAction Stop
                $url = $zone | Where-Object { $_ -like 'HostUrl=*' } | Select-Object -First 1
                $uri = $null
                if ($url -and [Uri]::TryCreate($url.Substring(8), 'Absolute', [ref]$uri)) { Add-Count $hosts $uri.Host }
            } catch { }  # 다운로드 정보가 없는 파일이 대부분

            if ('.docx', '.xlsx', '.pptx' -contains $f.Extension -and $f.Name -notlike '~$*') {
                try {
                    $p = Get-OfficeProperty $f.FullName
                    Add-Count $authors $p['dc:creator']
                    Add-Count $savers $p['cp:lastModifiedBy']
                    Add-Count $companies $p['Company']
                } catch { Write-ReadProblem $f.FullName }
            }
        }
        $dates = @($g.Group.LastWriteTime | Sort-Object)
        $relative = ($g.Name.TrimEnd('\') + '\').Substring($rootDir.Length).TrimEnd('\')
        [pscustomobject][ordered]@{
            '소속'         = ''
            '메모'         = ''
            '폴더'         = Protect-Cell $(if ($relative) { $relative } else { '.' })
            '파일수'       = $g.Count
            'MB'           = [math]::Round(($g.Group | Measure-Object Length -Sum).Sum / 1MB, 2)
            '처음수정일'   = $dates[0].ToString('yyyy-MM-dd')
            '마지막수정일' = $dates[-1].ToString('yyyy-MM-dd')
            '형식'         = Format-Top $exts 4
            '자주나온단어' = Protect-Cell (Format-Top $words 8)
            '작성자'       = Protect-Cell (Format-Top $authors 3)
            '마지막저장자' = Protect-Cell (Format-Top $savers 3)
            '회사'         = Protect-Cell (Format-Top $companies 3)
            '다운로드출처' = Protect-Cell (Format-Top $hosts 3)
            '예시파일'     = Protect-Cell (($g.Group | Select-Object -First 3 -ExpandProperty Name) -join ' | ')
        }
    }

    if (-not $rows) { Write-Host '파일이 없습니다.'; return }
    $csv = "${outDir}survey_$stamp.csv"
    $rows | Sort-Object '파일수' -Descending | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
    $rows | Sort-Object '파일수' -Descending |
        Select-Object -First 15 '파일수', '폴더', '자주나온단어', '회사' |
        Format-Table -AutoSize | Out-Host
    Write-Host "폴더 $($groups.Count)개, 파일 $($files.Count)개"
    if ($cloud) { Write-Host "클라우드 전용 파일 ${cloud}개는 이름과 날짜만 확인했습니다." }
    Write-Host "-> $csv  (엑셀로 열어 '소속' 칸을 채우세요)"
}

function Invoke-Organize([string]$Mode) {
    if (-not (Test-Tool 'organize')) { throw "organize 가 설치돼 있지 않습니다. README.md 의 설치 방법을 보세요." }
    $template = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'rules.template.yaml') -Raw -Encoding UTF8
    $config = $template.Replace('__ROOT__', $rootDir.TrimEnd('\').Replace("'", "''")).
                        Replace('__DEST__', $destDir.TrimEnd('\').Replace("'", "''"))
    $configPath = "${outDir}rules_$stamp.yaml"
    [IO.File]::WriteAllText($configPath, $config)

    $log = "${outDir}${Mode}_$stamp.log"
    $env:PYTHONUTF8 = '1'
    [Console]::OutputEncoding = [Text.Encoding]::UTF8
    $ErrorActionPreference = 'Continue'
    & organize $Mode $configPath | Tee-Object -FilePath $log
    if ($LASTEXITCODE -ne 0) { throw "organize 실패 (exit $LASTEXITCODE)" }
    Write-Host "로그 -> $log"
}

function Get-Snapshot([string[]]$Dirs) {
    $map = @{}
    foreach ($d in $Dirs) {
        if (-not (Test-Path -LiteralPath $d)) { continue }
        $scanErrors = @()
        foreach ($f in Get-ChildItem -LiteralPath $d -Recurse -File -Force -ErrorAction SilentlyContinue -ErrorVariable scanErrors) {
            $map[$f.FullName] = $f
        }
        Write-ScanErrors $scanErrors
    }
    $map
}

function Get-Hash([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash }

# organize 로그 대신 실행 전후의 파일을 비교해 이동 기록을 만든다
function Invoke-Apply {
    if (-not (Test-Tool 'organize')) { Invoke-Organize 'run'; return }
    Write-Host "되돌리기용 현재 상태 기록 중..."
    $before = Get-Snapshot $rootDir, $destDir
    $hashes = @{}
    $unreadable = 0
    foreach ($p in @($before.Keys)) {
        if (Test-Inside $p $rootDir) {
            try { $hashes[$p] = Get-Hash $p } catch { Write-ReadProblem $p; $unreadable++ }
        }
    }
    if ($unreadable) { throw "읽을 수 없는 파일이 ${unreadable}개 있어 중단했습니다. 아무것도 옮기지 않았습니다." }

    try { Invoke-Organize 'run' }
    finally {
        # 중간에 실패해도 이미 옮겨진 파일은 기록한다
        $after = Get-Snapshot $rootDir, $destDir
        $new = @{}
        foreach ($p in @($after.Keys)) {
            if (-not $before.ContainsKey($p)) {
                # 여기서 실패해도 이동 기록은 저장해야 한다
                try { $new[$p] = Get-Hash $p } catch { Write-ReadProblem $p }
            }
        }
        $moves = @()
        $lost = @()
        foreach ($from in @($hashes.Keys | Where-Object { -not $after.ContainsKey($_) } | Sort-Object)) {
            $old = $before[$from]
            # 내용이 같은 파일이 여럿이면 수정 시각, 이름 순으로 가까운 것을 고른다
            $to = $new.Keys | Where-Object { $new[$_] -eq $hashes[$from] } |
                Sort-Object @{ Expression = { $after[$_].LastWriteTimeUtc -ne $old.LastWriteTimeUtc } },
                            @{ Expression = { $after[$_].Name -ne $old.Name } },
                            @{ Expression = { $_ } } |
                Select-Object -First 1
            if ($to) {
                $moves += [pscustomobject]@{ From = $from; To = $to; Hash = $hashes[$from] }
                $new.Remove($to)
            } else { $lost += $from }
        }
        if ($moves.Count) {
            $journal = "${outDir}journal_$stamp.csv"
            $moves | Export-Csv -LiteralPath $journal -NoTypeInformation -Encoding UTF8
            Write-Host "이동 $($moves.Count)개 기록 -> $journal"
        } else { Write-Host "옮겨진 파일이 없습니다." }
        if ($lost.Count) {
            Write-Warning "되돌릴 수 없는 파일 $($lost.Count)개 (삭제, 내용 변경, 대상 폴더 밖으로 이동)"
            $lost | ForEach-Object { Write-Warning $_ }
        }
        # 이동 중 원본 삭제가 거부되면 원본과 복사본이 둘 다 남는다
        foreach ($copy in @($new.Keys)) {
            if ($hashes.Keys | Where-Object { $after.ContainsKey($_) -and $hashes[$_] -eq $new[$copy] }) {
                Write-Warning "원본이 남은 채 복사본이 생겼습니다. 확인 후 직접 정리하세요: $copy"
            }
        }
    }
}

# 가장 최근의 아직 되돌리지 않은 기록부터 처리한다. -Yes 가 없으면 미리보기
function Invoke-Undo {
    $latest = Get-ChildItem -LiteralPath $outDir -Filter 'journal_*.csv' -File |
        Where-Object Name -notlike '*.undone.csv' | Sort-Object Name | Select-Object -Last 1
    if (-not $latest) { Write-Host "되돌릴 기록이 없습니다: $outDir"; return }
    Write-Host "기록: $($latest.FullName)"

    $done = 0
    $skipped = 0
    foreach ($m in @(Import-Csv -LiteralPath $latest.FullName -Encoding UTF8)) {
        $hasFrom = Test-Path -LiteralPath $m.From -PathType Leaf
        $hasTo = Test-Path -LiteralPath $m.To -PathType Leaf
        try {
            if (-not $hasTo -and $hasFrom -and (Get-Hash $m.From) -eq $m.Hash) { continue }  # 이미 복구됨

            $reason = if (-not $hasTo) { '옮긴 파일이 없음' }
                      elseif ($hasFrom) { '원래 위치에 다른 파일이 있음' }
                      elseif ((Get-Hash $m.To) -ne $m.Hash) { '옮긴 뒤 내용이 바뀜' }
        } catch {
            Write-ReadProblem $(if ($hasTo) { $m.To } else { $m.From })
            $skipped++; continue
        }
        if ($reason) { Write-Warning "건너뜀 ($reason): $($m.To)"; $skipped++; continue }

        Write-Host "$($m.To)`n  -> $($m.From)"
        if ($Yes) {
            try {
                [IO.Directory]::CreateDirectory((Split-Path -Parent $m.From)) | Out-Null
                [IO.File]::Move($m.To, $m.From)  # 덮어쓰지 않음
            } catch {
                if ($_.Exception.GetBaseException() -is [UnauthorizedAccessException]) { Write-Host "[액세스 거부] $($m.To)" }
                Write-Warning "실패: $($_.Exception.Message)"; $skipped++; continue
            }
        }
        $done++
    }

    if (-not $Yes) {
        Write-Host "미리보기: 복구 가능 ${done}개, 건너뜀 ${skipped}개. 실행하려면 -Yes 를 붙이세요."
        return
    }
    Write-Host "복구 ${done}개, 건너뜀 ${skipped}개"
    if ($skipped) { Write-Host "기록은 남겨 둡니다. 원인을 해결한 뒤 다시 실행하세요." }
    else { Rename-Item -LiteralPath $latest.FullName -NewName ($latest.BaseName + '.undone.csv') }
}

switch ($Step) {
    'survey'     { Invoke-Survey }
    'inventory'  { Invoke-Inventory }
    'duplicates' { Invoke-Duplicates }
    'preview'    { Invoke-Organize 'sim' }
    'apply' {
        if (-not $Yes) { throw "파일을 실제로 옮깁니다. preview 결과를 확인한 뒤 -Yes 를 붙여 실행하세요." }
        Invoke-Apply
    }
    'undo' { Invoke-Undo }
}
