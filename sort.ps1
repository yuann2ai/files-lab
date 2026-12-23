<#
  파일정리 파이프라인
  survey     : 폴더별 소속 단서 표 (읽기만)
  inventory  : 속성 조사 (읽기만)
  duplicates : 중복 목록 (읽기만)
  preview    : 분류 미리보기
  apply      : 실제 이동 (-Yes 필요)
  clean      : 빈 폴더 정리 (-Yes 없으면 미리보기)
  undo       : 마지막 apply 또는 clean 되돌리기 (-Yes 없으면 미리보기)

  preview 와 apply 의 분류 방식 (-By)
  type        : 형식\원래 폴더 (organize, rules.template.yaml)
  domain      : 소속\원래 폴더 (survey 표의 '소속' 칸)
  domain-type : 소속\형식\원래 폴더
#>
param(
    [Parameter(Mandatory)]
    [ValidateSet('survey', 'inventory', 'duplicates', 'preview', 'apply', 'clean', 'undo')]
    [string]$Step,
    [Parameter(Mandatory)][string]$Root,
    [string]$Dest,
    [string]$Out,
    [ValidateSet('type', 'domain', 'domain-type')]
    [string]$By = 'type',
    [string]$Survey,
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

# 창(sort-gui.ps1)에서는 '[진행]' 줄로, 터미널에서는 진행 막대로 보여준다.
# 창이 중단 파일을 만들면 여기서 멈추므로 안전한 지점에서만 호출한다. Total 이 0 이면 전체 수를 모르는 상태
$progressWatch = [Diagnostics.Stopwatch]::StartNew()
$progressInterval = if ($env:SORT_GUI) { 200 } else { 1000 }  # Write-Progress 는 한 번에 0.1초 이상 걸리기도 한다
function Update-Progress([string]$Activity, [int]$Done, [int]$Total, [switch]$NoCancel) {
    if ($progressWatch.ElapsedMilliseconds -lt $progressInterval -and ($Done -ne $Total)) { return }
    if (-not $NoCancel -and $env:SORT_CANCEL_FILE -and [IO.File]::Exists($env:SORT_CANCEL_FILE)) { throw '사용자가 중단했습니다.' }
    if ($env:SORT_GUI) { Write-Host "[진행]|$Done|$Total|$Activity" }
    elseif ($Total) { Write-Progress -Activity $Activity -Status "$Done / $Total" -PercentComplete ([math]::Min(100, 100 * $Done / $Total)) -Completed:($Done -ge $Total) }
    else { Write-Progress -Activity $Activity -Status "$Done" }
    $progressWatch.Restart()
}

function Get-TargetFiles {
    $scanErrors = @()
    $found = 0
    Get-ChildItem -LiteralPath $rootDir -Recurse -File -ErrorAction SilentlyContinue -ErrorVariable scanErrors |
        ForEach-Object { Update-Progress '파일 목록 읽는 중' (++$found) 0; $_ }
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
        $bySize = Group-ByKey @(Get-TargetFiles | Where-Object Length -gt 0) 'Length'
        $targets = @(foreach ($size in $bySize.Keys) { if ($bySize[$size].Count -gt 1) { $bySize[$size] } })
        $done = 0
        $hashed = foreach ($f in $targets) {
            Update-Progress '내용 비교 중' (++$done) $targets.Count
            try { [pscustomobject]@{ Path = $f.FullName; Hash = Get-Hash $f.FullName } } catch { Write-ReadProblem $f.FullName }
        }
        $byHash = Group-ByKey $hashed 'Hash'
        $groups = @(foreach ($hash in $byHash.Keys) { if ($byHash[$hash].Count -gt 1) { [pscustomobject]@{ Group = $byHash[$hash] } } })
        $lines = @("중복 그룹: $($groups.Count)")
        foreach ($g in $groups) { $lines += ''; $lines += $g.Group.Path }
        $lines | Out-File -LiteralPath $report -Encoding utf8
        Write-Host "중복 그룹 $($groups.Count)개"
    }
    Write-Host "-> $report  (삭제는 하지 않았습니다)"
}

# docx, xlsx, pptx, hwpx 에 저장된 작성자, 회사 속성
function Get-ZipDocProperty([string]$Path) {
    $result = @{}
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($name in 'docProps/core.xml', 'docProps/app.xml', 'Contents/content.hpf') {
            $entry = $zip.GetEntry($name)
            if (-not $entry -or $entry.Length -gt 1MB) { continue }
            $xml = New-Object Xml.XmlDocument
            $xml.XmlResolver = $null
            $stream = $entry.Open()
            try { $xml.Load($stream) } finally { $stream.Dispose() }
            $tags = @{ 'dc:creator' = 'author'; 'cp:lastModifiedBy' = 'saver'; 'Company' = 'company' }
            foreach ($tag in $tags.Keys) {
                $node = $xml.GetElementsByTagName($tag) | Select-Object -First 1
                if ($node -and $node.InnerText.Trim()) { $result[$tags[$tag]] = $node.InnerText.Trim() }
            }
            # hwpx: <opf:meta name="creator">이름</opf:meta>
            foreach ($node in $xml.GetElementsByTagName('opf:meta')) {
                $key = switch ($node.GetAttribute('name')) { 'creator' { 'author' } 'lastsaveby' { 'saver' } }
                if ($key -and $node.InnerText.Trim()) { $result[$key] = $node.InnerText.Trim() }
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

# Group-Object 는 묶음이 많으면 매우 느려서 해시 테이블로 묶는다
function Group-ByKey($Items, [string]$Property) {
    $map = [ordered]@{}
    foreach ($item in $Items) {
        $key = [string]$item.$Property
        if (-not $map.Contains($key)) { $map[$key] = New-Object Collections.Generic.List[object] }
        $map[$key].Add($item)
    }
    $map
}

# 대상 폴더 기준 상대 폴더. 최상위는 빈 문자열
function Get-RelativeDir([string]$Dir) { ($Dir.TrimEnd('\') + '\').Substring($rootDir.Length).TrimEnd('\') }

# 클라우드에만 있는 파일은 열거나 옮기면 내려받게 된다
function Test-CloudOnly($File) { [bool]([int]$File.Attributes -band 0x441000) }

$skipDir = '\\(\.git|node_modules|\.venv|__pycache__)\\'

# 작성자(author), 마지막 저장자(saver), 회사(company). 지원하지 않는 형식이면 $null
function Get-DocProperty($File) {
    if ($File.Name -like '~$*') { return }
    switch -Regex ($File.Extension) {
        '^\.(docx|xlsx|pptx|docm|xlsm|pptm|hwpx)$' { return Get-ZipDocProperty $File.FullName }
        '^\.(hwp|doc|xls|ppt)$' { return [FilesLab.DocProps]::ReadOle($File.FullName) }
        '^\.pdf$' { return [FilesLab.DocProps]::ReadPdf($File.FullName) }
    }
}

# 엑셀에서 저장하면 인코딩과 구분자가 바뀔 수 있다. 엑셀이 열어 둔 상태에서도 읽는다
function Read-SurveyRows([string]$Path) {
    $stream = New-Object IO.FileStream($Path, 'Open', 'Read', 'ReadWrite, Delete')
    try {
        $memory = New-Object IO.MemoryStream
        $stream.CopyTo($memory)
        $bytes = $memory.ToArray()
    } finally { $stream.Dispose() }
    try { $text = (New-Object Text.UTF8Encoding($false, $true)).GetString($bytes) }
    catch { $text = [Text.Encoding]::GetEncoding(949).GetString($bytes) }
    $text = $text.TrimStart([char]0xFEFF)
    $header = ($text -split "`n", 2)[0]
    $delimiter = if ($header.Contains("`t")) { "`t" } elseif ($header.Contains(';') -and -not $header.Contains(',')) { ';' } else { ',' }
    $rows = @($text | ConvertFrom-Csv -Delimiter $delimiter)
    if ($rows.Count -and -not ($rows[0].PSObject.Properties['소속'] -and $rows[0].PSObject.Properties['폴더'])) {
        throw "'소속' 또는 '폴더' 열이 없습니다: $Path"
    }
    $rows
}

# 표의 폴더 칸('.\하위\폴더')을 상대 폴더로 바꾼다
function ConvertFrom-FolderCell([string]$Cell) { ($Cell -replace '^\.(\\|$)', '').TrimEnd('\') }

# '소속' 이 하나라도 채워진 표 중 가장 최근에 저장한 것
function Find-Survey {
    foreach ($f in Get-ChildItem -LiteralPath $outDir -Filter 'survey_*.csv' -File | Sort-Object LastWriteTime -Descending) {
        $rows = @(Read-SurveyRows $f.FullName)
        if ($rows | Where-Object { "$($_.'소속')".Trim() } | Select-Object -First 1) {
            return [pscustomobject]@{ Path = $f.FullName; Rows = $rows }
        }
    }
}

# 폴더별 소속 단서를 표로 만든다. 파일은 읽기만 한다
function Invoke-Survey {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    if (-not ('FilesLab.DocProps' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'doc-props.cs') }
    $noise = 'copy', 'final', 'new', 'img', 'dsc', 'screenshot', 'kakaotalk', '복사본', '최종', '수정', '수정본', '사본', '폴더', '스크린샷'
    $files = @(Get-TargetFiles | Where-Object { $_.FullName.Substring($rootDir.Length - 1) -notmatch $skipDir })
    if (-not $files.Count) { Write-Host '파일이 없습니다.'; return }
    $groups = Group-ByKey $files 'DirectoryName'
    $cloud = 0
    $done = 0

    # 앞서 채운 소속과 메모를 이어받는다
    $carried = @{}
    $previous = Find-Survey
    if ($previous) { foreach ($r in $previous.Rows) { $carried[(ConvertFrom-FolderCell $r.'폴더')] = $r } }

    # 파일이 하위 폴더에만 있는 상위 폴더도 표에 넣어 한 번에 소속을 적을 수 있게 한다
    $folders = @{}
    foreach ($dir in $groups.Keys) {
        $relative = Get-RelativeDir $dir
        $count = $groups[$dir].Count
        $folders[$relative] = $count + $folders[$relative]
        while ($relative.Contains('\')) {
            $relative = $relative.Substring(0, $relative.LastIndexOf('\'))
            $folders[$relative] = $count + $folders[$relative]
        }
    }

    $rows = foreach ($relative in $folders.Keys) {
        $words = @{}; $exts = @{}; $authors = @{}; $savers = @{}; $companies = @{}; $hosts = @{}
        $dir = if ($relative) { $rootDir + $relative } else { $rootDir.TrimEnd('\') }
        $members = if ($groups.Contains($dir)) { $groups[$dir] } else { @() }
        foreach ($f in $members) {
            Update-Progress '소속 단서 읽는 중' (++$done) $files.Count
            Add-Count $exts $f.Extension.ToLower()
            $f.BaseName.ToLower() -split '[^\p{L}\p{Nd}]+' |
                Where-Object { $_.Length -ge 2 -and $_ -notmatch '^\d+$' -and $noise -notcontains $_ } |
                Select-Object -Unique | ForEach-Object { Add-Count $words $_ }

            if (Test-CloudOnly $f) { $cloud++; continue }

            try {
                Add-Count $hosts ([FilesLab.DocProps]::ReadDownloadHost($f.FullName))
                $p = Get-DocProperty $f
                if ($p) {
                    Add-Count $authors $p['author']
                    Add-Count $savers $p['saver']
                    Add-Count $companies $p['company']
                }
            } catch { Write-ReadProblem $f.FullName }
        }
        $dates = @($members | ForEach-Object { $_.LastWriteTime } | Sort-Object)
        $old = $carried[$relative]
        [pscustomobject][ordered]@{
            '소속'         = if ($old) { $old.'소속' } else { '' }
            '메모'         = if ($old) { $old.'메모' } else { '' }
            # '.\' 를 붙이면 엑셀이 '2021-03' 같은 폴더 이름을 날짜로 바꾸지 않는다
            '폴더'         = ".\$relative"
            '하위포함'     = $folders[$relative]
            '파일수'       = $members.Count
            'MB'           = [math]::Round(($members | Measure-Object Length -Sum).Sum / 1MB, 2)
            '처음수정일'   = if ($dates.Count) { $dates[0].ToString('yyyy-MM-dd') } else { '' }
            '마지막수정일' = if ($dates.Count) { $dates[-1].ToString('yyyy-MM-dd') } else { '' }
            '형식'         = Format-Top $exts 4
            '자주나온단어' = Protect-Cell (Format-Top $words 8)
            '작성자'       = Protect-Cell (Format-Top $authors 3)
            '마지막저장자' = Protect-Cell (Format-Top $savers 3)
            '회사'         = Protect-Cell (Format-Top $companies 3)
            '다운로드출처' = Protect-Cell (Format-Top $hosts 3)
            '예시파일'     = Protect-Cell (($members | Select-Object -First 3 | ForEach-Object { $_.Name }) -join ' | ')
        }
    }
    $rows = @($rows | Sort-Object @{ Expression = '하위포함'; Descending = $true }, '폴더')

    $csv = "${outDir}survey_$stamp.csv"
    $rows | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
    $rows | Select-Object -First 15 '하위포함', '폴더', '자주나온단어', '작성자', '회사' |
        Format-Table -AutoSize | Out-Host
    Write-Host "폴더 $($rows.Count)개, 파일 $($files.Count)개"
    if ($previous) { Write-Host "이전 표의 소속과 메모를 이어받았습니다: $($previous.Path)" }
    if ($cloud) { Write-Host "클라우드 전용 파일 ${cloud}개는 이름과 날짜만 확인했습니다." }
    Write-Host "-> $csv  (엑셀로 열어 '소속' 칸을 채우고 CSV 형식 그대로 저장하세요)"
}

function Get-TypeFolder([string]$Extension) {
    switch -Regex ($Extension) {
        '^\.(pdf|docx?|docm|hwpx?|xlsx?|xlsm|pptx?|pptm|txt|md|csv)$' { return 'documents' }
        '^\.(jpe?g|png|gif|webp|heic|bmp)$' { return 'images' }
        '^\.(mp4|mov|mkv|avi|webm)$' { return 'videos' }
        '^\.(zip|7z|rar|tar|gz)$' { return 'archives' }
    }
    'others'
}

# survey 표의 '소속' 으로 이동 계획을 만든다. 하위 폴더는 가장 가까운 상위 폴더의 소속을 따른다
function Get-DomainPlan {
    $table = if ($Survey) { [pscustomobject]@{ Path = $Survey; Rows = @(Read-SurveyRows (Get-Item -LiteralPath $Survey).FullName) } } else { Find-Survey }
    if (-not $table) { throw "'소속' 이 채워진 survey 표가 없습니다. survey 를 실행해 표의 '소속' 칸을 채우고 CSV 형식으로 저장하세요." }
    Write-Host "소속 표: $($table.Path)"

    $domains = @{}
    $invalid = @()
    foreach ($r in $table.Rows) {
        $name = "$($r.'소속')".Trim()
        if (-not $name) { continue }
        if ($name -match '[<>:"/\\|?*\x00-\x1f]|\.$' -or $name -match '^(con|prn|aux|nul|com\d|lpt\d)(\.|$)') { $invalid += $name; continue }
        $relative = ConvertFrom-FolderCell $r.'폴더'
        if (-not (Test-Path -LiteralPath ($rootDir + $relative) -PathType Container)) {
            Write-Warning "표에 있는 폴더가 없어 무시합니다: $($r.'폴더')"; continue
        }
        $domains[$relative] = $name
    }
    if ($invalid) { throw "폴더 이름으로 쓸 수 없는 소속이 있습니다: $(($invalid | Select-Object -Unique) -join ', ')" }

    # 폴더마다 한 번만 판단한다. 최상위에 적은 소속은 최상위 파일에만 적용한다
    $isProject = @{ '' = Test-Path -LiteralPath ($rootDir + '.git') }
    $resolved = @{ '' = $domains[''] }
    $resolve = {
        param([string]$Dir)
        if ($resolved.ContainsKey($Dir)) { return }
        $cut = $Dir.LastIndexOf('\')
        $parent = if ($cut -ge 0) { $Dir.Substring(0, $cut) } else { '' }
        & $resolve $parent
        $isProject[$Dir] = $isProject[$parent] -or (Test-Path -LiteralPath "$rootDir$Dir\.git")
        $resolved[$Dir] = if ($domains.ContainsKey($Dir)) { $domains[$Dir] } elseif ($parent) { $resolved[$parent] }
    }

    $skipped = [ordered]@{ '소속 없음' = 0; '제외로 표시' = 0; '코드 프로젝트' = 0; '클라우드 전용' = 0; '경로가 너무 김' = 0 }
    $moves = New-Object Collections.Generic.List[object]
    foreach ($f in Get-TargetFiles) {
        $relative = Get-RelativeDir $f.DirectoryName
        & $resolve $relative
        $domain = $resolved[$relative]
        # 저장소는 일부만 옮기면 깨지므로 통째로 남긴다
        if ($isProject[$relative] -or $f.FullName.Substring($rootDir.Length - 1) -match $skipDir) { $skipped['코드 프로젝트']++; continue }
        if (-not $domain) { $skipped['소속 없음']++; continue }
        if ($domain -eq '제외') { $skipped['제외로 표시']++; continue }
        if (Test-CloudOnly $f) { $skipped['클라우드 전용']++; continue }

        $folder = $destDir + $domain
        if ($By -eq 'domain-type') { $folder += '\' + (Get-TypeFolder $f.Extension) }
        if ($relative) { $folder += '\' + $relative }
        $to = "$folder\$($f.Name)"
        for ($n = 2; [IO.File]::Exists($to) -or [IO.Directory]::Exists($to); $n++) { $to = "$folder\$($f.BaseName) ($n)$($f.Extension)" }
        if ($folder.Length -ge 248 -or $to.Length -ge 260) { $skipped['경로가 너무 김']++; Write-Host "[경로가 너무 김] $($f.FullName)"; continue }
        $moves.Add([pscustomobject]@{ '소속' = $domain; From = $f.FullName; To = $to; Length = $f.Length })
    }
    [pscustomobject]@{ Moves = $moves; Skipped = $skipped }
}

function Write-SkippedSummary($Skipped) {
    foreach ($key in $Skipped.Keys) { if ($Skipped[$key]) { Write-Host "옮기지 않음 ($key): $($Skipped[$key])개" } }
}

function Invoke-DomainPreview {
    $plan = Get-DomainPlan
    $summary = Group-ByKey $plan.Moves '소속'
    foreach ($name in $summary.Keys) {
        Write-Host "`n[$name] $($summary[$name].Count)개, $([math]::Round(($summary[$name] | Measure-Object Length -Sum).Sum / 1MB, 2)) MB"
        foreach ($m in $summary[$name] | Select-Object -First 5) {
            Write-Host "  $($m.From.Substring($rootDir.Length))`n    -> $($m.To.Substring($destDir.Length))"
        }
        if ($summary[$name].Count -gt 5) { Write-Host "  ... 외 $($summary[$name].Count - 5)개" }
    }
    Write-Host ''
    Write-SkippedSummary $plan.Skipped
    $csv = "${outDir}plan_$stamp.csv"
    # 옮길 파일이 없어도 이전 계획이 쓰이지 않도록 새 파일을 만든다
    $lines = @('"소속","From","To"') + @($plan.Moves | Select-Object '소속', From, To | ConvertTo-Csv -NoTypeInformation | Select-Object -Skip 1)
    [IO.File]::WriteAllLines($csv, [string[]]$lines, (New-Object Text.UTF8Encoding $true))
    Write-Host "미리보기: 옮길 파일 $($plan.Moves.Count)개. 전체 목록 -> $csv"
}

function Invoke-DomainApply {
    $plan = Get-DomainPlan
    # 확인한 미리보기와 똑같은 계획일 때만 옮긴다
    $latest = Get-ChildItem -LiteralPath $outDir -Filter 'plan_*.csv' -File | Sort-Object Name | Select-Object -Last 1
    if (-not $latest) { throw "먼저 같은 옵션으로 preview 를 실행하세요." }
    $format = { param($Items) (@($Items | ForEach-Object { "$($_.From)|$($_.To)" }) | Sort-Object) -join "`n" }
    if ((& $format (Import-Csv -LiteralPath $latest.FullName -Encoding UTF8)) -ne (& $format $plan.Moves)) {
        throw "미리보기 이후 파일이나 소속 표, 옵션이 바뀌었습니다. preview 를 다시 실행하세요. 아무것도 옮기지 않았습니다."
    }
    Write-SkippedSummary $plan.Skipped
    if (-not $plan.Moves.Count) { Write-Host '옮길 파일이 없습니다.'; return }

    $journal = "${outDir}journal_$stamp.csv"
    $writer = New-Object IO.StreamWriter($journal, $false, (New-Object Text.UTF8Encoding $true))
    $writer.AutoFlush = $true
    $writer.WriteLine('"From","To","Hash"')
    $moved = 0
    $failed = 0
    $index = 0
    try {
        foreach ($m in $plan.Moves) {
            Update-Progress '옮기는 중' ($index++) $plan.Moves.Count
            try { $hash = Get-Hash $m.From } catch { Write-ReadProblem $m.From; $failed++; continue }
            # 옮기기 전에 기록해야 강제로 종료돼도 되돌릴 수 있다
            $writer.WriteLine("`"$($m.From)`",`"$($m.To)`",`"$hash`"")
            try {
                [IO.Directory]::CreateDirectory((Split-Path -Parent $m.To)) | Out-Null
                [IO.File]::Move($m.From, $m.To)  # 덮어쓰지 않음
                $moved++
            } catch {
                $failed++
                if ($_.Exception.GetBaseException() -is [UnauthorizedAccessException]) { Write-Host "[액세스 거부] $($m.From)" }
                else { Write-Warning "옮기지 못함: $($m.From) : $($_.Exception.GetBaseException().Message)" }
                continue
            }
            if ([IO.File]::Exists($m.From)) { Write-Warning "원본이 남은 채 복사본이 생겼습니다. 확인 후 직접 정리하세요: $($m.To)" }
        }
        Update-Progress '옮기는 중' $plan.Moves.Count $plan.Moves.Count -NoCancel
    } finally {
        $writer.Dispose()
        Write-Host "이동 ${moved}개, 실패 ${failed}개. 기록 -> $journal"
    }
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

# Get-FileHash 는 파일당 10ms 안팎이 더 걸려 직접 계산한다
$sha256 = [Security.Cryptography.SHA256]::Create()
function Get-Hash([string]$Path) {
    $stream = [IO.File]::OpenRead($Path)
    try { [BitConverter]::ToString($sha256.ComputeHash($stream)).Replace('-', '') } finally { $stream.Dispose() }
}

# organize 로그 대신 실행 전후의 파일을 비교해 이동 기록을 만든다
function Invoke-Apply {
    if (-not (Test-Tool 'organize')) { Invoke-Organize 'run'; return }
    Write-Host "되돌리기용 현재 상태 기록 중..."
    $before = Get-Snapshot $rootDir, $destDir
    $hashes = @{}
    $unreadable = 0
    $done = 0
    foreach ($p in @($before.Keys)) {
        Update-Progress '현재 상태 기록 중' (++$done) $before.Count
        if (Test-Inside $p $rootDir) {
            try { $hashes[$p] = Get-Hash $p } catch { Write-ReadProblem $p; $unreadable++ }
        }
    }
    if ($unreadable) { throw "읽을 수 없는 파일이 ${unreadable}개 있어 중단했습니다. 아무것도 옮기지 않았습니다." }

    try { Invoke-Organize 'run' }
    finally {
        # 중간에 실패해도 이미 옮겨진 파일은 기록한다. 이 구간은 중단할 수 없다
        $after = Get-Snapshot $rootDir, $destDir
        $new = @{}  # 해시 -> 새로 생긴 파일들
        $added = @($after.Keys | Where-Object { -not $before.ContainsKey($_) })
        $done = 0
        foreach ($p in $added) {
            Update-Progress '이동 기록 만드는 중' (++$done) $added.Count -NoCancel
            # 여기서 실패해도 이동 기록은 저장해야 한다
            try { $hash = Get-Hash $p } catch { Write-ReadProblem $p; continue }
            if (-not $new.ContainsKey($hash)) { $new[$hash] = New-Object Collections.Generic.List[string] }
            $new[$hash].Add($p)
        }
        $moves = New-Object Collections.Generic.List[object]
        $lost = @()
        foreach ($from in @($hashes.Keys | Where-Object { -not $after.ContainsKey($_) } | Sort-Object)) {
            $old = $before[$from]
            $candidates = $new[$hashes[$from]]
            if (-not $candidates -or -not $candidates.Count) { $lost += $from; continue }
            # 내용이 같은 파일이 여럿이면 원래 폴더, 수정 시각, 이름 순으로 가까운 것을 고른다
            $tail = '\' + $from.Substring($rootDir.Length)
            $to = $candidates |
                Sort-Object @{ Expression = { -not $_.EndsWith($tail, [StringComparison]::OrdinalIgnoreCase) } },
                            @{ Expression = { $after[$_].LastWriteTimeUtc -ne $old.LastWriteTimeUtc } },
                            @{ Expression = { $after[$_].Name -ne $old.Name } },
                            @{ Expression = { $_ } } |
                Select-Object -First 1
            $moves.Add([pscustomobject]@{ From = $from; To = $to; Hash = $hashes[$from] })
            [void]$candidates.Remove($to)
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
        foreach ($from in $hashes.Keys) {
            if (-not $after.ContainsKey($from) -or -not $new.ContainsKey($hashes[$from])) { continue }
            foreach ($copy in $new[$hashes[$from]]) {
                Write-Warning "원본이 남은 채 복사본이 생겼습니다. 확인 후 직접 정리하세요: $copy"
            }
            $new.Remove($hashes[$from])
        }
    }
}

# 빈 폴더를 하위부터 순서대로 찾는다. 파일이 하나라도 있거나 읽을 수 없는 폴더, 코드 프로젝트, 링크는 비었다고 보지 않는다
function Get-EmptyFolders([string]$Base, $Kept) {
    $order = New-Object Collections.Generic.List[object]
    $stack = New-Object Collections.Generic.Stack[object]
    $stack.Push([pscustomobject]@{ Dir = [IO.DirectoryInfo]$Base; Parent = $null; Empty = $true; Leftover = $false })
    while ($stack.Count) {
        $node = $stack.Pop()
        $order.Add($node)
        Update-Progress '빈 폴더 찾는 중' $order.Count 0
        try {
            $files = $node.Dir.GetFiles()
            $subs = $node.Dir.GetDirectories()
        } catch {
            $node.Empty = $false
            $e = $_.Exception.GetBaseException()
            if ($e -is [UnauthorizedAccessException]) { Write-Host "[액세스 거부] $($node.Dir.FullName)" }
            else { Write-Host "[읽기 실패] $($node.Dir.FullName) : $($e.Message)" }
            continue
        }
        if ($files.Count) {
            $node.Empty = $false
            # 윈도우와 맥이 자동으로 만든 파일만 남은 폴더는 따로 알려준다
            $node.Leftover = -not @($files | Where-Object { 'thumbs.db', 'desktop.ini', '.ds_store' -notcontains $_.Name }).Count
        }
        # 저장소는 빈 폴더도 필요하므로 통째로 남긴다
        if (@($files; $subs) | Where-Object { $_.Name -eq '.git' }) { $node.Empty = $false; $node.Leftover = $false; $Kept['코드 프로젝트']++; continue }
        foreach ($sub in $subs) {
            if (($sub.Attributes -band [IO.FileAttributes]::ReparsePoint) -or "\$($sub.Name)\" -match $skipDir) { $node.Empty = $false; continue }
            $stack.Push([pscustomobject]@{ Dir = $sub; Parent = $node; Empty = $true; Leftover = $false })
        }
    }
    # 상위 폴더가 항상 먼저 들어 있으므로 거꾸로 보면 하위부터 처리된다. 기준 폴더 자신은 남긴다
    for ($i = $order.Count - 1; $i -ge 1; $i--) {
        $node = $order[$i]
        if ($node.Empty) { $node.Dir; continue }
        $node.Parent.Empty = $false
        if ($node.Leftover) { $Kept['Thumbs.db, desktop.ini 등만 남음']++ }
    }
}

# 대상 폴더와 분류 위치의 빈 폴더를 지운다. 지우기 전에 기록하므로 undo 로 다시 만들 수 있다
function Invoke-Clean {
    $kept = [ordered]@{ '코드 프로젝트' = 0; 'Thumbs.db, desktop.ini 등만 남음' = 0 }
    $empty = @(foreach ($base in $rootDir, $destDir) {
            if ([IO.Directory]::Exists($base)) { Get-EmptyFolders $base.TrimEnd('\') $kept }
        })
    foreach ($key in $kept.Keys) { if ($kept[$key]) { Write-Host "남겨 둔 폴더 ($key): $($kept[$key])개" } }

    if (-not $Yes) {
        # 상위 폴더가 함께 지워지는 하위 폴더는 줄여서 보여준다
        $names = New-Object 'Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
        foreach ($d in $empty) { [void]$names.Add($d.FullName) }
        $inside = @{}
        $tops = New-Object Collections.Generic.List[string]
        for ($i = $empty.Count - 1; $i -ge 0; $i--) {
            $path = $empty[$i].FullName
            $parent = [IO.Path]::GetDirectoryName($path)
            if ($names.Contains($parent)) { $inside[$path] = $inside[$parent]; $inside[$path].Count++ }
            else { $inside[$path] = [pscustomobject]@{ Count = 0 }; $tops.Add($path) }
        }
        foreach ($path in $tops | Sort-Object) {
            Write-Host "$path$(if ($inside[$path].Count) { "  (하위 빈 폴더 $($inside[$path].Count)개 포함)" })"
        }
        Write-Host "미리보기: 지울 수 있는 빈 폴더 $($empty.Count)개. 실행하려면 -Yes 를 붙이세요."
        return
    }
    if (-not $empty.Count) { Write-Host '빈 폴더가 없습니다.'; return }

    $journal = "${outDir}journal_$stamp.csv"
    $writer = New-Object IO.StreamWriter($journal, $false, (New-Object Text.UTF8Encoding $true))
    $writer.AutoFlush = $true
    $writer.WriteLine('"From","To","Hash"')
    $removed = 0
    $failed = 0
    $index = 0
    try {
        foreach ($d in $empty) {
            Update-Progress '빈 폴더 지우는 중' ($index++) $empty.Count
            $writer.WriteLine("`"$($d.FullName)`",`"`",`"DIR`"")
            $readOnly = $d.Attributes -band [IO.FileAttributes]::ReadOnly
            try {
                # 읽기 전용 표시가 있으면 비어 있어도 지워지지 않는다
                if ($readOnly) { $d.Attributes = $d.Attributes -bxor [IO.FileAttributes]::ReadOnly }
                $d.Delete()  # 그사이 파일이 생겼으면 실패하고 남는다
                $removed++
            } catch {
                $failed++
                $e = $_.Exception.GetBaseException()
                if ($readOnly) { try { $d.Attributes = $d.Attributes -bor [IO.FileAttributes]::ReadOnly } catch { } }
                if ($e -is [UnauthorizedAccessException]) { Write-Host "[액세스 거부] $($d.FullName)" }
                else { Write-Warning "지우지 못함: $($d.FullName) : $($e.Message)" }
            }
        }
        Update-Progress '빈 폴더 지우는 중' $empty.Count $empty.Count -NoCancel
    } finally {
        $writer.Dispose()
        Write-Host "빈 폴더 ${removed}개 삭제, 실패 ${failed}개. 기록 -> $journal"
    }
}

# 가장 최근의 아직 되돌리지 않은 기록부터 처리한다. -Yes 가 없으면 미리보기
function Invoke-Undo {
    $journals = @(Get-ChildItem -LiteralPath $outDir -Filter 'journal_*.csv' -File |
        Where-Object Name -notlike '*.undone.csv' | Sort-Object Name)
    $latest = $journals | Select-Object -Last 1
    if (-not $latest) { Write-Host "되돌릴 기록이 없습니다: $outDir"; return }
    Write-Host "기록: $($latest.FullName)"

    $done = 0
    $skipped = 0
    $entries = @(Import-Csv -LiteralPath $latest.FullName -Encoding UTF8)
    # clean 기록은 하위 폴더부터 적혀 있으므로 상위 폴더부터 다시 만든다
    if ($entries.Count -and $entries[0].Hash -eq 'DIR') { [array]::Reverse($entries) }
    $index = 0
    foreach ($m in $entries) {
        Update-Progress $(if ($Yes) { '되돌리는 중' } else { '되돌릴 파일 확인 중' }) ($index++) $entries.Count
        # clean 이 지운 폴더
        if ($m.Hash -eq 'DIR') {
            if ([IO.Directory]::Exists($m.From)) { continue }
            Write-Host "폴더 다시 만들기: $($m.From)"
            if ($Yes) {
                try { [void][IO.Directory]::CreateDirectory($m.From) }
                catch { Write-Warning "실패: $($_.Exception.GetBaseException().Message)"; $skipped++; continue }
            }
            $done++
            continue
        }
        $hasFrom = [IO.File]::Exists($m.From)
        $hasTo = [IO.File]::Exists($m.To)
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
    else {
        Rename-Item -LiteralPath $latest.FullName -NewName ($latest.BaseName + '.undone.csv')
        if ($journals.Count -gt 1) { Write-Host "이전 작업 $($journals.Count - 1)개를 더 되돌릴 수 있습니다. undo 를 다시 실행하세요." }
    }
}

switch ($Step) {
    'survey'     { Invoke-Survey }
    'inventory'  { Invoke-Inventory }
    'duplicates' { Invoke-Duplicates }
    'preview'    { if ($By -eq 'type') { Invoke-Organize 'sim' } else { Invoke-DomainPreview } }
    'apply' {
        if (-not $Yes) { throw "파일을 실제로 옮깁니다. preview 결과를 확인한 뒤 -Yes 를 붙여 실행하세요." }
        if ($By -eq 'type') { Invoke-Apply } else { Invoke-DomainApply }
    }
    'clean' { Invoke-Clean }
    'undo' { Invoke-Undo }
}
