# sort.ps1 을 호출하는 창. 정리 로직은 모두 sort.ps1 에 있습니다.
param([string]$Root)
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$script:sortScript = Join-Path $PSScriptRoot 'sort.ps1'
$script:process = $null
$script:previewedRoot = $null
$script:accessDenied = $false
$script:cancelFile = Join-Path ([IO.Path]::GetTempPath()) "files-lab-cancel-$PID"
$script:isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)

$form = New-Object Windows.Forms.Form -Property @{
    Text = $(if ($script:isAdmin) { '[관리자] 파일정리' } else { '파일정리' }); StartPosition = 'CenterScreen'
    ClientSize = '780,520'; MinimumSize = '796,400'
    Font = (New-Object Drawing.Font('맑은 고딕', 9))
}

$label = New-Object Windows.Forms.Label -Property @{ Text = '대상 폴더'; Location = '12,17'; AutoSize = $true }
$txtRoot = New-Object Windows.Forms.TextBox -Property @{ Location = '90,13'; Width = 590; Anchor = 'Top,Left,Right' }
$btnBrowse = New-Object Windows.Forms.Button -Property @{ Text = '찾기'; Location = '688,12'; Size = '80,26'; Anchor = 'Top,Right' }

$lblMode = New-Object Windows.Forms.Label -Property @{ Text = '분류 방식'; Location = '12,49'; AutoSize = $true }
$cmbMode = New-Object Windows.Forms.ComboBox -Property @{ Location = '90,45'; Width = 330; DropDownStyle = 'DropDownList' }
$script:modes = 'type', 'domain', 'domain-type'
$cmbMode.Items.AddRange(@('형식별 (organize 필요)', "소속별 - 소속 단서 표의 '소속' 칸 사용", '소속별로 나눈 뒤 형식별'))
$cmbMode.SelectedIndex = 0

function New-StepButton([string]$Text, [int]$X) {
    New-Object Windows.Forms.Button -Property @{ Text = $Text; Location = "$X,80"; Size = '102,32' }
}
$btnInventory = New-StepButton '1. 조사' 12
$btnDuplicates = New-StepButton '2. 중복' 118
$btnPreview = New-StepButton '3. 미리보기' 224
$btnApply = New-StepButton '4. 실행' 330
$btnClean = New-StepButton '5. 빈 폴더' 436
$btnUndo = New-StepButton '되돌리기' 542
$btnSurvey = New-StepButton '소속 단서' 666

$txtOutput = New-Object Windows.Forms.TextBox -Property @{
    Location = '12,122'; Size = '756,340'; Anchor = 'Top,Bottom,Left,Right'
    Multiline = $true; ReadOnly = $true; ScrollBars = 'Both'; WordWrap = $false
    BackColor = 'White'; Font = (New-Object Drawing.Font('Consolas', 9)); MaxLength = 0
}
$progress = New-Object Windows.Forms.ProgressBar -Property @{
    Location = '12,468'; Size = '756,14'; Anchor = 'Bottom,Left,Right'; Visible = $false; MarqueeAnimationSpeed = 30
}
$status = New-Object Windows.Forms.Label -Property @{
    Location = '12,494'; Size = '560,20'; Anchor = 'Bottom,Left,Right'
    Text = '정리할 폴더를 선택하세요. 처음에는 복사본으로 연습하세요.'
}
$btnElevate = New-Object Windows.Forms.Button -Property @{
    Text = '관리자 권한으로 다시 열기'; Location = '580,489'; Size = '188,28'
    Anchor = 'Bottom,Right'; Visible = $false; FlatStyle = 'System'
}
$btnCancel = New-Object Windows.Forms.Button -Property @{
    Text = '중단'; Location = '658,489'; Size = '110,28'; Anchor = 'Bottom,Right'; Visible = $false
}
$form.Controls.AddRange(@($btnElevate, $btnCancel, $progress, $lblMode, $cmbMode, $label, $txtRoot, $btnBrowse, $btnInventory, $btnDuplicates,
        $btnPreview, $btnApply, $btnClean, $btnUndo, $btnSurvey, $txtOutput, $status))

function Get-Root { $txtRoot.Text.Trim().Trim('"') }

function Update-Buttons {
    $idle = $null -eq $script:process
    $hasRoot = (Get-Root) -and (Test-Path -LiteralPath (Get-Root) -PathType Container)
    foreach ($c in $txtRoot, $btnBrowse, $cmbMode) { $c.Enabled = $idle }
    foreach ($b in $btnSurvey, $btnInventory, $btnDuplicates, $btnPreview, $btnClean, $btnUndo) { $b.Enabled = $idle -and $hasRoot }
    # 같은 폴더의 미리보기가 성공해야 실행할 수 있다
    $btnApply.Enabled = $idle -and $hasRoot -and ($script:previewedRoot -eq (Get-Root))
    $btnCancel.Visible = $progress.Visible = -not $idle
    $btnElevate.Visible = $idle -and $script:accessDenied -and -not $script:isAdmin
}

function Confirm-Action([string]$Message) {
    [Windows.Forms.MessageBox]::Show($form, $Message, '확인', 'YesNo', 'Warning', 'Button2') -eq 'Yes'
}

# 창이 멈추지 않도록 별도 프로세스로 실행하고 타이머로 완료를 확인한다
function Start-Step([string]$Step, [string]$Root, [switch]$Yes, [scriptblock]$OnSuccess) {
    [IO.File]::Delete($script:cancelFile)
    $quote = { param($s) "'" + [Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($s) + "'" }
    $call = "& $(& $quote $script:sortScript) -Step $Step -Root $(& $quote $Root)"
    if ($Step -eq 'preview' -or $Step -eq 'apply') { $call += " -By $($script:modes[$cmbMode.SelectedIndex])" }
    if ($Yes) { $call += ' -Yes' }
    $command = @"
`$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
try { $call *>&1 | Out-String -Stream -Width 300 | ForEach-Object { [Console]::WriteLine(`$_) }; exit 0 }
catch { [Console]::WriteLine('오류: ' + `$_.Exception.Message); exit 1 }
"@
    $info = New-Object Diagnostics.ProcessStartInfo -Property @{
        FileName = 'powershell.exe'
        Arguments = '-NoProfile -ExecutionPolicy Bypass -EncodedCommand ' +
            [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command))
        UseShellExecute = $false; CreateNoWindow = $true
        RedirectStandardOutput = $true; RedirectStandardError = $true
        StandardOutputEncoding = [Text.Encoding]::UTF8; StandardErrorEncoding = [Text.Encoding]::UTF8
    }
    $info.EnvironmentVariables['SORT_GUI'] = '1'
    $info.EnvironmentVariables['SORT_CANCEL_FILE'] = $script:cancelFile
    try { $script:process = [Diagnostics.Process]::Start($info) }
    catch { $status.Text = "실행하지 못했습니다: $($_.Exception.Message)"; return }
    $script:readLine = $script:process.StandardOutput.ReadLineAsync()
    $script:stderr = $script:process.StandardError.ReadToEndAsync()
    $script:onSuccess = $OnSuccess
    $script:step = $Step
    $script:accessDenied = $false
    $txtOutput.Text = ''
    $status.Text = '실행 중...'
    $progress.Style = 'Marquee'
    $btnCancel.Enabled = $true
    Update-Buttons
    $timer.Start()
}

# 도착한 줄을 결과 창에 붙인다. '[진행]|한 일|전체|작업' 줄은 진행 막대로 보여준다. 출력이 끝났으면 $true
function Read-Output {
    $lines = New-Object Text.StringBuilder
    $latest = $null
    $ended = $false
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while ($script:readLine.IsCompleted -and $watch.ElapsedMilliseconds -lt 100) {
        $line = $script:readLine.Result
        if ($null -eq $line) { $ended = $true; break }
        if ($line.StartsWith('[진행]|')) { $latest = $line.Split('|') }
        elseif ($line.Trim() -or $txtOutput.TextLength -or $lines.Length) { [void]$lines.AppendLine($line.TrimEnd()) }
        $script:readLine = $script:process.StandardOutput.ReadLineAsync()
    }
    if ($lines.Length) { $txtOutput.AppendText($lines.ToString()) }
    if ($latest) {
        $done = [int]$latest[1]
        $total = [int]$latest[2]
        if ($total) {
            $progress.Style = 'Continuous'
            $progress.Value = [math]::Min(100, [int][math]::Floor(100 * $done / $total))
        } else { $progress.Style = 'Marquee' }
        if ($btnCancel.Enabled) { $status.Text = "$($latest[3])... $done$(if ($total) { " / $total" })" }
    }
    $ended
}

$timer = New-Object Windows.Forms.Timer -Property @{ Interval = 150 }
$timer.Add_Tick({
        if (-not ((Read-Output) -and $script:process.HasExited -and $script:stderr.IsCompleted)) { return }
        $timer.Stop()
        $ok = $script:process.ExitCode -eq 0
        # 오류가 났을 때만 stderr 를 함께 보여준다
        if (-not $ok -and $script:stderr.Result) { $txtOutput.AppendText(($script:stderr.Result -replace "`r?`n", "`r`n")) }
        $cancelled = -not $ok -and -not $btnCancel.Enabled
        [IO.File]::Delete($script:cancelFile)
        $script:process.Dispose()
        $script:process = $null
        $status.Text = if ($ok) { '완료' } elseif ($cancelled) { '중단했습니다. 이미 옮긴 파일은 되돌리기로 복구할 수 있습니다.' } else { '실패. 결과 창의 내용을 확인하세요.' }
        # 사용 중인 파일(WinError 32)은 권한 문제가 아니므로 제외
        $script:accessDenied = $txtOutput.Text -match '\[액세스 거부\]|\[WinError 5\]|\[Errno 13\]'
        if ($script:accessDenied) {
            $status.Text = '액세스가 거부된 항목이 있습니다. 결과 창에서 확인하세요.'
            # 일부가 실패한 미리보기로는 실행하지 않는다
            $script:onSuccess = if ($script:step -eq 'preview') { $null } else { $script:onSuccess }
        }
        $next = $script:onSuccess
        $script:onSuccess = $null
        Update-Buttons
        if ($ok -and $next) { & $next }
    })

$txtRoot.Add_TextChanged({ $script:previewedRoot = $null; $script:accessDenied = $false; Update-Buttons })
# 폴더만 넘긴다. 새 창에서는 미리보기부터 다시 해야 실행할 수 있다
$btnElevate.Add_Click({
        if (-not (Confirm-Action "관리자 권한에서는 보호된 파일도 옮길 수 있습니다.`n`n결과 창의 항목을 정리해도 되는지 확인했나요?")) { return }
        $arguments = "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$PSCommandPath`" -Root `"$((Get-Root).TrimEnd('\'))`""
        try {
            Start-Process powershell.exe -Verb RunAs -ArgumentList $arguments -ErrorAction Stop
            $form.Close()
        } catch { $status.Text = '관리자 권한으로 열지 않았습니다.' }
    })
$cmbMode.Add_SelectedIndexChanged({ $script:previewedRoot = $null; Update-Buttons })
# 강제로 끝내지 않고 안전한 지점에서 스스로 멈추게 한다
$btnCancel.Add_Click({
        [IO.File]::WriteAllText($script:cancelFile, '')
        $btnCancel.Enabled = $false
        $status.Text = '중단하는 중... 처리 중인 작업이 끝나면 멈춥니다.'
    })
$btnBrowse.Add_Click({
        $dialog = New-Object Windows.Forms.FolderBrowserDialog -Property @{ Description = '정리할 폴더를 선택하세요' }
        if ($dialog.ShowDialog($form) -eq 'OK') { $txtRoot.Text = $dialog.SelectedPath }
        $dialog.Dispose()
    })
$btnSurvey.Add_Click({ Start-Step survey (Get-Root) })
$btnInventory.Add_Click({ Start-Step inventory (Get-Root) })
$btnDuplicates.Add_Click({ Start-Step duplicates (Get-Root) })
$btnPreview.Add_Click({
        $script:previewedRoot = $null
        $script:pendingRoot = Get-Root
        Start-Step preview $script:pendingRoot -OnSuccess {
            $script:previewedRoot = $script:pendingRoot
            $status.Text = '미리보기 완료. 결과가 맞으면 실행을 누르세요.'
            Update-Buttons
        }
    })
$btnApply.Add_Click({
        $root = Get-Root
        if (Confirm-Action "파일을 실제로 옮깁니다.`n`n$root`n`n미리보기 결과를 확인했나요?") {
            $script:previewedRoot = $null
            Start-Step apply $root -Yes
        }
    })
$btnClean.Add_Click({
        $script:pendingRoot = Get-Root
        Start-Step clean $script:pendingRoot -OnSuccess {
            if ($txtOutput.Text -notmatch '빈 폴더 [1-9]\d*개\. 실행하려면') { return }
            if (Confirm-Action "결과 창에 표시된 빈 폴더를 지울까요?`n`n되돌리기로 다시 만들 수 있습니다.") {
                Start-Step clean $script:pendingRoot -Yes
            }
        }
    })
$btnUndo.Add_Click({
        $script:previewedRoot = $null
        $script:pendingRoot = Get-Root
        Start-Step undo $script:pendingRoot -OnSuccess {
            if ($txtOutput.Text -notmatch '복구 가능 [1-9]') { return }
            if (Confirm-Action "결과 창에 표시된 내용을 되돌릴까요?") {
                Start-Step undo $script:pendingRoot -Yes
            }
        }
    })

# 실행 중에 닫으면 이동 기록이 남지 않을 수 있다
$form.Add_FormClosing({
        if ($script:process) {
            $_.Cancel = $true
            $status.Text = '작업 중에는 닫을 수 없습니다. 먼저 중단을 누르세요.'
        }
    })

if ($Root) { $txtRoot.Text = $Root }
Update-Buttons
[void]$form.ShowDialog()
