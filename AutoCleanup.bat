<# : AutoCleanup (single file: batch + PowerShell)
@echo off
setlocal
title AutoCleanup
rem Double-click: closes open programs and deletes files automatically, no questions.
rem Preview only (nothing changed): run "AutoCleanup.bat preview" from a command prompt.
set "CLEANUP_SELF=%~f0"
set "CLEANUP_ARGS="
if /i "%~1"=="preview" set "CLEANUP_ARGS=-Preview"
powershell -NoProfile -ExecutionPolicy Bypass -Command "& ([ScriptBlock]::Create([IO.File]::ReadAllText($env:CLEANUP_SELF, [Text.Encoding]::UTF8))) %CLEANUP_ARGS%"
if /i "%~1"=="preview" goto waitkey
rem Finished: delete this batch file itself and close the window.
(goto) 2>nul & del /f /q "%~f0" & exit
:waitkey
echo.
pause
exit /b
#>
<#
  교육장 PC 클렌징 도구 - 메인 스크립트
  - 더블클릭용 AutoCleanup.bat 에서 호출됩니다. 사전 설정 없이 바로 실행됩니다.
  - 흐름: 대상 검색 -> 목록 표시 -> 바로 삭제 (확인 질문 없음) -> 재검사로 검증
  - Windows PowerShell 5.1 기준으로 작성 (PowerShell 7 에서도 동작)

  옵션
    -Preview       : 삭제하지 않고 목록만 표시 (AutoCleanup.bat preview)
#>
[CmdletBinding()]
param(
    [switch]$Preview
)

Set-StrictMode -Off
$ErrorActionPreference = 'Continue'

# ======================================================================
#  설정 (필요하면 여기만 고치세요)
# ======================================================================
# 지우면 안 되는 폴더/파일 (그 안의 모든 것 포함). %USERPROFILE% 같은 환경변수 사용 가능
$ProtectPaths = @(
    # '%USERPROFILE%\Desktop\강의자료'
    # 'C:\교육자료'
)
# 위치와 상관없이 이 이름의 파일/폴더는 지우지 않음 (바탕화면, 다운로드, 문서 등 어디에 있든)
#  - 폴더면 그 안의 모든 것도 보호, 이 이름의 항목이 들어 있는 상위 폴더도 지우지 않음
#  - * 를 쓰면 비슷한 이름도 보호 (예: 'DS_보직장_교안_*' -> 'DS_보직장_교안_261208 (1).zip' 도 보호)
$ProtectNames = @(
    'DS_보직장_교안_261208.zip'
    'DS_보직장_교안_261208'
)
# 종료하면 안 되는 프로그램 (작업 관리자 > 세부 정보 탭의 이름. .exe 는 생략 가능)
$KeepProcesses = @(
    # 'TeamViewer'
    # 'AnyDesk'
)
# 웹 제미나이(크롬): 스킬(설치됨) 삭제 + Gemini 활동 기록 전체 기간 삭제  ($false 로 바꾸면 하지 않음)
$GeminiCleanup = $true
# ======================================================================

# 이 도구 파일 위치 (AutoCleanup.bat 이 CLEANUP_SELF 로 알려줌). 이 파일 자체는 지우지 않음
$SelfPath = $env:CLEANUP_SELF
if (-not $SelfPath) { $SelfPath = $PSCommandPath }

# 로그/백업은 AppData 에 저장 (정리 대상 폴더에 흔적을 남기지 않음)
$DataDir     = Join-Path $env:LOCALAPPDATA 'ClassroomCleanup'
$BaselineDir = Join-Path $DataDir 'baseline'
$LogDir      = Join-Path $DataDir 'logs'
$BackupDir   = Join-Path $LogDir 'last-backup'

New-Item -ItemType Directory -Force -Path $LogDir | Out-Null
$LogFile = Join-Path $LogDir ('cleanup_{0:yyyyMMdd_HHmmss}.log' -f (Get-Date))

# ---------------------------------------------------------------- 공통 함수

function Write-Log {
    param([string]$Msg, [string]$Level = 'INFO')
    $line = '[{0:HH:mm:ss}] [{1}] {2}' -f (Get-Date), $Level, $Msg
    try { Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8 } catch {}
    $color = 'Gray'
    switch ($Level) {
        'WARN'  { $color = 'Yellow' }
        'ERROR' { $color = 'Red' }
        'OK'    { $color = 'Green' }
        'TITLE' { $color = 'Cyan' }
    }
    Write-Host $line -ForegroundColor $color
}

function New-Action {
    param([string]$Kind, [string]$Path, [string]$Detail, [string]$Owner, $Data)
    [pscustomobject]@{ Kind = $Kind; Path = $Path; Detail = $Detail; Owner = $Owner; Data = $Data }
}

# JSON 읽기: 키를 대소문자 구분하는 사전(Dictionary)으로 읽습니다.
# (PowerShell 5.1 의 ConvertFrom-Json 은 "C:/a" 와 "c:/a" 같은 키가 함께 있으면 실패하므로 사용하지 않음)
function Read-JsonDict {
    param([string]$Path)
    $text = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
    if ([string]::IsNullOrWhiteSpace($text)) { return $null }
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        return , ($text | ConvertFrom-Json -AsHashtable)
    }
    Add-Type -AssemblyName System.Web.Extensions
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    $ser.MaxJsonLength  = [int]::MaxValue
    $ser.RecursionLimit = 1000
    return , $ser.DeserializeObject($text)
}

# JSON 쓰기: BOM 없는 UTF-8 (Claude Code 는 BOM 이 있으면 설정을 못 읽음)
function Write-JsonDict {
    param([string]$Path, $Obj)
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        $json = $Obj | ConvertTo-Json -Depth 100
    } else {
        Add-Type -AssemblyName System.Web.Extensions
        $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
        $ser.MaxJsonLength  = [int]::MaxValue
        $ser.RecursionLimit = 1000
        $json = $ser.Serialize($Obj)
    }
    $tmp = $Path + '.cleanup-tmp'
    [IO.File]::WriteAllText($tmp, $json, (New-Object Text.UTF8Encoding($false)))
    Copy-Item -LiteralPath $tmp -Destination $Path -Force -ErrorAction Stop
    Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
}

function Test-IsDict {
    param($Obj)
    return ($Obj -is [System.Collections.IDictionary])
}

# 절대 삭제하면 안 되는 위치 (Windows 기본 폴더, 시스템 폴더). 이 폴더 자체와 그 상위 폴더는 어떤 경우에도 삭제 거부
function Get-ForbiddenPaths {
    $list = New-Object System.Collections.Generic.List[string]
    $special = @('Desktop', 'DesktopDirectory', 'MyDocuments', 'MyPictures', 'MyMusic', 'MyVideos', 'Favorites',
                 'UserProfile', 'ApplicationData', 'LocalApplicationData', 'Windows', 'System', 'ProgramFiles',
                 'ProgramFilesX86', 'CommonApplicationData', 'CommonDesktopDirectory', 'CommonDocuments',
                 'StartMenu', 'Programs', 'Startup', 'Templates', 'Recent', 'SendTo')
    foreach ($n in $special) {
        try { $v = [Environment]::GetFolderPath([Environment+SpecialFolder]$n); if ($v) { $list.Add($v) } } catch {}
    }
    foreach ($v in @($env:USERPROFILE, $env:SystemRoot, $env:ProgramData, $env:APPDATA, $env:LOCALAPPDATA,
                     $env:OneDrive, $env:OneDriveConsumer, $env:OneDriveCommercial, $env:PUBLIC,
                     ($env:SystemDrive + '\'), ($env:SystemDrive + '\Users'),
                     (Join-Path $env:USERPROFILE 'Downloads'), (Join-Path $env:USERPROFILE 'Documents'),
                     (Join-Path $env:USERPROFILE 'Desktop'), (Join-Path $env:USERPROFILE '.claude'))) {
        if ($v) { $list.Add($v) }
    }
    try {
        $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
        $props = Get-ItemProperty -Path $key -ErrorAction Stop
        foreach ($pr in $props.PSObject.Properties) {
            if ($pr.Name -like 'PS*') { continue }
            $v = [Environment]::ExpandEnvironmentVariables([string]$pr.Value)
            if ($v -match '^[A-Za-z]:\\') { $list.Add($v) }
        }
    } catch {}
    return @($list | ForEach-Object { $_.TrimEnd('\') } | Where-Object { $_ } | Sort-Object -Unique)
}
$script:ForbiddenPaths = @(Get-ForbiddenPaths)

function Test-Forbidden {
    param([string]$Path)
    $p = $Path.TrimEnd('\')
    if ($p.Length -le 3) { return $true }                                   # 드라이브 루트
    foreach ($f in $script:ForbiddenPaths) {
        if ($p -ieq $f) { return $true }                                    # 기본 폴더 자체
        if ($f.StartsWith($p + '\', [StringComparison]::OrdinalIgnoreCase)) { return $true }   # 기본 폴더를 품은 상위 폴더
    }
    return $false
}

# 삭제
#  - 기본 폴더/시스템 폴더 자체는 무조건 거부
#  - 링크(정션/심볼릭 링크)는 링크만 지우고 원본은 절대 따라가지 않음
#  - 일반 폴더는 rmdir /s /q (링크를 따라가지 않음, 읽기전용 파일도 삭제)
function Remove-PathSafe {
    param([string]$Path)
    if (Test-Forbidden $Path) { throw ('안전장치: Windows 기본 폴더라 삭제하지 않습니다 - ' + $Path) }
    if (-not (Test-Path -LiteralPath $Path)) { return $true }
    $item = Get-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
    if ($null -eq $item) { return $true }
    $isLink = [bool]($item.Attributes -band [IO.FileAttributes]::ReparsePoint)
    if ($item.PSIsContainer) {
        if ($isLink) {
            try { [IO.Directory]::Delete($item.FullName, $false) } catch {}  # 링크만 제거
        } else {
            & cmd.exe /c rmdir /s /q "$Path" 2>$null | Out-Null
            if (Test-Path -LiteralPath $Path) {
                Start-Sleep -Milliseconds 800
                try { [IO.Directory]::Delete($item.FullName, $true) } catch {}  # .NET 은 링크를 따라가지 않음
            }
        }
    } else {
        try {
            $item.Attributes = 'Normal'
            Remove-Item -LiteralPath $Path -Force -ErrorAction Stop
        } catch {}
    }
    return (-not (Test-Path -LiteralPath $Path))
}

# 보호 목록: 위 설정의 $ProtectPaths 와 이 도구 파일 자체는 절대 건드리지 않음
function Get-ProtectedPaths {
    $list = @()
    if ($SelfPath) { $list += $SelfPath }
    foreach ($t in $ProtectPaths) {
        if ($t) { $list += [Environment]::ExpandEnvironmentVariables([string]$t) }
    }
    return $list
}

function Test-Protected {
    param([string]$Path, [string[]]$Protected)
    $p = $Path.TrimEnd('\')
    foreach ($pr in $Protected) {
        $q = $pr.TrimEnd('\')
        if ($p -ieq $q) { return $true }
        if ($p.StartsWith($q + '\', [StringComparison]::OrdinalIgnoreCase)) { return $true }   # 보호 폴더 안의 항목
        if ($q.StartsWith($p + '\', [StringComparison]::OrdinalIgnoreCase)) { return $true }   # 보호 폴더를 품은 상위 폴더
    }
    return $false
}

# 이름 보호: 경로 중 어느 부분이라도 $ProtectNames 와 같으면 보호 (보호 이름 폴더 안의 항목 포함)
function Test-ProtectedNameInPath {
    param([string]$Path)
    if (-not $ProtectNames) { return $false }
    foreach ($seg in ($Path.TrimEnd('\') -split '\\')) {
        foreach ($n in $ProtectNames) { if ($n -and ($seg -like $n)) { return $true } }
    }
    return $false
}

# 이름 보호: 지우려는 폴더 안에 보호 이름의 파일/폴더가 들어 있으면 그 폴더도 지우지 않음
function Test-ContainsProtectedName {
    param([string]$Dir, [int]$MaxDepth = 6)
    if (-not $ProtectNames) { return $false }
    if (-not (Test-Path -LiteralPath $Dir -PathType Container)) { return $false }
    $stack = New-Object System.Collections.Stack
    $stack.Push(@($Dir, 0))
    while ($stack.Count -gt 0) {
        $it = $stack.Pop(); $d = [string]$it[0]; $depth = [int]$it[1]
        try { $items = @((New-Object System.IO.DirectoryInfo($d)).GetFileSystemInfos()) } catch { continue }
        foreach ($x in $items) {
            foreach ($n in $ProtectNames) { if ($n -and ($x.Name -like $n)) { return $true } }
            if (($x -is [System.IO.DirectoryInfo]) -and $depth -lt $MaxDepth -and
                -not ($x.Attributes -band [IO.FileAttributes]::ReparsePoint) -and $x.Name -ne 'node_modules') {
                $stack.Push(@($x.FullName, ($depth + 1)))
            }
        }
    }
    return $false
}

# 정리 대상: 지금 로그인한 Windows 계정만
function Get-TargetProfiles {
    return @($env:USERPROFILE)
}

# ---------------------------------------------------------------- 모듈 로드
# ===== 모듈: modules/ClaudeCode.ps1 =====
<#
  Claude Code 클렌징 모듈

  지우는 것
    - %USERPROFILE%\.claude\ 안의 모든 것 (스킬, 명령어, 에이전트, 플러그인, 대화기록, CLAUDE.md, 훅 등)
      단, 로그인 정보(.credentials.json), settings.json(정리 후 유지), local(설치본) 은 남김
    - %USERPROFILE%\.claude.json 의 MCP 서버(user/local 범위), 프로젝트별 기록
      단, 로그인 계정 정보(oauthAccount 등)는 남김
    - settings.json 의 훅/플러그인/MCP/권한/환경변수 설정
    - 사용자 폴더와 C:\ 아래 프로젝트에 만들어진 .mcp.json, .claude\, CLAUDE.md, CLAUDE.local.md
    - .claude.json 백업 파일(옛 MCP 설정이 들어 있음), npx 패키지 캐시
#>

# ~/.claude 안에서 남길 것 (로그인 유지에 필요)
$script:CC_KeepInClaudeDir = @('.credentials.json', 'settings.json', 'local', '.claude.json', '.config.json')

# .claude.json 에서 지울 키 (MCP 연결, 프로젝트별 기록/로컬 MCP/신뢰 폴더)
$script:CC_ConfigRemoveKeys = @(
    'mcpServers', 'projects', 'githubRepoPaths', 'mcpContextUris',
    'enabledMcpjsonServers', 'disabledMcpjsonServers', 'enableAllProjectMcpServers'
)

# settings.json 에서 지울 키 (기준 파일이 없을 때)
$script:CC_SettingsRemoveKeys = @(
    'hooks', 'enabledPlugins', 'extraKnownMarketplaces', 'plugins',
    'mcpServers', 'enabledMcpjsonServers', 'disabledMcpjsonServers', 'enableAllProjectMcpServers',
    'allowedMcpServers', 'deniedMcpServers',
    'permissions', 'statusLine', 'outputStyle', 'env',
    'apiKeyHelper', 'awsAuthRefresh', 'awsCredentialExport', 'otelHeadersHelper'
)

# 프로젝트 폴더에서 찾을 파일/폴더
$script:CC_ProjectFiles = @('.mcp.json', 'CLAUDE.md', 'CLAUDE.local.md')
$script:CC_ProjectDir   = '.claude'

# 검색하지 않을 폴더 이름
$script:CC_SkipDirNames = @(
    'node_modules', '.git', 'AppData', 'Application Data', 'Local Settings',
    '.venv', 'venv', '__pycache__', 'site-packages', '$Recycle.Bin'
)

# C:\ 바로 아래에서 검색하지 않을 폴더
$script:CC_SkipRootDirs = @(
    'Windows', 'Program Files', 'Program Files (x86)', 'ProgramData', 'Users',
    '$Recycle.Bin', 'System Volume Information', 'Recovery', 'PerfLogs',
    'Documents and Settings', 'Config.Msi', '$WinREAgent', '$SysReset',
    '$Windows.~BT', '$Windows.~WS', 'MSOCache', 'OneDriveTemp', 'Intel', 'AMD', 'NVIDIA'
)

function Get-ClaudeItemDescription {
    param([string]$Name)
    switch ($Name) {
        'skills'          { return '사용자가 만들거나 설치한 스킬' }
        'commands'        { return '사용자 슬래시 명령어' }
        'agents'          { return '사용자 서브에이전트' }
        'plugins'         { return '설치한 플러그인/마켓플레이스 (플러그인 속 스킬·MCP 포함)' }
        'projects'        { return '대화 기록' }
        'history.jsonl'   { return '입력 히스토리' }
        'CLAUDE.md'       { return '사용자 메모리 (CLAUDE.md)' }
        'hooks'           { return '사용자 훅' }
        'output-styles'   { return '출력 스타일' }
        'todos'           { return '할 일 기록' }
        'file-history'    { return '파일 변경 기록' }
        'shell-snapshots' { return '셸 기록' }
        'plans'           { return '계획 기록' }
        default           { return '기타 사용 기록' }
    }
}

function Get-ClaudeCodeProcesses {
    try { $procs = @(Get-CimInstance Win32_Process -ErrorAction Stop) } catch { return @() }
    $mySession = (Get-Process -Id $PID).SessionId
    return @($procs | Where-Object { $_.SessionId -eq $mySession } | Where-Object {
        # claude.exe (네이티브 설치본). Claude 데스크톱 앱은 제외
        ($_.Name -ieq 'claude.exe' -and ($_.ExecutablePath -notmatch 'AnthropicClaude|WindowsApps')) -or
        # npm 으로 설치한 Claude Code
        ($_.Name -ieq 'node.exe' -and $_.CommandLine -match 'claude-code')
    })
}

# 설정 사용자 단위: 기본 위치 + (현재 사용자에게 CLAUDE_CONFIG_DIR 이 있다면) 그 위치
function Get-ClaudeCodeConfigSets {
    param([string[]]$Profiles)
    $sets = @()
    foreach ($p in $Profiles) {
        $sets += [pscustomobject]@{
            Label     = (Split-Path -Leaf $p)
            Home      = $p
            ClaudeDir = (Join-Path $p '.claude')
        }
    }
    # CLAUDE_CONFIG_DIR: 이름에 claude 가 들어간 전용 폴더일 때만 사용 (홈/문서 등을 가리키면 무시)
    $ccd = $env:CLAUDE_CONFIG_DIR
    if ($ccd -and (Test-Path -LiteralPath $ccd) -and ((Split-Path -Leaf $ccd) -match 'claude') -and -not (Test-Forbidden $ccd)) {
        $sets += [pscustomobject]@{
            Label     = ((Split-Path -Leaf $env:USERPROFILE) + ' (CLAUDE_CONFIG_DIR)')
            Home      = $null
            ClaudeDir = $env:CLAUDE_CONFIG_DIR
        }
    }
    return $sets
}

# 폴더 트리에서 프로젝트용 Claude 파일 찾기 (링크/정션은 따라가지 않음)
function Find-ClaudeProjectArtifacts {
    param([string]$Start, [string[]]$Exclude, [int]$MaxDepth = 12)
    $results = New-Object System.Collections.Generic.List[string]
    $stack = New-Object System.Collections.Stack
    $stack.Push(@($Start, 0))
    while ($stack.Count -gt 0) {
        $item  = $stack.Pop()
        $dir   = [string]$item[0]
        $depth = [int]$item[1]
        try { $di = New-Object System.IO.DirectoryInfo($dir) } catch { continue }

        try {
            foreach ($f in $di.GetFiles()) {
                if ($script:CC_ProjectFiles -contains $f.Name) { $results.Add($f.FullName) }
            }
        } catch {}

        if ($depth -ge $MaxDepth) { continue }
        try { $subs = $di.GetDirectories() } catch { continue }
        foreach ($d in $subs) {
            if ($d.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
            $skip = $false
            foreach ($ex in $Exclude) { if ($ex -and ($d.FullName -ieq $ex.TrimEnd('\'))) { $skip = $true } }
            if ($skip) { continue }
            if ($d.Name -ieq $script:CC_ProjectDir) { $results.Add($d.FullName); continue }
            if ($script:CC_SkipDirNames -contains $d.Name) { continue }
            $stack.Push(@($d.FullName, ($depth + 1)))
        }
    }
    return , $results
}

# JSON 파일에서 지울 키가 있는지 확인 -> 있으면 그 키 목록 반환
function Get-JsonKeysToRemove {
    param([string]$Path, [string[]]$Keys)
    try {
        $obj = Read-JsonDict $Path
    } catch {
        Write-Log ('JSON 을 읽지 못해 건너뜀: {0} ({1})' -f $Path, $_.Exception.Message) 'WARN'
        return @()
    }
    if (-not (Test-IsDict $obj)) { return @() }
    $found = @()
    foreach ($k in $Keys) { if ($obj.ContainsKey($k)) { $found += $k } }
    return $found
}

function Get-FileHashSafe {
    param([string]$Path)
    try { return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash } catch { return '' }
}

function Get-ClaudeCodeActions {
    param([string[]]$Profiles, [string]$BaselineDir, [string]$ToolRoot)
    $actions = New-Object System.Collections.Generic.List[object]

    $scanExclude = @($ToolRoot)

    foreach ($set in (Get-ClaudeCodeConfigSets -Profiles $Profiles)) {
        $owner = '계정: ' + $set.Label
        $scanExclude += $set.ClaudeDir

        # 1) ~/.claude 내부 (남길 것 빼고 전부)
        if (Test-Path -LiteralPath $set.ClaudeDir) {
            Get-ChildItem -LiteralPath $set.ClaudeDir -Force -ErrorAction SilentlyContinue |
                Where-Object { $script:CC_KeepInClaudeDir -notcontains $_.Name } |
                ForEach-Object {
                    $actions.Add((New-Action -Kind 'Delete' -Path $_.FullName `
                        -Detail (Get-ClaudeItemDescription $_.Name) -Owner $owner))
                }
        }

        # 2) settings.json : 기준 파일이 있으면 복원, 없으면 위험 키 제거
        $settings = Join-Path $set.ClaudeDir 'settings.json'
        $baseFile = Join-Path $BaselineDir ('claude\{0}\settings.json' -f $set.Label)
        if (Test-Path -LiteralPath $baseFile) {
            if ((Get-FileHashSafe $settings) -ne (Get-FileHashSafe $baseFile)) {
                $actions.Add((New-Action -Kind 'Restore' -Path $settings `
                    -Detail '설정(settings.json)을 관리자 기준 상태로 복원' -Owner $owner -Data $baseFile))
            }
        } elseif (Test-Path -LiteralPath $settings) {
            $keys = @(Get-JsonKeysToRemove -Path $settings -Keys $script:CC_SettingsRemoveKeys)
            if ($keys.Count -gt 0) {
                $actions.Add((New-Action -Kind 'JsonStrip' -Path $settings `
                    -Detail ('설정에서 제거: ' + ($keys -join ', ')) -Owner $owner -Data $keys))
            }
        }

        # 3) .claude.json : MCP 서버, 프로젝트 기록 제거 (로그인 정보는 유지)
        $configFiles = @((Join-Path $set.ClaudeDir '.claude.json'), (Join-Path $set.ClaudeDir '.config.json'))
        if ($set.Home) { $configFiles += (Join-Path $set.Home '.claude.json') }
        foreach ($cf in $configFiles) {
            if (-not (Test-Path -LiteralPath $cf)) { continue }
            $keys = @(Get-JsonKeysToRemove -Path $cf -Keys $script:CC_ConfigRemoveKeys)
            if ($keys.Count -gt 0) {
                $actions.Add((New-Action -Kind 'JsonStrip' -Path $cf `
                    -Detail ('MCP 서버/프로젝트 기록 제거: ' + ($keys -join ', ')) -Owner $owner -Data $keys))
            }
        }

        if ($set.Home) {
            # 4) .claude.json 백업 파일 (예전 MCP 설정이 들어 있어 복구될 수 있음)
            Get-ChildItem -LiteralPath $set.Home -Force -File -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -like '.claude.json.*' } |
                ForEach-Object {
                    $actions.Add((New-Action -Kind 'Delete' -Path $_.FullName `
                        -Detail '설정 백업 파일 (이전 MCP 설정 포함)' -Owner $owner))
                }

            # 5) npx 캐시 (npx 로 받은 MCP 서버 패키지)
            $npx = Join-Path $set.Home 'AppData\Local\npm-cache\_npx'
            if (Test-Path -LiteralPath $npx) {
                $actions.Add((New-Action -Kind 'Delete' -Path $npx `
                    -Detail 'npx 로 다운받은 MCP 패키지 캐시' -Owner $owner))
            }
        }
    }

    # 6) 프로젝트 폴더의 .mcp.json / .claude\ / CLAUDE.md (사용자 폴더 + C:\ 아래 폴더)
    $roots = @()
    foreach ($set in (Get-ClaudeCodeConfigSets -Profiles $Profiles)) {
        if ($set.Home) { $roots += [pscustomobject]@{ Path = $set.Home; Owner = ('계정: ' + $set.Label) } }
    }
    $sysRoot = $env:SystemDrive + '\'
    Get-ChildItem -LiteralPath $sysRoot -Directory -Force -ErrorAction SilentlyContinue |
        Where-Object {
            ($script:CC_SkipRootDirs -notcontains $_.Name) -and
            -not ($_.Attributes -band [IO.FileAttributes]::ReparsePoint)
        } |
        ForEach-Object { $roots += [pscustomobject]@{ Path = $_.FullName; Owner = ('공용 폴더 (' + $sysRoot + ')') } }

    $seen = @{}
    foreach ($r in $roots) {
        $found = Find-ClaudeProjectArtifacts -Start $r.Path -Exclude $scanExclude
        foreach ($f in $found) {
            if ($seen.ContainsKey($f)) { continue }
            $seen[$f] = $true
            $name = Split-Path -Leaf $f
            $desc = '프로젝트 Claude 설정'
            if ($name -ieq '.mcp.json')  { $desc = '프로젝트 MCP 설정 (.mcp.json)' }
            if ($name -ieq '.claude')    { $desc = '프로젝트 스킬/설정 폴더 (.claude)' }
            if ($name -like 'CLAUDE*.md') { $desc = '프로젝트 메모리 (' + $name + ')' }
            $actions.Add((New-Action -Kind 'Delete' -Path $f -Detail $desc -Owner $r.Owner))
        }
    }

    return $actions.ToArray()
}

function Invoke-CleanupAction {
    param($Action, [string]$BackupDir)
    switch ($Action.Kind) {
        'Kill' {
            $proc = Get-Process -Id ([int]$Action.Data) -ErrorAction SilentlyContinue
            if ($proc) { Stop-Process -Id ([int]$Action.Data) -Force -ErrorAction Stop }
        }
        'Delete' {
            if (-not (Remove-PathSafe $Action.Path)) { throw '삭제하지 못했습니다 (사용 중이거나 권한 없음)' }
        }
        'JsonStrip' {
            # 혹시 모를 문제에 대비해 직전 1회분만 백업 (다음 실행 시 삭제됨)
            $bk = Join-Path $BackupDir (($Action.Owner -replace '[\\/:*?"<>| ]', '_') + '_' + (Split-Path -Leaf $Action.Path))
            Copy-Item -LiteralPath $Action.Path -Destination $bk -Force -ErrorAction SilentlyContinue
            $obj = Read-JsonDict $Action.Path
            if (-not (Test-IsDict $obj)) { throw 'JSON 형식이 올바르지 않습니다' }
            foreach ($k in @($Action.Data)) { if ($obj.ContainsKey($k)) { [void]$obj.Remove($k) } }
            Write-JsonDict -Path $Action.Path -Obj $obj
        }
        'Restore' {
            $dir = Split-Path -Parent $Action.Path
            New-Item -ItemType Directory -Force -Path $dir | Out-Null
            Copy-Item -LiteralPath ([string]$Action.Data) -Destination $Action.Path -Force -ErrorAction Stop
        }
        default { throw ('알 수 없는 작업: ' + $Action.Kind) }
    }
}
# ===== 모듈 끝: modules/ClaudeCode.ps1 =====
# ===== 모듈: modules/Files.ps1 =====
<#
  실습 파일/폴더 클렌징 모듈 (위치 기준, 사전 설정 없음)

  현재 로그인한 계정의
    - 바탕화면 : 바로가기(.lnk, .url)만 남기고 파일/폴더 모두 삭제
    - 다운로드 : 전부 삭제
    - 사진\스크린샷 : 안의 캡처 이미지 모두 삭제 (스크린샷 폴더 자체는 남김)
    - 문서     : 파일/폴더 모두 삭제 (Office 템플릿, PowerShell 설정 등 프로그램이 쓰는 폴더는 남김)
    - 사용자 폴더(C:\Users\이름) 바로 아래 : Windows 기본 폴더, 점(.)으로 시작하는 설정 폴더,
                 AppData, OneDrive, 설치형 프로그램 폴더를 뺀 나머지 파일/폴더 삭제
                 (Claude Code 를 터미널에서 실행하며 만든 프로젝트 폴더 등)
    - C:\ 바로 아래 : 시스템 폴더를 빼고, "지금 로그인한 계정이 직접 만든" 파일/폴더만 삭제
                 (소유자로 판단. 설치 프로그램이 만든 폴더는 소유자가 관리자/시스템이라 남음)
    - 휴지통 비우기, 탐색기 "최근 항목" 목록 지우기

  남기는 것
    - desktop.ini 등 숨김+시스템 항목 (Windows 가 폴더 표시용으로 쓰는 파일)
    - AutoCleanup.bat 맨 위 설정의 $ProtectPaths 에 적은 경로, 이 도구 파일 자체
#>

# 바탕화면에서 남길 확장자 (바로가기)
$script:FL_DesktopKeepExt = @('.lnk', '.url', '.appref-ms')

# 문서 폴더에서 남길 이름 (프로그램이 자동으로 만들어 쓰는 폴더. 와일드카드 가능)
$script:FL_DocumentsKeep = @(
    'Custom Office Templates', '사용자 지정 Office 서식 파일',
    'WindowsPowerShell', 'PowerShell',
    'Visual Studio*', 'IISExpress', 'My Web Sites',
    'OneNote Notebooks', 'OneNote 전자 필기장', 'Outlook Files', 'Outlook 파일',
    'My Games', 'Fax', 'Scanned Documents', '스캔한 문서'
)

# 사용자 폴더 바로 아래에서 남길 이름 (와일드카드 가능)
$script:FL_HomeKeep = @(
    # Windows 기본 폴더
    'Desktop', 'Documents', 'Downloads', 'Pictures', 'Videos', 'Music', 'Favorites', 'Links',
    'Contacts', 'Searches', 'Saved Games', '3D Objects', 'AppData', 'OneDrive*',
    'Application Data', 'Cookies', 'Local Settings', 'My Documents', 'NetHood', 'PrintHood',
    'Recent', 'SendTo', 'Start Menu', 'Templates', 'NTUSER*', 'ntuser*',
    # 클라우드 동기화 폴더
    'Dropbox*', 'Google Drive*', 'iCloud*', 'Creative Cloud Files*', 'Box', 'MEGA*',
    # 설치형 프로그램 / 개발 도구
    'source', 'miniconda3', 'anaconda3', 'Miniforge3', 'mambaforge', 'scoop', 'go',
    'MicrosoftEdgeBackups', 'IntelGraphicsProfiles', 'ansel'
)

# C:\ 바로 아래에서 남길 이름 (소유자 확인 전에 먼저 제외)
$script:FL_SystemDriveKeep = @(
    'Windows', 'Program Files', 'Program Files (x86)', 'ProgramData', 'Users',
    '$Recycle.Bin', 'System Volume Information', 'Recovery', 'PerfLogs',
    'Documents and Settings', 'Config.Msi', '$WinREAgent', '$SysReset',
    '$Windows.~BT', '$Windows.~WS', 'MSOCache', 'OneDriveTemp', 'Intel', 'AMD', 'NVIDIA',
    'Drivers', 'inetpub', 'ESD', 'swsetup', 'Python*', 'msys64', 'cygwin*', 'tools',
    'AhnLab*', 'ESTsoft*', 'Hauri*', 'nProtect*', 'INCA*', 'Fasoo*', 'SoftCamp*', 'MarkAny*', 'DRM*',
    'INISAFE*', 'KSign*', 'Wizvera*', 'Interezen*', 'Genian*', '*Security*', '*보안*'
)

$script:FL_AlwaysSkipNames = @('desktop.ini', 'Thumbs.db')

# 사진/동영상/음악 안의 Windows 기본 하위 폴더: 폴더는 남기고 안의 파일만 삭제
$script:FL_MediaKeepDirs = @(
    'Camera Roll', 'Saved Pictures', 'Screenshots', 'Captures', 'Screen Recordings', 'Sound Recordings', 'Playlists',
    '카메라 앨범', '저장된 사진', '스크린샷', '캡처', '화면 녹화', '녹음'
)
$script:FL_MyName = [Security.Principal.WindowsIdentity]::GetCurrent().Name

# 프로그램(실행 파일)이 들어 있는 폴더인지 - 설치형 프로그램 폴더를 지우지 않기 위함
#  (node_modules, 가상환경 등 개발용 폴더 안의 실행 파일은 무시)
$script:FL_ProgramExt = @('.exe', '.dll', '.sys', '.msi', '.ocx', '.drv')
$script:FL_ProgramScanSkip = @('node_modules', '.venv', 'venv', 'env', '.git', '__pycache__', 'site-packages', '.next', '.cache')
function Test-ContainsProgram {
    param([string]$Dir, [int]$MaxDepth = 4, [int]$MaxEntries = 5000)
    $stack = New-Object System.Collections.Stack
    $stack.Push(@($Dir, 0))
    $seen = 0
    while ($stack.Count -gt 0) {
        $it = $stack.Pop(); $d = [string]$it[0]; $depth = [int]$it[1]
        try { $di = New-Object System.IO.DirectoryInfo($d) } catch { continue }
        try {
            foreach ($f in $di.GetFiles()) {
                $seen++
                if ($script:FL_ProgramExt -contains $f.Extension.ToLowerInvariant()) { return $true }
                if ($seen -gt $MaxEntries) { return $true }      # 너무 크면 안전하게 "프로그램 있음" 으로 판단
            }
        } catch {}
        if ($depth -ge $MaxDepth) { continue }
        try {
            foreach ($sd in $di.GetDirectories()) {
                if ($sd.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
                if ($script:FL_ProgramScanSkip -contains $sd.Name) { continue }
                $stack.Push(@($sd.FullName, ($depth + 1)))
            }
        } catch {}
    }
    return $false
}

# 파일/폴더 소유자가 지금 로그인한 계정인지
function Test-OwnedByMe {
    param([string]$Path)
    try {
        $owner = (Get-Acl -LiteralPath $Path -ErrorAction Stop).Owner
        return ($owner -ieq $script:FL_MyName)
    } catch { return $false }
}

function Get-DownloadsFolder {
    try {
        $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
        $v = (Get-ItemProperty -Path $key -ErrorAction Stop).'{374DE290-123F-4565-9164-39C4925E467B}'
        if ($v) { return [Environment]::ExpandEnvironmentVariables($v) }
    } catch {}
    return (Join-Path $env:USERPROFILE 'Downloads')
}

# 사진\스크린샷 폴더 (캡처 도구/Win+PrtScn 저장 위치)
function Get-ScreenshotsFolder {
    try {
        $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
        $v = (Get-ItemProperty -Path $key -ErrorAction Stop).'{B7BEDE81-DF94-4682-A7D8-57A52620B86F}'
        if ($v) { return [Environment]::ExpandEnvironmentVariables($v) }
    } catch {}
    $pics = [Environment]::GetFolderPath('MyPictures')
    if ($pics) { return (Join-Path $pics 'Screenshots') }
    return $null
}

function Get-FileScanRoots {
    $list = @()
    $defs = @(
        @{ Mode = 'Desktop';   Label = '바탕화면'; Path = [Environment]::GetFolderPath('Desktop') },
        @{ Mode = 'Downloads'; Label = '다운로드'; Path = (Get-DownloadsFolder) },
        @{ Mode = 'Documents'; Label = '문서';     Path = [Environment]::GetFolderPath('MyDocuments') },
        @{ Mode = 'Media';     Label = '사진';     Path = [Environment]::GetFolderPath('MyPictures') },
        @{ Mode = 'Screenshots'; Label = '사진\스크린샷'; Path = (Get-ScreenshotsFolder) }   # 폴더는 두고 안의 캡처만 삭제
    )
    foreach ($d in $defs) {
        if (-not $d.Path) { continue }
        if (-not (Test-Path -LiteralPath $d.Path)) { continue }
        $list += [pscustomobject]@{ Mode = $d.Mode; Label = $d.Label; Path = $d.Path.TrimEnd('\') }
    }
    $list += [pscustomobject]@{ Mode = 'Home'; Label = '사용자 폴더'; Path = $env:USERPROFILE.TrimEnd('\') }
    $list += [pscustomobject]@{ Mode = 'SystemDrive'; Label = ($env:SystemDrive + '\ 최상위'); Path = ($env:SystemDrive + '\') }
    return $list
}

# $true 이면 남김
function Test-FileKeep {
    param($Item, $Root, [string[]]$AllRootPaths)
    $attr = $Item.Attributes
    $name = $Item.Name

    if ($script:FL_AlwaysSkipNames -contains $name) { return $true }
    if (($attr -band [IO.FileAttributes]::Hidden) -and ($attr -band [IO.FileAttributes]::System)) { return $true }

    # 다른 정리 위치(예: 문서 안에 바탕화면이 있는 특이한 경우)나 그 상위 폴더는 남김
    $full = $Item.FullName.TrimEnd('\')
    foreach ($o in $AllRootPaths) {
        if ($full -ieq $o) { return $true }
        if ($o.StartsWith($full + '\', [StringComparison]::OrdinalIgnoreCase)) { return $true }
    }

    switch ($Root.Mode) {
        'Desktop' {
            if (-not ($Item -is [System.IO.DirectoryInfo])) {
                if ($script:FL_DesktopKeepExt -contains $Item.Extension.ToLowerInvariant()) { return $true }
            }
        }
        'Documents' {
            foreach ($k in $script:FL_DocumentsKeep) { if ($name -like $k) { return $true } }
            # "내 음악" 같은 옛 호환용 연결 폴더
            if ($attr -band [IO.FileAttributes]::ReparsePoint) { return $true }
        }
        'Home' {
            if ($name.StartsWith('.')) { return $true }                          # .claude(로그인), .vscode, .npmrc 등 설정
            if ($attr -band [IO.FileAttributes]::Hidden) { return $true }
            if ($attr -band [IO.FileAttributes]::ReparsePoint) { return $true }
            foreach ($k in $script:FL_HomeKeep) { if ($name -like $k) { return $true } }
            if ($Item -is [System.IO.DirectoryInfo] -and (Test-ContainsProgram $Item.FullName)) {
                Write-Log ('프로그램 파일이 있는 폴더라 남김: ' + $Item.FullName); return $true }
            if ($script:FL_ProgramExt -contains $Item.Extension.ToLowerInvariant()) { return $true }
        }
        'SystemDrive' {
            if ($attr -band [IO.FileAttributes]::Hidden) { return $true }
            if ($attr -band [IO.FileAttributes]::System) { return $true }
            if ($attr -band [IO.FileAttributes]::ReparsePoint) { return $true }
            foreach ($k in $script:FL_SystemDriveKeep) { if ($name -like $k) { return $true } }
            if (-not (Test-OwnedByMe $Item.FullName)) { return $true }            # 내가 만든 것만 삭제
            if ($Item -is [System.IO.DirectoryInfo] -and (Test-ContainsProgram $Item.FullName)) {
                Write-Log ('프로그램 파일이 있는 폴더라 남김: ' + $Item.FullName); return $true }
            if ($script:FL_ProgramExt -contains $Item.Extension.ToLowerInvariant()) { return $true }
        }
    }
    return $false
}

function Get-RecycleBinCount {
    try {
        $sh = New-Object -ComObject Shell.Application
        return [int]$sh.NameSpace(10).Items().Count
    } catch { return 0 }
}

function Get-RecentFolder {
    return (Join-Path $env:APPDATA 'Microsoft\Windows\Recent')
}

function Format-Size {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return ('{0:N1} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N0} KB' -f ($Bytes / 1KB)) }
    return ('{0} B' -f $Bytes)
}

function Get-FilesActions {
    $actions = New-Object System.Collections.Generic.List[object]
    $roots = @(Get-FileScanRoots)
    $allPaths = @($roots | ForEach-Object { $_.Path })

    foreach ($r in $roots) {
        $others = @($allPaths | Where-Object { $_ -ine $r.Path })
        try { $items = @((New-Object System.IO.DirectoryInfo($r.Path)).GetFileSystemInfos()) }
        catch {
            Write-Log ('[{0}] 폴더를 읽지 못했습니다: {1}' -f $r.Label, $_.Exception.Message) 'WARN'
            continue
        }
        foreach ($it in $items) {
            if (Test-FileKeep -Item $it -Root $r -AllRootPaths $others) { continue }
            if ($r.Mode -eq 'Media' -and ($it -is [System.IO.DirectoryInfo]) -and ($script:FL_MediaKeepDirs -contains $it.Name)) {
                try { $subs = @($it.GetFileSystemInfos()) } catch { $subs = @() }
                foreach ($c in $subs) {
                    if ($script:FL_AlwaysSkipNames -contains $c.Name) { continue }
                    if (($c.Attributes -band [IO.FileAttributes]::Hidden) -and ($c.Attributes -band [IO.FileAttributes]::System)) { continue }
                    $actions.Add((New-Action -Kind 'Delete' -Path $c.FullName -Detail ('{0} 안의 항목' -f $it.Name) -Owner ('실습 파일: ' + $r.Label)))
                }
                continue
            }
            if ($it -is [System.IO.DirectoryInfo]) { $desc = '폴더 (안의 내용 전부)' }
            else { $desc = '파일 (' + (Format-Size $it.Length) + ')' }
            $actions.Add((New-Action -Kind 'Delete' -Path $it.FullName -Detail $desc -Owner ('실습 파일: ' + $r.Label)))
        }
    }

    # Office 에서 저장하지 않고 닫힌 문서 (다음 사람이 엑셀/워드를 열면 "복구" 로 보이지 않도록)
    $unsaved = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\UnsavedFiles'
    if (Test-Path -LiteralPath $unsaved) {
        Get-ChildItem -LiteralPath $unsaved -Force -ErrorAction SilentlyContinue | ForEach-Object {
            $actions.Add((New-Action -Kind 'Delete' -Path $_.FullName -Detail 'Office 저장 안 한 문서 복구 파일' -Owner '실습 파일: 기타'))
        }
    }

    # Windows 기본 앱이 따로 저장해 두는 내용 (다음 사람이 앱을 열면 보이지 않도록)
    $pkg = Join-Path $env:LOCALAPPDATA 'Packages'
    $appData = @(
        @{ Path = 'Microsoft.WindowsNotepad_8wekyb3d8bbwe\LocalState\TabState';    Desc = '메모장: 저장 안 한 탭 내용' },
        @{ Path = 'Microsoft.WindowsNotepad_8wekyb3d8bbwe\LocalState\WindowState'; Desc = '메모장: 열려 있던 탭 목록' },
        @{ Path = 'Microsoft.MicrosoftStickyNotes_8wekyb3d8bbwe\LocalState';        Desc = '스티커 메모 내용'; Filter = 'plum.sqlite*' }
    )
    foreach ($a in $appData) {
        $dir = Join-Path $pkg $a.Path
        if (-not (Test-Path -LiteralPath $dir)) { continue }
        $f = '*'; if ($a.Filter) { $f = $a.Filter }
        Get-ChildItem -LiteralPath $dir -Filter $f -Force -ErrorAction SilentlyContinue | ForEach-Object {
            $actions.Add((New-Action -Kind 'Delete' -Path $_.FullName -Detail $a.Desc -Owner '실습 파일: Windows 기본 앱'))
        }
    }

    # 클립보드 기록 (Win+V)
    $actions.Add((New-Action -Kind 'ClearClipboard' -Path '클립보드' -Detail '클립보드와 클립보드 기록(Win+V) 비우기' -Owner '실습 파일: 기타'))

    # 휴지통
    $bin = Get-RecycleBinCount
    if ($bin -gt 0) {
        $actions.Add((New-Action -Kind 'EmptyRecycleBin' -Path '휴지통' -Detail ('휴지통 비우기 ({0}개 항목)' -f $bin) -Owner '실습 파일: 기타'))
    }

    # 최근 사용 파일 목록 (탐색기 "최근 항목"에 이전 교육생 파일 이름이 보이지 않도록)
    $recent = Get-RecentFolder
    if (Test-Path -LiteralPath $recent) {
        $n = @(Get-ChildItem -LiteralPath $recent -Filter '*.lnk' -File -Force -ErrorAction SilentlyContinue).Count
        if ($n -gt 0) {
            $actions.Add((New-Action -Kind 'ClearRecent' -Path $recent -Detail ('최근 사용 파일 목록 지우기 ({0}개)' -f $n) -Owner '실습 파일: 기타'))
        }
    }

    return $actions.ToArray()
}

function Invoke-FilesAction {
    param($Action)
    switch ($Action.Kind) {
        'EmptyRecycleBin' {
            Clear-RecycleBin -Force -ErrorAction SilentlyContinue
            if ((Get-RecycleBinCount) -gt 0) { throw '휴지통을 비우지 못했습니다' }
        }
        'ClearClipboard' {
            try { Add-Type -AssemblyName System.Windows.Forms; [System.Windows.Forms.Clipboard]::Clear() } catch {}
            try {
                $null = [Windows.ApplicationModel.DataTransfer.Clipboard, Windows.ApplicationModel.DataTransfer, ContentType = WindowsRuntime]
                [void][Windows.ApplicationModel.DataTransfer.Clipboard]::ClearHistory()
            } catch {}
        }
        'ClearRecent' {
            Get-ChildItem -LiteralPath $Action.Path -Filter '*.lnk' -File -Force -ErrorAction SilentlyContinue |
                Remove-Item -Force -ErrorAction SilentlyContinue
        }
        default { throw ('알 수 없는 작업: ' + $Action.Kind) }
    }
}
# ===== 모듈 끝: modules/Files.ps1 =====
# ===== 모듈: modules/Processes.ps1 =====
<#
  열린 프로그램 / 프로세스 종료 모듈

  지금 로그인한 계정에서 실행 중인 것 중
    - 창이 떠 있는 프로그램 (엑셀, 한글, 크롬, VS Code, Claude 앱 등)
    - Windows 기본 프로그램 (메모장, 그림판, 사진, 계산기, 녹음기, 캡처 도구, 스티커 메모, 설정 등)
    - 창이 없어도 파일을 잡고 있을 수 있는 개발/터미널 도구
      (node, python, claude, git, cmd, powershell 등 - Claude Code 와 MCP 서버 포함)
    - 파일 탐색기의 열린 폴더 창 (바탕화면/작업표시줄은 유지)
  을 닫습니다.

  닫는 방법
    - 기다리지 않고 즉시 강제 종료 ("저장하시겠습니까?" 같은 창도 띄우지 않음)
      -> 저장하지 않은 내용은 사라집니다

  닫지 않는 것
    - Windows 필수 프로세스 (작업표시줄, 입력기, 보안 등)
    - 보안 프로그램 전부: 백신(V3, 알약, Windows 보안 등), 은행/공인인증 보안 모듈,
      문서보안(DRM)/DLP/NAC 등 (이름/경로/회사/설명에 보안 업체명이나 '보안' 이 들어간 것)
    - Windows 필수 프로세스, 장치 드라이버 도우미 (소리/그래픽 등)
    - 경로를 읽을 수 없는 프로세스 (시스템/관리자 권한/보호 프로세스)
    - 지금 이 정리 도구가 실행 중인 창
    - AutoCleanup.bat 맨 위 설정의 $KeepProcesses 에 적은 프로그램 (교육장 관리 프로그램 등)
#>

$script:PR_NeverClose = @(
    'explorer', 'WindowsTerminal', 'OpenConsole', 'conhost', 'csrss', 'winlogon', 'wininit',
    'dwm', 'sihost', 'svchost', 'ctfmon', 'fontdrvhost', 'taskhostw', 'RuntimeBroker',
    'StartMenuExperienceHost', 'ShellExperienceHost', 'SearchHost', 'SearchApp', 'SearchUI',
    'TextInputHost', 'dllhost', 'ApplicationFrameHost', 'LockApp', 'SecurityHealthSystray',
    'SecurityHealthService', 'smartscreen', 'Widgets', 'WidgetService', 'ShellHost',
    'System', 'Idle', 'Registry', 'smss', 'services', 'lsass', 'MsMpEng', 'NisSrv',
    'audiodg', 'Memory Compression', 'SgrmBroker', 'spoolsv', 'IMEPadSvr', 'TabTip'
)

# 백신 (V3 Lite 등 안랩 제품): 종료 시도조차 하지 않음
#  - 이름 패턴 또는 설치 경로(...\AhnLab\...)로 판단
$script:PR_NeverClosePatterns = @('V3*', 'AhnLab*', 'Ahn*', 'ASDSvc*', 'ASDCli*', 'ASDUp*', 'ASDCr*', 'ASDWsc*')
$script:PR_NeverClosePathPattern = '\\AhnLab\\'

# 보안 프로그램 판별용 (이름/경로/회사/설명/제품명 중 하나라도 맞으면 보안 프로그램으로 보고 절대 건드리지 않음)
$script:PR_SecurityPattern = (@(
    # 백신
    'AhnLab', 'V3', 'ASDSvc', 'ESTsoft', 'ALYac', '알약', 'Hauri', 'ViRobot', '바이로봇',
    'Windows Defender', 'Microsoft Defender', 'MsMpEng', 'MpCmdRun', 'MpDefender', 'SecurityHealth', 'SecHealth', 'Windows Security', 'Windows 보안',
    'Norton', 'Symantec', 'McAfee', 'Kaspersky', 'ESET', 'Bitdefender', 'Avast', 'AVG', 'Avira', 'Trend Micro',
    'Sophos', 'Malwarebytes', 'Webroot', 'F-Secure', 'Panda', 'Comodo', 'CrowdStrike', 'SentinelOne', 'Cylance',
    'Carbon Black', 'Cortex', 'Fortinet', 'FortiClient', 'Check Point', 'Trellix', 'Huorong',
    # 은행/공인인증/키보드 보안
    'nProtect', 'INCA', 'Interezen', 'IPinside', 'Wizvera', 'Veraport', 'Delfino', 'Raonsecure', 'TouchEn',
    'AnySign', 'MagicLine', 'Dreamsecurity', 'Softforum', 'XecureWeb', 'KSign', 'Initech', 'INISAFE', 'CrossEX',
    'Kings Information', 'KeySharp', 'SignKorea', 'yessign', 'CrossCert', 'Safe Transaction', 'UniSign',
    # 문서보안/DLP/NAC/PC 관리
    'Fasoo', 'SoftCamp', 'MarkAny', 'Somansa', 'DocuMento', 'Genian', 'Jiransoft', 'OfficeKeeper', 'Netand',
    'PC-Off', 'Nasca', 'DRM', 'DLP', 'EDR', 'Antivirus', 'Anti-Virus', 'AntiMalware', 'Anti-Malware',
    'Firewall', 'Endpoint Protection', 'Endpoint Security', '백신', '보안'
) | ForEach-Object { [regex]::Escape($_) }) -join '|'


function Test-NeverCloseProcess {
    param($Proc)
    foreach ($k in $script:PR_NeverClosePatterns) { if ($Proc.ProcessName -like $k) { return $true } }

    $path = $null; $info = ''
    try { $path = $Proc.Path } catch {}
    # 경로를 읽을 수 없는 프로세스(시스템/관리자 권한/보호 프로세스)는 손대지 않음
    if (-not $path) { return $true }
    if ($path -match $script:PR_NeverClosePathPattern) { return $true }
    try { $info = '{0} {1} {2}' -f $Proc.Company, $Proc.Description, $Proc.Product } catch {}

    # 보안 프로그램
    if (('{0} {1} {2}' -f $Proc.ProcessName, $path, $info) -match $script:PR_SecurityPattern) { return $true }

    # 장치 드라이버 도우미 (소리/그래픽/터치패드 등)
    if ($path -match '\\System32\\DriverStore\\') { return $true }
    if ($path -match '\\Windows Defender|\\Windows Security') { return $true }
    return $false
}

# 창이 없어도 종료할 개발/터미널 도구
$script:PR_DevTools = @(
    'node', 'python', 'pythonw', 'py', 'claude', 'code', 'git', 'git-remote-https', 'bash', 'sh',
    'npx', 'npm', 'uv', 'uvx', 'deno', 'bun', 'java', 'javaw', 'cmd', 'powershell', 'pwsh',
    'wsl', 'wslhost', 'ssh'
)

$script:PR_Owner = '열린 프로그램 (저장하지 않은 내용은 사라집니다)'

# 이 정리 도구 자신과 그 부모(cmd 창 등)는 닫지 않음
function Get-SelfProcessIds {
    $keep = New-Object 'System.Collections.Generic.HashSet[int]'
    [void]$keep.Add([int]$PID)
    try { $all = @(Get-CimInstance Win32_Process -ErrorAction Stop) } catch { $all = @() }
    $byId = @{}
    foreach ($p in $all) { $byId[[int]$p.ProcessId] = $p }
    $cur = [int]$PID
    $guard = 0
    while ($byId.ContainsKey($cur) -and $guard -lt 20) {
        [void]$keep.Add($cur)
        $parent = [int]$byId[$cur].ParentProcessId
        if ($parent -eq $cur -or $parent -eq 0) { break }
        $cur = $parent
        $guard++
    }
    foreach ($p in $all) {
        if ($p.Name -ieq 'conhost.exe' -and $keep.Contains([int]$p.ParentProcessId)) { [void]$keep.Add([int]$p.ProcessId) }
    }
    return , $keep
}

function Get-KeepProcessNames {
    $names = @($script:PR_NeverClose)
    foreach ($t in $KeepProcesses) {
        if ($t) { $names += (([string]$t).Trim() -replace '\.exe$', '') }
    }
    return $names
}

function Get-ExplorerWindows {
    try {
        $sh = New-Object -ComObject Shell.Application
        return @($sh.Windows() | Where-Object { $_.FullName -match 'explorer\.exe$' })
    } catch { return @() }
}

function Get-ProcessActions {
    $actions = New-Object System.Collections.Generic.List[object]
    $mySession = (Get-Process -Id $PID).SessionId
    $selfIds   = Get-SelfProcessIds
    $keepNames = Get-KeepProcessNames

    $procs = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
        $_.SessionId -eq $mySession -and -not $selfIds.Contains([int]$_.Id) -and ($keepNames -notcontains $_.ProcessName) -and
        -not (Test-NeverCloseProcess $_)
    })

    # 종료할 프로그램 이름: 창이 떠 있거나, 개발/터미널 도구
    $targetNames = @{}
    foreach ($p in $procs) {
        $hasWindow = ($p.MainWindowHandle -ne [IntPtr]::Zero)
        $ppath = ''; try { $ppath = [string]$p.Path } catch {}
        # Windows 폴더의 프로그램은 제목이 있는 창(메모장, 그림판 등 사용자가 연 것)만 종료
        if ($ppath.StartsWith($env:SystemRoot, [StringComparison]::OrdinalIgnoreCase)) { $hasWindow = $hasWindow -and [bool]$p.MainWindowTitle }
        # Microsoft 기본 앱(사진, 계산기, 새 메모장/그림판, 녹음기, 캡처 도구 등)은 창이 없어 보여도 종료
        $storeApp = ($ppath -match '\\WindowsApps\\Microsoft')
        if ($hasWindow -or $storeApp -or ($script:PR_DevTools -contains $p.ProcessName)) {
            $targetNames[$p.ProcessName.ToLowerInvariant()] = $true
        }
    }

    # 같은 이름의 프로세스(크롬 보조 프로세스 등)는 함께 종료
    foreach ($g in ($procs | Where-Object { $targetNames.ContainsKey($_.ProcessName.ToLowerInvariant()) } | Group-Object ProcessName)) {
        $ids = @($g.Group | ForEach-Object { [int]$_.Id })
        $title = $null
        $w = $g.Group | Where-Object { $_.MainWindowTitle } | Select-Object -First 1
        if ($w) { $title = $w.MainWindowTitle }
        $desc = '{0} ({1}개)' -f $g.Name, $ids.Count
        if ($title) { $desc += ' - ' + $title }
        $actions.Add((New-Action -Kind 'CloseApp' -Path ($g.Name + '.exe') -Detail $desc -Owner $script:PR_Owner -Data $ids))
    }

    $ew = @(Get-ExplorerWindows).Count
    if ($ew -gt 0) {
        $actions.Add((New-Action -Kind 'CloseExplorer' -Path '파일 탐색기' -Detail ('열린 폴더 창 {0}개 닫기' -f $ew) -Owner $script:PR_Owner))
    }
    return $actions.ToArray()
}

# 모든 프로그램을 즉시 강제 종료 (확인 창/대기 없음)
# 반환: 각 작업별 결과 (Action, Ok, Error)
function Invoke-ProcessActions {
    param($Actions)
    $results = New-Object System.Collections.Generic.List[object]
    $apps = @($Actions | Where-Object { $_.Kind -eq 'CloseApp' })

    # 검사 후 같은 번호를 다른 프로그램이 쓰게 된 경우를 막기 위해 이름도 확인
    function Get-Alive($a) {
        $name = $a.Path -replace '\.exe$', ''
        return @(@($a.Data) | Where-Object {
            $p = Get-Process -Id $_ -ErrorAction SilentlyContinue
            $p -and ($p.ProcessName -ieq $name)
        })
    }

    # 1) 강제 종료
    foreach ($a in $apps) {
        foreach ($id in (Get-Alive $a)) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
    }

    # 2) 탐색기 폴더 창 닫기 (탐색기 자체/작업표시줄은 유지)
    foreach ($a in @($Actions | Where-Object { $_.Kind -eq 'CloseExplorer' })) {
        foreach ($w in (Get-ExplorerWindows)) { try { $w.Quit() } catch {} }
        $results.Add([pscustomobject]@{ Action = $a; Ok = $true; Error = $null })
    }

    Start-Sleep -Milliseconds 1000

    # 3) 확인 (남은 것은 한 번 더 강제 종료)
    foreach ($a in $apps) {
        $left = @(Get-Alive $a)
        if ($left.Count -gt 0) {
            foreach ($id in $left) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
            Start-Sleep -Milliseconds 500
            $left = @(Get-Alive $a)
        }
        if ($left.Count -eq 0) {
            $results.Add([pscustomobject]@{ Action = $a; Ok = $true; Error = $null })
        } else {
            $results.Add([pscustomobject]@{ Action = $a; Ok = $false; Error = ('종료하지 못함 (PID ' + ($left -join ', ') + ')') })
        }
    }
    return $results.ToArray()
}
# ===== 모듈 끝: modules/Processes.ps1 =====
# ===== 모듈: modules/Gemini.ps1 =====
<#
  웹 제미나이 클렌징 모듈 (크롬, 로그인 유지)

  지우는 것
    1) 스킬 : 맞춤설정 > 스킬 > "설치됨" 제목 아래 항목만
              ("전체" 제목 아래 기본 제공 스킬은 절대 건드리지 않음. "설치됨" 제목을 못 찾으면 아무것도 지우지 않음)
    2) 활동 : Gemini 앱 활동(Gemini 기록) > 삭제 > 전체 기간
              (대화 기록이 함께 지워짐)
    * Gem 은 지우지 않음

  방법
    로그인된 크롬에서 페이지를 열고, 개발자 도구 콘솔(Ctrl+Shift+J)에
    버튼을 차례로 누르는 스크립트를 넣어 실행합니다.
    버튼은 화면 위치가 아니라 이름(삭제/제거/전체 기간...)으로 찾습니다.
    로그인 정보(쿠키)는 건드리지 않습니다.

  안전장치
    - 키 입력 전에 항상 "지금 맨 앞 창이 크롬인지" 확인. 아니면 즉시 중단
    - 개발자 도구가 정책으로 막혀 있으면 실행하지 않음
    - 한글 입력기 상태와 상관없이 입력되도록 유니코드 입력 사용
    - 실패해도 나머지 정리(파일/Claude Code)는 계속 진행
#>

$script:GM_Tag = '[GEMINI-CLEAN]'

$script:GM_Rounds = @(
    @{ Mode = 'skills';   Url = 'https://gemini.google.com/customize/skills';   Label = '제미나이 스킬(설치됨)' },
    @{ Mode = 'activity'; Url = 'https://myactivity.google.com/product/gemini'; Label = '제미나이 활동 기록(전체 기간)' }
)

# ---------------------------------------------------------------- 브라우저에서 실행할 스크립트
# 주의: 한 줄로 합쳐서 입력할 수도 있도록 // 주석 없이, 문장 끝마다 ; 를 붙임
$script:GM_Js = @'
(async function(){
var MODE='__MODE__';
var TAG='[GEMINI-CLEAN] __RID__';
var res={deleted:0,skipped:0,note:'',dbg:'',menu:''};
function sleep(ms){return new Promise(function(r){setTimeout(r,ms);});}
function title(s){document.title=TAG+' '+s;}
function arr(x){return Array.prototype.slice.call(x);}
function vis(el){if(!el){return false;}var r=el.getBoundingClientRect();return r.width>0&&r.height>0;}
function realClick(el){var o={bubbles:true,cancelable:true,view:window};['pointerover','mouseover','pointerdown','mousedown','pointerup','mouseup','click'].forEach(function(t){var E=/^pointer/.test(t)&&window.PointerEvent?PointerEvent:MouseEvent;el.dispatchEvent(new E(t,o));});}
function clean(s){return(s||'').replace(/\s+/g,' ').trim();}
function txt(el){return clean((el.innerText||'')+' '+(el.getAttribute('aria-label')||'')+' '+(el.getAttribute('mattooltip')||'')+' '+(el.getAttribute('title')||''));}
var DEL=/(삭제|설치\s*제거|설치\s*해제|제거|해제|delete|remove|uninstall)/i;
var DEL1=/(삭제|delete)/i;
var CANCEL=/(취소|cancel|닫기|close|아니요|^no$)/i;
async function waitFor(fn,ms){var t=Date.now();while(Date.now()-t<ms){var v=fn();if(v){return v;}await sleep(200);}return null;}
function btns(root){return arr((root||document).querySelectorAll('button, [role="button"]')).filter(vis);}
function dialogs(){return arr(document.querySelectorAll('mat-dialog-container, [role="dialog"], [role="alertdialog"]')).filter(vis);}
function menuItems(){return arr(document.querySelectorAll('[role="menuitem"], [role="menuitemradio"], [role="option"], .mat-mdc-menu-item, .cdk-overlay-container button')).filter(vis);}
function closeMenus(){document.body.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',code:'Escape',keyCode:27,bubbles:true}));var bd=document.querySelector('.cdk-overlay-backdrop');if(bd){bd.click();}}
function confirmBtn(){var c=document.querySelector('[data-test-id="confirm-button"]');if(vis(c)){return c;}var dl=dialogs();for(var i=0;i<dl.length;i++){var bs=btns(dl[i]).filter(function(x){return !CANCEL.test(clean(x.innerText));});var b=bs.find(function(x){return DEL.test(txt(x));})||bs.find(function(x){return /^(확인|ok|예|yes|계속|continue)$/i.test(clean(x.innerText));});if(b){return b;}}return null;}
function textEl(re,after){return arr(document.querySelectorAll('h1, h2, h3, h4, [role="heading"], div, span, p')).filter(vis).find(function(x){if(x.children.length>=3){return false;}if(after&&!(after.compareDocumentPosition(x)&Node.DOCUMENT_POSITION_FOLLOWING)){return false;}return re.test(clean(x.innerText));});}
function heads(){var s=textEl(/^(설치됨|installed)\s*(\(.*\))?$/i);if(!s){return null;}var e=textEl(/^(전체|all)\s*(\(.*\))?$/i,s);return{s:s,e:e};}
function between(h,el){var a=!!(h.s.compareDocumentPosition(el)&Node.DOCUMENT_POSITION_FOLLOWING);var b=!h.e||!!(h.e.compareDocumentPosition(el)&Node.DOCUMENT_POSITION_PRECEDING);return a&&b;}
function iconOnly(b){var t=clean(b.innerText).replace(/\s/g,'');return t===''||/^(more_vert|more_horiz|⋮|…|\.\.\.|···)$/i.test(t);}
function moreButtons(){return arr(document.querySelectorAll('gem-icon-button.more-button button, gem-icon-button[fonticonname="more_horiz"] button, button[aria-label="옵션 더보기"], button[aria-label="More options"]')).filter(function(b,idx,a){return vis(b)&&a.indexOf(b)===idx;});}
function pickSkills(){var h=heads();if(!h){return[];}return moreButtons().filter(function(b){return between(h,b);});}
function skillDbg(){var h=heads();if(!h){return 'nohead';}return 'more='+moreButtons().length;}
function rowKey(b){var r=b.parentElement;for(var i=0;i<10&&r&&clean(r.innerText).length<3;i++){r=r.parentElement;}return clean(r?r.innerText:'').slice(0,60)||('btn'+moreButtons().indexOf(b));}
async function deleteVia(btn){
btn.scrollIntoView({block:'center'});
await sleep(300);
realClick(btn);
await waitFor(function(){return menuItems().length>0;},3000);
await sleep(400);
var items=menuItems();
if(!res.menu){res.menu=' menu='+items.map(function(x){return clean(x.innerText);}).join('/').slice(0,80);}
var item=document.querySelector('[data-test-id="delete-button"]');
if(!vis(item)){item=items.find(function(x){return DEL1.test(txt(x));})||items.find(function(x){return DEL.test(txt(x));});}
if(!item){closeMenus();await sleep(600);return false;}
realClick(item);
var ok=await waitFor(confirmBtn,4000);
if(ok){realClick(ok);}
await sleep(2000);
return true;
}
function clickText(re){var c=arr(document.querySelectorAll('a, button, [role="tab"], [role="link"], [role="button"], span, div')).filter(vis).find(function(x){return x.children.length<4&&re.test(clean(x.innerText));});if(c){c.click();return true;}return false;}
async function gotoSkills(){if(await waitFor(heads,8000)){return true;}clickText(/^(맞춤설정|맞춤 설정|personalization|customize)$/i);await sleep(3000);if(heads()){return true;}clickText(/^(스킬|skills)$/i);await sleep(3000);return !!(await waitFor(heads,5000));}
function skillsPageShown(){return !!(textEl(/^(전체|all)\s*\(.*\)$/i)||textEl(/^(스킬|skills)$/i));}
async function doSkills(){
if(!(await gotoSkills())){if(await waitFor(skillsPageShown,4000)){res.note='remain=0 none-installed';}else if(!/\/customize\/skills/.test(location.pathname)){res.note='remain=0 no-skills-page';}else{res.note='installed-section-not-found';}return;}
res.dbg='found='+pickSkills().length;if(!pickSkills().length){res.dbg+=' '+skillDbg();}
var tries={};var guard=0;
while(guard++<100){
var b=pickSkills().find(function(x){return(tries[rowKey(x)]||0)<2;});
if(!b){break;}
var k=rowKey(b);tries[k]=(tries[k]||0)+1;
title('RUNNING skills '+res.deleted);
if(await deleteVia(b)){res.deleted++;}else{res.skipped++;tries[k]=99;}
}
res.note='remain='+pickSkills().length;
}
var EMPTY=/(활동이 없습니다|활동 없음|표시할 활동이 없|삭제할 활동이 없|선택된 활동이 없|no activity|nothing to delete)/i;
function isEmpty(){return EMPTY.test(document.body.innerText);}
function delBtn(){return btns().find(function(x){var t=clean(x.innerText).replace(/arrow_drop_down|expand_more/g,'').trim();return /^(활동 삭제|삭제|delete activity|delete)$/i.test(t);});}
function closeBtnIn(dl){var bs=btns(dl);var w=bs.filter(function(x){return /^(닫기|확인|완료)$/.test(clean(x.innerText));});if(w.length){return w[w.length-1];}var e=bs.filter(function(x){return /^(close|ok|done)$/i.test(clean(x.innerText));});if(e.length){return e[e.length-1];}return bs.find(function(x){return /(닫기|close)/i.test(txt(x));});}
async function doActivity(){
var b=await waitFor(function(){return delBtn()||(isEmpty()?'empty':null);},10000);
if(b==='empty'){await sleep(1500);b=delBtn();if(!b){res.note='empty=yes already';return;}}
if(!b){res.note='delete-button-not-found';return;}
b.click();await sleep(1500);
var all=await waitFor(function(){return arr(document.querySelectorAll('[role="menuitem"], [role="menuitemradio"], [role="option"], li, button, span, div')).filter(vis).find(function(x){return x.children.length<3&&/^(전체\s*기간|all\s*time)$/i.test(clean(x.innerText));});},5000);
if(!all){res.note='all-time-not-found';closeMenus();return;}
all.click();await sleep(2000);
for(var i=0;i<4;i++){
var dl=await waitFor(function(){var d=dialogs();return d.length?d:null;},5000);
if(!dl){break;}
var emptyDlg=dl.find(function(d){return EMPTY.test(d.innerText||'');});
if(emptyDlg){var cb=closeBtnIn(emptyDlg);if(cb){cb.click();}else{closeMenus();}await sleep(1000);res.note='empty=yes nothing-to-delete';return;}
var c=null;
for(var j=0;j<dl.length&&!c;j++){var bs=btns(dl[j]).filter(function(x){return !CANCEL.test(clean(x.innerText));});c=bs.find(function(x){return DEL.test(txt(x));})||bs.find(function(x){return /^(다음|next|확인|ok|알겠습니다|got it)$/i.test(clean(x.innerText));})||null;}
if(!c){break;}
c.click();res.deleted++;await sleep(2500);
}
if(res.deleted===0){res.note='confirm-not-found';return;}
await sleep(2000);
res.note=isEmpty()?'empty=yes':'empty=unknown';
}
title('RUNNING '+MODE);
try{
if(/accounts\.google\.com/.test(location.host)){res.note='not-logged-in';}
else if(MODE==='skills'){await doSkills();}
else if(MODE==='activity'){await doActivity();}
}catch(e){res.note='error:'+e.message;}
var fin='DONE deleted='+res.deleted+' skipped='+res.skipped+' '+res.note+(res.dbg?' '+res.dbg:'')+res.menu;
console.log(TAG,fin);
var n=0;var iv=setInterval(function(){title(fin);n++;if(n>120){clearInterval(iv);}},500);
})();
'@

# ---------------------------------------------------------------- Windows 키 입력 도우미
$script:GM_CSharp = @'
using System;
using System.Text;
using System.Threading;
using System.Runtime.InteropServices;
public static class GmInput {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder sb, int max);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
    [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int n);
    [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a, uint b, bool f);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
    [DllImport("user32.dll", SetLastError = true)] static extern uint SendInput(uint n, INPUT[] inputs, int size);

    [StructLayout(LayoutKind.Sequential)] struct INPUT { public uint type; public InputUnion u; }
    [StructLayout(LayoutKind.Explicit)] struct InputUnion { [FieldOffset(0)] public MOUSEINPUT mi; [FieldOffset(0)] public KEYBDINPUT ki; }
    [StructLayout(LayoutKind.Sequential)] struct MOUSEINPUT { public int dx; public int dy; public uint mouseData; public uint dwFlags; public uint time; public IntPtr dwExtraInfo; }
    [StructLayout(LayoutKind.Sequential)] struct KEYBDINPUT { public ushort wVk; public ushort wScan; public uint dwFlags; public uint time; public IntPtr dwExtraInfo; }

    public static IntPtr FindWindowTitle(string part) {
        IntPtr found = IntPtr.Zero;
        EnumWindows(delegate (IntPtr h, IntPtr l) {
            if (!IsWindowVisible(h)) return true;
            StringBuilder sb = new StringBuilder(512);
            GetWindowText(h, sb, 512);
            if (sb.ToString().IndexOf(part, StringComparison.OrdinalIgnoreCase) >= 0) {
                // 크롬 프로그램의 창만 대상으로 함 (제목에 Gemini 가 들어간 터미널/폴더/문서 창 등은 무시)
                uint wpid; GetWindowThreadProcessId(h, out wpid);
                string pname = "";
                try { pname = System.Diagnostics.Process.GetProcessById((int)wpid).ProcessName; } catch { }
                if (!pname.Equals("chrome", StringComparison.OrdinalIgnoreCase)) return true;
                found = h; return false;
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }
    public static string Title(IntPtr h) { StringBuilder sb = new StringBuilder(512); GetWindowText(h, sb, 512); return sb.ToString(); }
    public static uint WindowPid(IntPtr h) { uint pid; GetWindowThreadProcessId(h, out pid); return pid; }
    public static IntPtr Foreground() { return GetForegroundWindow(); }
    public static bool Focus(IntPtr h) {
        if (IsIconic(h)) ShowWindow(h, 9);
        IntPtr fg = GetForegroundWindow();
        uint dummy;
        uint ft = GetWindowThreadProcessId(fg, out dummy);
        uint me = GetCurrentThreadId();
        bool att = false;
        if (ft != me) att = AttachThreadInput(me, ft, true);
        BringWindowToTop(h);
        bool r = SetForegroundWindow(h);
        if (att) AttachThreadInput(me, ft, false);
        // [해결책 2] Alt 키 기법: 아직 맨 앞이 아니면 Alt 를 누른 상태에서 다시 시도 (최대 3번)
        for (int i = 0; i < 3 && GetForegroundWindow() != h; i++) {
            keybd_event(0x12, 0, 0, UIntPtr.Zero);          // Alt 누름
            BringWindowToTop(h);
            SetForegroundWindow(h);
            keybd_event(0x12, 0, 2, UIntPtr.Zero);          // Alt 뗌
            Thread.Sleep(300);
        }
        return r || GetForegroundWindow() == h;
    }
    public static void Key(byte vk) { keybd_event(vk, 0, 0, UIntPtr.Zero); Thread.Sleep(20); keybd_event(vk, 0, 2, UIntPtr.Zero); Thread.Sleep(20); }
    public static void Combo(byte[] mods, byte vk) {
        foreach (byte m in mods) { keybd_event(m, 0, 0, UIntPtr.Zero); Thread.Sleep(20); }
        Key(vk);
        for (int i = mods.Length - 1; i >= 0; i--) { keybd_event(mods[i], 0, 2, UIntPtr.Zero); Thread.Sleep(20); }
    }
    public static void Type(string s) {
        int size = Marshal.SizeOf(typeof(INPUT));
        foreach (char c in s) {
            INPUT[] a = new INPUT[2];
            a[0].type = 1; a[0].u.ki.wScan = (ushort)c; a[0].u.ki.dwFlags = 4;
            a[1].type = 1; a[1].u.ki.wScan = (ushort)c; a[1].u.ki.dwFlags = 4 | 2;
            SendInput(2, a, size);
            Thread.Sleep(3);
        }
    }
}
'@

function Initialize-GmInput {
    if (-not ('GmInput' -as [type])) { Add-Type -TypeDefinition $script:GM_CSharp -Language CSharp }
}

function Get-ChromePath {
    foreach ($k in @('HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe',
                     'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe',
                     'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe')) {
        try { $v = (Get-ItemProperty -Path $k -ErrorAction Stop).'(default)'; if ($v -and (Test-Path -LiteralPath $v)) { return $v } } catch {}
    }
    foreach ($p in @("$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
                     "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
                     "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe")) {
        if ($p -and (Test-Path -LiteralPath $p)) { return $p }
    }
    return $null
}

function Test-ChromeDevToolsBlocked {
    foreach ($k in @('HKLM:\SOFTWARE\Policies\Google\Chrome', 'HKCU:\SOFTWARE\Policies\Google\Chrome')) {
        try { if ((Get-ItemProperty -Path $k -ErrorAction Stop).DeveloperToolsAvailability -eq 2) { return $true } } catch {}
    }
    return $false
}

# 맨 앞 창이 크롬인지 (키 입력 전 안전 확인)
function Test-ChromeForeground {
    $h = [GmInput]::Foreground()
    if ($h -eq [IntPtr]::Zero) { return $false }
    $p = Get-Process -Id ([GmInput]::WindowPid($h)) -ErrorAction SilentlyContinue
    return ($p -and $p.ProcessName -ieq 'chrome')
}

function Wait-WindowTitle {
    param([string]$Part, [int]$Seconds)
    $deadline = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $deadline) {
        $h = [GmInput]::FindWindowTitle($Part)
        if ($h -ne [IntPtr]::Zero) { return $h }
        Start-Sleep -Milliseconds 400
    }
    return [IntPtr]::Zero
}

function Send-ChromeKeys {
    param([scriptblock]$Do)
    if (-not (Test-ChromeForeground)) { throw '맨 앞 창이 크롬이 아니어서 키 입력을 중단했습니다' }
    & $Do
}

# 콘솔이 열려 있고 입력이 콘솔로 가는지 확인 (페이지 제목을 바꾸는 명령을 넣어 봄)
function Confirm-Console {
    param([string]$Mark)
    Send-ChromeKeys { [GmInput]::Type("document.title='$Mark';"); [GmInput]::Key(0x0D) }
    return ((Wait-WindowTitle -Part $Mark -Seconds 3) -ne [IntPtr]::Zero)
}

function Open-Console {
    param([string]$Prefix, [switch]$AlreadyOpen)
    for ($i = 0; $i -lt 3; $i++) {
        if ($i -gt 0 -or -not $AlreadyOpen) {
            Send-ChromeKeys { [GmInput]::Combo([byte[]](0x11, 0x10), 0x4A) }     # Ctrl+Shift+J
            Start-Sleep -Seconds 3
        }
        if (Confirm-Console -Mark ("$Prefix READY" + (Get-Random -Maximum 9999))) { return $true }
    }
    return $false
}

# 스크립트 넣기: 붙여넣기 -> (막히면) allow pasting -> 붙여넣기 허용 -> 한 줄로 직접 입력
function Send-Script {
    param([string]$Js, [string]$Prefix)
    $running = "$Prefix RUNNING"
    foreach ($a in @($null, 'allow pasting', '붙여넣기 허용')) {
        if ($a) { Send-ChromeKeys { [GmInput]::Type($a); [GmInput]::Key(0x0D) }; Start-Sleep -Milliseconds 800 }
        Set-Clipboard -Value $Js
        Send-ChromeKeys { [GmInput]::Combo([byte[]](0x11), 0x56); Start-Sleep -Milliseconds 500; [GmInput]::Key(0x0D) }   # Ctrl+V, Enter
        if ((Wait-WindowTitle -Part $running -Seconds 4) -ne [IntPtr]::Zero) { return $true }
    }
    Send-ChromeKeys { [GmInput]::Type(($Js -replace "`r?`n", ' ')); [GmInput]::Key(0x0D) }
    return ((Wait-WindowTitle -Part $running -Seconds 5) -ne [IntPtr]::Zero)
}

# 한 단계(스킬/활동) 실행. 반환: 결과 문자열 (DONE ...)
function Invoke-GeminiRound {
    param($Round, [string]$ChromePath)
    $rid = 'r' + (Get-Random -Maximum 999999)
    $prefix = "$($script:GM_Tag) $rid"
    $js = $script:GM_Js.Replace('__MODE__', $Round.Mode).Replace('__RID__', $rid)

    Start-Process -FilePath $ChromePath -ArgumentList $Round.Url | Out-Null
    Start-Sleep -Seconds 6
    $h = [IntPtr]::Zero
    foreach ($part in @('Gemini', '활동', 'Activity', 'Google')) {
        $h = Wait-WindowTitle -Part $part -Seconds 8
        if ($h -ne [IntPtr]::Zero) { break }
    }
    if ($h -eq [IntPtr]::Zero) { throw '크롬 창을 찾지 못했습니다 (로그인 안 됨 또는 인터넷 문제)' }
    [void][GmInput]::Focus($h)
    Start-Sleep -Milliseconds 800

    try {
        if (-not (Open-Console -Prefix $prefix)) { throw '크롬 개발자 도구 콘솔을 열지 못했습니다' }
        if (-not (Send-Script -Js $js -Prefix $prefix)) { throw '삭제 스크립트를 실행하지 못했습니다' }

        # 끝날 때까지 기다림 (최대 4분). 페이지 이동으로 스크립트가 멈추면 다시 넣음 (최대 2번)
        $deadline = (Get-Date).AddMinutes(4)
        $missing = 0; $again = 0
        while ((Get-Date) -lt $deadline) {
            $done = [GmInput]::FindWindowTitle("$prefix DONE")
            if ($done -ne [IntPtr]::Zero) {
                $t = [GmInput]::Title($done)
                return $t.Substring($t.IndexOf('DONE')).Replace(' - Google Chrome', '').Trim()
            }
            if ([GmInput]::FindWindowTitle("$prefix RUNNING") -ne [IntPtr]::Zero) { $missing = 0 } else { $missing++ }
            if ($missing -ge 15 -and $again -lt 2) {
                $again++; $missing = 0
                Start-Sleep -Seconds 3
                if (-not (Open-Console -Prefix $prefix -AlreadyOpen)) { throw '페이지 이동 후 콘솔을 다시 열지 못했습니다' }
                if (-not (Send-Script -Js $js -Prefix $prefix)) { throw '페이지 이동 후 스크립트를 다시 넣지 못했습니다' }
            }
            Start-Sleep -Milliseconds 400
        }
        throw '시간 안에 끝나지 않았습니다 (4분)'
    } finally {
        try { Set-Clipboard -Value ' ' } catch {}
    }
}

# 메인에서 호출: 결과 목록 반환 (Label, Ok, Message)
function Invoke-GeminiCleanup {
    $results = @()
    $chrome = Get-ChromePath
    if (-not $chrome) { Write-Log '제미나이: 크롬이 설치되어 있지 않아 건너뜁니다.' 'WARN'; return $results }
    if (Test-ChromeDevToolsBlocked) { Write-Log '제미나이: 크롬 개발자 도구가 정책으로 막혀 있어 건너뜁니다.' 'WARN'; return $results }
    try { Initialize-GmInput } catch { Write-Log ('제미나이: 키 입력 도우미를 준비하지 못했습니다: ' + $_.Exception.Message) 'ERROR'; return $results }

    Write-Host '  ※ 제미나이 정리 중에는 마우스와 키보드를 만지지 마세요. (1~2분)' -ForegroundColor Yellow
    foreach ($r in $script:GM_Rounds) {
        Write-Log ('제미나이: {0} 정리 시작' -f $r.Label)
        try {
            $msg = Invoke-GeminiRound -Round $r -ChromePath $chrome
            $ok = ($msg -match 'deleted=[1-9]|remain=0|empty=yes') -and ($msg -notmatch 'not-logged-in|not-found|error:')
            $results += [pscustomobject]@{ Label = $r.Label; Ok = $ok; Message = $msg }
        } catch {
            $results += [pscustomobject]@{ Label = $r.Label; Ok = $false; Message = $_.Exception.Message }
        }
    }
    return $results
}
# ===== 모듈 끝: modules/Gemini.ps1 =====

# 경로가 아닌 작업 (보호 목록/검증 대상에서 제외)
$NonPathKinds = @('CloseApp', 'CloseExplorer', 'EmptyRecycleBin', 'ClearRecent', 'ClearClipboard')
$ProcessKinds = @('CloseApp', 'CloseExplorer')

# 모든 모듈의 정리 대상 수집 + 보호 목록 적용 + 중복(이미 지울 폴더 안의 항목) 제거
function Get-AllActions {
    param([switch]$Quiet, [switch]$NoProcesses)
    $all = @()
    if (-not $NoProcesses) { $all += @(Get-ProcessActions) }
    $all += @(Get-ClaudeCodeActions -Profiles $Profiles -BaselineDir $BaselineDir -ToolRoot $SelfPath)
    $all += @(Get-FilesActions)

    $all = @($all | Where-Object {
        if ($NonPathKinds -contains $_.Kind) { return $true }
        if (Test-Protected -Path $_.Path -Protected $Protected) {
            if (-not $Quiet) { Write-Log ('보호 목록에 있어 건너뜀: ' + $_.Path) }
            return $false
        }
        if (Test-ProtectedNameInPath $_.Path) {
            if (-not $Quiet) { Write-Log ('보호 이름이라 건너뜀: ' + $_.Path) }
            return $false
        }
        if ($_.Kind -eq 'Delete' -and (Test-ContainsProtectedName $_.Path)) {
            if (-not $Quiet) { Write-Log ('안에 보호 이름 항목이 있어 건너뜀: ' + $_.Path) }
            return $false
        }
        return $true
    })

    $deleteRoots = New-Object System.Collections.Generic.List[string]
    $result = New-Object System.Collections.Generic.List[object]
    foreach ($a in ($all | Sort-Object @{ Expression = { if ($_.Kind -eq 'Delete') { $_.Path.Length } else { 0 } } })) {
        if ($a.Kind -eq 'Delete') {
            $inside = $false
            foreach ($d in $deleteRoots) {
                if (($a.Path -ieq $d) -or $a.Path.StartsWith($d.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) { $inside = $true; break }
            }
            if ($inside) { continue }
            $deleteRoots.Add($a.Path)
        }
        $result.Add($a)
    }
    return $result.ToArray()
}

function Get-ActionOrder {
    param($A)
    switch ($A.Kind) {
        'EmptyRecycleBin' { return 8 }
        'ClearRecent'     { return 9 }
        'ClearClipboard'  { return 9 }
        default           { return 5 }
    }
}


# ---------------------------------------------------------------- Windows 기본 폴더 점검/복구
# 문서/바탕화면/다운로드 등이 실제로 있는지 확인하고, 없으면 다시 만듦 (한글 이름/아이콘 포함)
$script:KnownFolderDefs = @(
    @{ Reg = 'Personal';                               Name = '문서';     Res = -21770; Icon = -112 },
    @{ Reg = 'Desktop';                                Name = '바탕화면'; Res = -21769; Icon = -183 },
    @{ Reg = '{374DE290-123F-4565-9164-39C4925E467B}'; Name = '다운로드'; Res = -21798; Icon = -184 },
    @{ Reg = 'My Pictures';                            Name = '사진';     Res = -21779; Icon = -113 },
    @{ Reg = 'My Music';                               Name = '음악';     Res = -21790; Icon = -108 },
    @{ Reg = 'My Video';                               Name = '동영상';   Res = -21791; Icon = -189 }
)

function Get-KnownFolderStatus {
    $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
    $props = $null
    try { $props = Get-ItemProperty -Path $key -ErrorAction Stop } catch {}
    $result = @()
    foreach ($d in $script:KnownFolderDefs) {
        $raw = $null
        if ($props) { $raw = $props.($d.Reg) }
        if (-not $raw) { continue }
        $path = [Environment]::ExpandEnvironmentVariables([string]$raw)
        $result += [pscustomobject]@{ Def = $d; Path = $path; Exists = (Test-Path -LiteralPath $path -PathType Container) }
    }
    return $result
}

function Repair-KnownFolder {
    param($Status)
    $path = $Status.Path
    New-Item -ItemType Directory -Force -Path $path -ErrorAction Stop | Out-Null
    $ini = Join-Path $path 'desktop.ini'
    if (-not (Test-Path -LiteralPath $ini)) {
        $text = "[.ShellClassInfo]`r`nLocalizedResourceName=@%SystemRoot%\system32\shell32.dll,$($Status.Def.Res)`r`nIconResource=%SystemRoot%\system32\imageres.dll,$($Status.Def.Icon)`r`n"
        [IO.File]::WriteAllText($ini, $text, [Text.Encoding]::Unicode)
        (Get-Item -LiteralPath $ini -Force).Attributes = 'Hidden, System'
    }
    $dir = Get-Item -LiteralPath $path -Force
    $dir.Attributes = $dir.Attributes -bor [IO.FileAttributes]::ReadOnly   # 한글 이름/아이콘 표시용
}

function Invoke-KnownFolderCheck {
    param([string]$When, [switch]$NoRepair)
    foreach ($st in (Get-KnownFolderStatus)) {
        if ($st.Exists) {
            Write-Log ('[{0}] {1} 폴더 정상: {2}' -f $When, $st.Def.Name, $st.Path)
            continue
        }
        Write-Log ('[{0}] {1} 폴더가 없습니다: {2}' -f $When, $st.Def.Name, $st.Path) 'ERROR'
        if ($NoRepair) { continue }
        try {
            Repair-KnownFolder -Status $st
            Write-Log ('  -> {0} 폴더를 다시 만들었습니다.' -f $st.Def.Name) 'OK'
        } catch {
            Write-Log ('  -> 다시 만들지 못했습니다: ' + $_.Exception.Message) 'ERROR'
        }
    }
}

# ---------------------------------------------------------------- 실행

$Profiles  = @(Get-TargetProfiles)
$Protected = @(Get-ProtectedPaths)

Write-Host ''
Write-Log '=============== 교육장 PC 클렌징 ===============' 'TITLE'
Write-Log ('정리 대상 계정: {0}  ({1})' -f $env:USERNAME, $env:USERPROFILE)
Write-Log ('로그 파일: ' + $LogFile)
Write-Host ''

Write-Host '  ※ 열려 있는 프로그램(엑셀, 크롬, VS Code, 터미널, 탐색기 창 등)은 즉시 강제 종료됩니다.' -ForegroundColor Yellow
Write-Host '    저장하지 않은 내용은 사라집니다.' -ForegroundColor Yellow
Write-Host ''

# ---- 0) 시작 전 기본 폴더 점검 (없으면 복구. 미리보기 모드는 기록만)
Write-Log '시작 전 Windows 기본 폴더 점검' 'TITLE'
Invoke-KnownFolderCheck -When '시작 전' -NoRepair:$Preview
Write-Host ''

# ---- 1) 검색
Write-Log '정리 대상을 찾는 중입니다... (잠시 걸릴 수 있습니다)' 'TITLE'
$actions = @(Get-AllActions)

if ($actions.Count -eq 0) {
    Write-Log '정리할 항목이 없습니다. 이미 깨끗한 상태입니다.' 'OK'
    return
}

# ---- 2) 목록 표시
Write-Host ''
Write-Log ('정리 대상 {0}개' -f $actions.Count) 'TITLE'
$kindLabel = @{
    CloseApp = '[종료]'; CloseExplorer = '[창닫기]'; Delete = '[삭제]'; JsonStrip = '[설정정리]'; Restore = '[기준복원]'
    EmptyRecycleBin = '[휴지통]'; ClearRecent = '[최근항목]'; ClearClipboard = '[클립보드]'
}
foreach ($g in ($actions | Group-Object Owner)) {
    Write-Host ''
    Write-Host ('  ■ {0}  ({1}개)' -f $g.Name, $g.Count) -ForegroundColor Cyan
    foreach ($a in $g.Group) {
        Write-Host ('    {0} {1}' -f $kindLabel[$a.Kind], $a.Detail) -ForegroundColor White
        Write-Host ('           {0}' -f $a.Path) -ForegroundColor DarkGray
    }
}
Write-Host ''

# ---- 3) 미리보기 모드면 여기서 끝
if ($Preview) {
    if ($GeminiCleanup) { Write-Log '제미나이: 실제 실행 시 크롬에서 스킬(설치됨)과 활동 기록(전체 기간)을 삭제합니다.' }
    Write-Log '미리보기 모드: 아무것도 삭제하지 않았습니다. 실제 정리는 AutoCleanup.bat 을 실행하세요.' 'WARN'
    return
}

# ---- 4) 실행
if (Test-Path -LiteralPath $BackupDir) { Remove-PathSafe $BackupDir | Out-Null }
New-Item -ItemType Directory -Force -Path $BackupDir | Out-Null

$ok = 0; $fail = 0

# 4-0) 웹 제미나이 정리 (맨 먼저. 크롬이 켜져 있는 상태에서 진행 -> 다음 단계에서 크롬도 닫힘)
if ($GeminiCleanup) {
    Write-Log '웹 제미나이 정리 중...' 'TITLE'
    # 이 창을 최소화해서 크롬이 맨 앞으로 올 수 있게 함 (끝나면 다시 띄움)
    if (-not ('GtConsole' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class GtConsole {
    [DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
}
'@
    }
    $con = [GtConsole]::GetConsoleWindow()
    Write-Log '이 창을 잠시 최소화합니다. 끝나면 다시 나타납니다.'
    Start-Sleep -Seconds 2
    if ($con -ne [IntPtr]::Zero) { [void][GtConsole]::ShowWindow($con, 6) }   # 6 = 최소화
    Start-Sleep -Milliseconds 800
    try {
        foreach ($g in (Invoke-GeminiCleanup)) {
            if ($g.Ok) { Write-Log ('완료: [제미나이] {0} -> {1}' -f $g.Label, $g.Message) 'OK'; $ok++ }
            else { Write-Log ('실패: [제미나이] {0} -> {1}' -f $g.Label, $g.Message) 'ERROR'; $fail++ }
        }
    } finally {
        if ($con -ne [IntPtr]::Zero) { [void][GtConsole]::ShowWindow($con, 9); [void][GtConsole]::SetForegroundWindow($con) }   # 9 = 다시 띄우기
    }
}

# 4-1) 열린 프로그램 종료 (파일 잠금 해제). 제미나이 정리에 쓴 크롬도 여기서 함께 닫힘
$procActions = @(Get-ProcessActions)
if ($procActions.Count -gt 0) {
    Write-Log '열린 프로그램을 종료하는 중...' 'TITLE'
    foreach ($r in (Invoke-ProcessActions -Actions $procActions)) {
        if ($r.Ok) { Write-Log ('완료: {0} {1}' -f $kindLabel[$r.Action.Kind], $r.Action.Detail) 'OK'; $ok++ }
        else { Write-Log ('실패: {0} {1} -> {2}' -f $kindLabel[$r.Action.Kind], $r.Action.Detail, $r.Error) 'ERROR'; $fail++ }
    }
    Start-Sleep -Milliseconds 1500
}

# 4-2) 파일/설정 정리
foreach ($a in ($actions | Where-Object { ($ProcessKinds -notcontains $_.Kind) -and ($_.Kind -ne 'ClearClipboard') } | Sort-Object @{ Expression = { Get-ActionOrder $_ } })) {
    try {
        if ($a.Kind -in @('EmptyRecycleBin', 'ClearRecent', 'ClearClipboard')) { Invoke-FilesAction -Action $a }
        else { Invoke-CleanupAction -Action $a -BackupDir $BackupDir }
        Write-Log ('완료: {0} {1}' -f $kindLabel[$a.Kind], $a.Path) 'OK'
        $ok++
    } catch {
        Write-Log ('실패: {0} {1} -> {2}' -f $kindLabel[$a.Kind], $a.Path, $_.Exception.Message) 'ERROR'
        $fail++
    }
}

# 4-3) 클립보드 비우기 (제미나이 정리 때 쓴 클립보드 기록까지 지우도록 맨 마지막에)
foreach ($a in @($actions | Where-Object { $_.Kind -eq 'ClearClipboard' })) {
    try { Invoke-FilesAction -Action $a; Write-Log ('완료: {0} {1}' -f $kindLabel[$a.Kind], $a.Path) 'OK'; $ok++ }
    catch { Write-Log ('실패: {0} {1} -> {2}' -f $kindLabel[$a.Kind], $a.Path, $_.Exception.Message) 'ERROR'; $fail++ }
}

# ---- 5) 검증 (다시 검색해서 남은 것이 있는지 확인)
Write-Host ''
Write-Log '검증: 다시 검사하는 중...' 'TITLE'
$remain = @(Get-AllActions -Quiet -NoProcesses | Where-Object { $_.Kind -ne 'ClearClipboard' })

Write-Host ''
Write-Log ('결과: 성공 {0} / 실패 {1}' -f $ok, $fail) 'TITLE'
if ($remain.Count -eq 0) {
    Write-Log '검증 통과: 남은 실습 파일/폴더, Claude Code 스킬/MCP/사용 기록이 없습니다.' 'OK'
} else {
    Write-Log ('검증: 아직 {0}개 항목이 남아 있습니다. (사용 중인 파일이거나 권한 문제)' -f $remain.Count) 'ERROR'
    foreach ($r in $remain) { Write-Log ('  남음: ' + $r.Path) 'ERROR' }
    Write-Log 'PC 를 재시작한 뒤 다시 실행해 보세요.' 'WARN'
}

# ---- 6) 끝난 뒤 기본 폴더 점검 (정리 중에 사라졌다면 원인 기록 + 복구)
Write-Host ''
Write-Log '종료 전 Windows 기본 폴더 점검' 'TITLE'
Invoke-KnownFolderCheck -When '정리 후'
