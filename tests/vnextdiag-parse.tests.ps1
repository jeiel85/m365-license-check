# vnextdiag 출력 파싱 회귀 테스트 (Pester 없이 pwsh만으로 실행)
#   pwsh -NoProfile -File tests/vnextdiag-parse.tests.ps1
# m365-license-check.cmd에서 파싱 함수 정의만 꺼내 실행하므로 레지스트리·Office 없이 돈다.
$ErrorActionPreference = 'Stop'
$path = Join-Path $PSScriptRoot '..' 'm365-license-check.cmd'
$ast = [System.Management.Automation.Language.Parser]::ParseInput([IO.File]::ReadAllText($path, [Text.Encoding]::UTF8), [ref]$null, [ref]$null)
foreach ($name in 'Get-JsonObjectText', 'ConvertFrom-VNextDiagOutput', 'Invoke-Diagnose') {
    $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
    if (-not $fn) { throw "$name 정의를 찾지 못함" }
    . ([scriptblock]::Create($fn.Extent.Text))
}

$failed = 0
function Check([string]$Name, [scriptblock]$Test) {
    try { & $Test; Write-Host "ok   $Name" }
    catch { $script:failed++; Write-Host "FAIL $Name — $($_.Exception.Message)" -ForegroundColor Red }
}
function Assert($Cond, [string]$Message) { if (-not $Cond) { throw $Message } }

$license = @'
{
    "Version":  1,
    "Product":  "O365HomePremRetail",
    "LicenseState":  "Licensed",
    "EntitlementStatus":  "Provisioned",
    "ReasonCode":  null,
    "NotAfter":  "2027-01-01T00:00:00Z"
}
'@
$device = '{ "Product": "DeviceOnly", "LicenseState": "Licensed" }'

Check '평소 출력: 라이선스 1개' {
    $r = ConvertFrom-VNextDiagOutput "Collecting...`r`nvNext licenses found: 1`r`n$license`r`nDevice licenses found: 1`r`n$device"
    Assert $r.Parsed '읽어야 함'
    Assert ($r.Licenses.Count -eq 1) "1개여야 함: $($r.Licenses.Count)"
    Assert ($r.Licenses[0].Product -eq 'O365HomePremRetail') 'Product'
}
Check '개수 표시가 없어도 읽음, 장치 라이선스 구역은 제외' {
    $r = ConvertFrom-VNextDiagOutput "vNext licenses found`n$license`n$license`nDevice licenses found`n$device"
    Assert $r.Parsed '읽어야 함'
    Assert ($r.Licenses.Count -eq 2) "2개여야 함: $($r.Licenses.Count)"
}
Check '중첩 객체·문자열 안 괄호도 하나로 읽음 (예전 정규식은 놓침)' {
    $nested = '{ "Product": "O365HomePremRetail", "LicenseState": "Licensed", "Extra": { "Note": "a } b {" } }'
    $r = ConvertFrom-VNextDiagOutput "vNext licenses found: 1`n$nested"
    Assert $r.Parsed "읽어야 함: $($r.Reason)"
    Assert ($r.Licenses[0].Extra.Note -eq 'a } b {') 'Extra.Note'
}
Check '라이선스 없음은 그대로 0개(판정 가능)' {
    $r = ConvertFrom-VNextDiagOutput "No vNext licenses found.`nDevice licenses found: 0"
    Assert $r.Parsed '읽어야 함'
    Assert ($r.Licenses.Count -eq 0) '0개여야 함'
}
Check '구역 제목이 바뀌면 판정 불가' {
    $r = ConvertFrom-VNextDiagOutput "Subscription licenses: 1`n$license"
    Assert (-not $r.Parsed) '판정 불가여야 함'
}
Check '표시된 개수와 읽은 개수가 다르면 판정 불가' {
    $r = ConvertFrom-VNextDiagOutput "vNext licenses found: 2`n$license"
    Assert (-not $r.Parsed) '판정 불가여야 함'
}
Check 'JSON이 깨져 있으면 판정 불가' {
    $r = ConvertFrom-VNextDiagOutput "vNext licenses found: 1`n{ Product: O365 }"
    Assert (-not $r.Parsed) '판정 불가여야 함'
}

# Invoke-Diagnose가 쓰는 환경 함수를 가짜로 바꿔 판정 결과만 본다
function Write-Section([string]$Title) { }
function Get-OfficeInstall { [pscustomobject]@{ Products = 'O365HomePremRetail'; SharedLicense = '0'; InstallPath = 'C:\x' } }
function Get-SignedInAccounts { ,@() }
function Find-VNextDiag([string]$InstallPath) { 'C:\x\vnextdiag.ps1' }

Check '출력을 읽지 못하면 진단 결과는 unknown(초기화를 권하지 않음)' {
    function script:Get-VNextLicenses([string]$DiagPath) { ConvertFrom-VNextDiagOutput 'Subscription licenses: 1' }
    $state = Invoke-Diagnose 6>$null | Select-Object -Last 1
    Assert ($state -eq 'unknown') "unknown이어야 함: $state"
}
Check '만료된 라이선스는 needs-reset' {
    $expired = '{ "Product": "O365HomePremRetail", "LicenseState": "Licensed", "EntitlementStatus": "Provisioned", "NotAfter": "2020-01-01T00:00:00Z" }'
    function script:Get-VNextLicenses([string]$DiagPath) { ConvertFrom-VNextDiagOutput "vNext licenses found: 1`n$expired" }
    $state = Invoke-Diagnose 6>$null | Select-Object -Last 1
    Assert ($state -eq 'needs-reset') "needs-reset이어야 함: $state"
}
Check '정상 라이선스는 ok' {
    function script:Get-VNextLicenses([string]$DiagPath) { ConvertFrom-VNextDiagOutput "vNext licenses found: 1`n$license" }
    $state = Invoke-Diagnose 6>$null | Select-Object -Last 1
    Assert ($state -eq 'ok') "ok이어야 함: $state"
}

if ($failed) { Write-Host "$failed개 실패" -ForegroundColor Red; exit 1 }
Write-Host '모두 통과'
