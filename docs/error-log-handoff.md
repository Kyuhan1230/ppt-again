# 오류 로그와 Windows 자원 감시

## 로그 위치와 보관

분석과 변환의 성공·실패는 프로젝트의 `.local/logs/conversions-YYYY-MM-DD.log`에 기록합니다. 변환과 서버 시작 중 발생한 오류는 `.local/logs/errors-YYYY-MM-DD.log`에도 별도로 기록합니다. 파일 형식은 UTF-8 JSON Lines이며 이름의 날짜는 UTC 기준입니다. 이 디렉터리는 Git에서 제외합니다.

각 로그 파일의 크기는 최대 1MiB입니다. 크기를 넘기면 같은 날짜의 이전 파일 하나를 `.1.log`로 보관합니다. 새 기록을 쓸 때 최근 7일 범위 밖의 로그를 정리합니다. 로그 쓰기 순서와 파일 회전은 단일 앱 프로세스를 기준으로 보장하며, 여러 프로세스 간 조정은 지원하지 않습니다.

로그에는 작업·요청 ID, 처리 단계, 오류 코드, 허용된 프로젝트 소스 위치, 장표 번호와 처리 시간·메모리 측정값을 기록할 수 있습니다. 문서 내용, 이미지, 원본 파일명, 절대 경로, 토큰과 원본 오류 메시지는 기록하지 않습니다. 진단 설명에는 정해진 안내 문구를 사용합니다.

화면에서 **변환 기록 내려받기**를 누르면 현재 파일의 분석·변환 결과와 안내를 읽기 쉬운 텍스트로 저장할 수 있습니다. 이 파일에는 사용자가 선택한 파일 이름이 포함되지만 문서 본문과 차트 값은 포함되지 않습니다. 같은 파일의 설정을 바꿔 다시 분석하면 기록이 이어지며, 새 파일을 선택하면 이전 기록은 초기화됩니다. 자동 기록과 연결할 때는 텍스트의 작업 번호와 자동 기록의 `jobId`를 비교합니다. 화면에서 받은 기록은 사용자가 보관 기간을 직접 정합니다.

명령줄에서는 변환이 끝나면 자동 기록의 작업 번호를 표시합니다. `--json` 출력의 `logId`와 `logSaved`로 번호와 저장 성공 여부를 확인할 수 있습니다. 자동 기록을 쓸 수 없어도 변환 자체는 계속되며, 이 경우 `logSaved`가 `false`입니다.

변환 자동 기록의 `outcome`은 분석 완료·생성·실패·취소를, `phase`는 분석·변환·저장·차트 수정을 구분합니다. `diagnosticSummary`에는 원인별 건수와 장표 번호를 묶어 기록합니다. 개별 진단은 오류부터 최대 200건을 기록하고 나머지 수는 `omittedDiagnosticCount`로 표시합니다. 화면에서 내려받는 기록에는 해당 작업의 진단을 담습니다.

## 로그 확인

오류를 재현한 뒤 최신 파일을 확인합니다.

```powershell
$latestErrorLog = Get-ChildItem -LiteralPath '.local/logs' -Filter 'errors-*.log' -ErrorAction SilentlyContinue |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1

if ($null -ne $latestErrorLog) {
    Get-Content -LiteralPath $latestErrorLog.FullName -Encoding UTF8 -Tail 20
}
```

`jobId`, `requestId`, `time`으로 같은 작업을 연결하고 `operation`으로 실패 단계를 구분합니다. `error`와 `error.cause`에는 허용된 오류 코드와 종료 정보가, `resourceUsage`에는 측정 횟수, 최대 메모리와 처리 시간이 포함될 수 있습니다.

CLI 실패는 `cliExitCode`로 기록합니다. `inspect` 중 실패하면 작업 이름은 `inspect-html`입니다. Windows CI의 실패 요약에서 HTTP 응답이 없는 CLI 실패도 확인할 수 있습니다. 요약에는 허용된 오류 코드와 저장소 안의 호출 위치만 남기며 원본 문구, 파일 경로와 오류 메시지는 공개하지 않습니다.

## Windows 프로세스 감시

Windows에서는 프로세스 ID, 부모 ID, 메모리 사용량과 생성 시각을 조회합니다. 시작 전과 종료 확인에는 5초, 실행 중 감시에는 8초의 조회 제한을 적용합니다. 시작 전 조회가 시간 초과되면 한 번 재시도합니다. 실행 중에는 조회를 다시 시도하지 않으며, 제한을 넘기거나 소유권을 확인하지 못하면 작업을 중단하고 확인된 하위 프로세스를 정리합니다. 이 메모리 제한은 조회 시점의 사용량을 기준으로 합니다.

작업자가 결과를 보낸 뒤 정상 종료한 경우, 종료 중 발생한 감시 시간 초과에 한해 프로세스를 다시 조회합니다. 관련 프로세스가 모두 종료됐다고 확인한 경우에만 결과를 반환합니다. 확인에 실패하거나 프로세스가 남아 있으면 오류를 반환하고 정리를 시도합니다.

감시 실패 기록에서는 `error.observerPhase`와 `error.cause.code`를 확인합니다.

| 값 | 의미 |
| --- | --- |
| `initial` | 작업자에게 입력을 보내기 전 조회 |
| `active` | 작업자 종료 전 조회 실패 |
| `closing` | 작업자 종료 중 진행하던 조회 실패 |
| `OBSERVER_ACCESS_DENIED` | 프로세스 조회 권한 거부 |
| `OBSERVER_TIMEOUT` | 프로세스 조회 시간 초과 |
| `OBSERVER_IDENTITY_UNAVAILABLE` | 초기 조회에서 작업자의 생성 시각을 확인하지 못함 |
| `OBSERVER_QUERY_FAILED` | 조회 결과 또는 메모리 값이 유효하지 않음 |

## 확인과 테스트

필요하면 실패한 Windows 환경에서 다음 명령으로 CIM 조회 권한과 실행 시간을 확인합니다. 프로세스의 명령행과 경로는 출력하지 않습니다.

```powershell
Get-CimInstance Win32_Process -Property ProcessId,ParentProcessId,WorkingSetSize,CreationDate -ErrorAction Stop |
    Measure-Object |
    Select-Object -ExpandProperty Count

Measure-Command {
    Get-CimInstance Win32_Process -Property ProcessId,ParentProcessId,WorkingSetSize,CreationDate -ErrorAction Stop |
        Measure-Object | Out-Null
} | Select-Object TotalMilliseconds
```

로그·감시 검사와 PPTX 가져오기 회귀 검사는 가상 자료로 실행합니다.

```powershell
node --test --test-concurrency=1 tests/error-log.test.mjs tests/observer-retry.test.mjs
node --test --test-concurrency=1 --test-name-pattern='PPT input downloads current content' tests/server.test.mjs
```

전체 검사는 `node --test --test-concurrency=1 tests/*.test.mjs`로 실행합니다.
