# 파일정리 파이프라인

조사 → 중복 확인 → 미리보기 → 실행 → 빈 폴더 정리 (되돌리기 가능)

## 창으로 쓰기

`sort-gui.cmd`를 더블클릭하세요.

1. 폴더와 **분류 방식**을 선택합니다.
2. 조사 → 중복 → 미리보기 → 실행 순서로 누릅니다. 실행 버튼은 미리보기가 성공해야 켜집니다.
3. 오래 걸리면 진행 막대를 보고, 멈추려면 **중단**을 누릅니다. 이미 옮긴 파일은 **되돌리기**로 복구합니다.
4. 정리 후 남은 빈 폴더는 **빈 폴더** 버튼으로 지웁니다. 목록을 먼저 보여주고 확인을 받습니다.

| 분류 방식 | `-By` | 결과 위치 | 필요한 것 |
|---|---|---|---|
| 형식별 | `type` (기본값) | `형식\원래 폴더\파일` | organize 설치 |
| 소속별 | `domain` | `소속\원래 폴더\파일` | 소속을 채운 survey 표 |
| 소속별로 나눈 뒤 형식별 | `domain-type` | `소속\형식\원래 폴더\파일` | 소속을 채운 survey 표 |

모든 방식이 원래 폴더 구조를 유지합니다. 형식별에서 한 폴더에 합치려면 `rules.template.yaml`의 `{relative_path.parent}\`를 지우세요.

액세스 거부 항목이 나오면 **관리자 권한으로 다시 열기** 버튼이 나타납니다. 새 창에는 `[관리자]`가 표시되고 미리보기부터 다시 해야 합니다. 사용 중인 파일이나 Windows 보안의 차단은 관리자 권한으로 해결되지 않을 수 있습니다.

보호된 폴더를 다룰 때는 `sort-gui-admin.cmd`를 더블클릭하면 처음부터 관리자 권한으로 열립니다. 켤 때마다 UAC 승인이 필요하고, 승인을 거절하면 창이 열리지 않습니다. 평소에는 `sort-gui.cmd`를 쓰세요.

## 소속별로 정리하기

1. **소속 단서** 버튼(`-Step survey`)을 누릅니다. 파일은 옮기지 않습니다.
2. `<Root>_logs\survey_*.csv`를 엑셀로 열어 아는 폴더의 `소속` 칸을 채우고 **CSV 형식 그대로** 저장합니다.
3. 분류 방식을 소속별로 바꾸고 미리보기 → 실행을 누릅니다.

```powershell
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step survey  -Root D:\내자료
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step preview -Root D:\내자료 -By domain
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step apply   -Root D:\내자료 -By domain -Yes
```

소속 칸의 규칙입니다.

- **상위 폴더에 적으면 하위 폴더에도 적용됩니다.** 하위 폴더에 따로 적은 값이 우선합니다.
- 비워 둔 폴더와 `제외`라고 적은 폴더는 옮기지 않습니다. `제외`는 하위 폴더에도 적용됩니다.
- 최상위(`.\`)에 적은 소속은 최상위에 있는 파일에만 적용됩니다.
- 다시 survey 를 실행하면 채워 둔 `소속`과 `메모`를 이어받습니다. 가장 최근에 저장한 표를 쓰며, `-Survey`로 직접 지정할 수도 있습니다.

알아둘 점입니다.

- 작성자와 회사는 hwp, hwpx, pdf, doc, xls, ppt, docx, xlsx, pptx 에서 읽습니다. hwp 3.0 이하와 본문은 읽지 않고, 암호화된 pdf는 값이 비어 있을 수 있습니다.
- `.git`이 있는 폴더, 클라우드에만 있는 파일, 경로가 너무 긴 파일은 옮기지 않고 개수를 알려줍니다.
- 읽을 수 없거나 사용 중인 파일은 건너뛰고 나머지를 옮깁니다.
- 미리보기 이후 파일이나 표가 바뀌면 실행되지 않습니다. 미리보기를 다시 하세요.
- 결과에는 작성자 이름과 파일명이 들어 있으니 공유할 때 주의하세요.

## 명령어로 쓰기

**처음에는 반드시 복사해 둔 테스트 폴더로 실행하세요.**

```powershell
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step inventory  -Root D:\test_copy
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step duplicates -Root D:\test_copy
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step preview    -Root D:\test_copy
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step apply      -Root D:\test_copy -Yes

# 빈 폴더 정리: 먼저 미리보기, 확인 후 -Yes
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step clean      -Root D:\test_copy
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step clean      -Root D:\test_copy -Yes

# 되돌리기: 먼저 미리보기, 확인 후 -Yes
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step undo       -Root D:\test_copy
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step undo       -Root D:\test_copy -Yes
```

| 옵션 | 기본값 |
|---|---|
| `-Out` (결과, 로그) | `<Root>_logs` |
| `-Dest` (분류 위치) | `<Root>_sorted` |

## 도구 설치

| 도구 | 필요한 단계 | 없으면 | 설치 |
|---|---|---|---|
| organize | 형식별 preview, apply | 형식별 분류 불가 (소속별은 가능) | `python -m pip install organize-tool` |
| ExifTool | inventory | 기본 속성만 수집 | https://exiftool.org |
| Czkawka CLI | duplicates | PowerShell 해시 비교 | https://github.com/qarmin/czkawka/releases |

설치 후 `exiftool`, `czkawka_cli`, `organize` 이름으로 PATH에서 실행돼야 합니다.

## 주의

- `apply`는 파일을 옮기고 `<Out>\journal_*.csv`에 이동 기록을 남깁니다. `undo`는 최근 기록부터 한 번에 하나씩 되돌립니다.
- `undo`는 덮어쓰지 않습니다. 옮긴 뒤 내용이 바뀐 파일은 건너뜁니다.
- 삭제하거나 내용을 바꾸는 규칙은 되돌릴 수 없습니다.
- `clean`은 대상 폴더와 분류 위치(`-Dest`)에서 **원래부터 비어 있던 폴더도** 지웁니다. 코드 프로젝트(`.git`), 링크, 파일이 하나라도 있는 폴더는 남깁니다. `Thumbs.db`나 `desktop.ini`만 남은 폴더도 지우지 않고 개수만 알려줍니다.
- `clean`을 되돌리면 폴더는 다시 생기지만 만든 날짜와 권한 설정은 복구되지 않습니다. `clean` 뒤에 파일까지 되돌리려면 `undo`를 두 번 실행하세요.
- 형식별 `apply` 중에 강제 종료하면 이동 기록이 남지 않을 수 있습니다. 소속별은 파일마다 먼저 기록하므로 되돌릴 수 있습니다.
- 형식별 분류에서 organize 가 실행되는 동안에는 중단을 눌러도 그 작업이 끝난 뒤에 멈춥니다.
- `apply` 때 `-Out`을 지정했다면 `undo`에도 같은 값을 넣으세요.
- 중복 파일은 목록만 만들고 지우지 않습니다.
- 코드 프로젝트나 프로그램 폴더는 대상으로 지정하지 마세요.
