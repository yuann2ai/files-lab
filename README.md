# 파일정리 파이프라인

조사 → 중복 확인 → 미리보기 → 실행

## 창으로 쓰기

`sort-gui.cmd`를 더블클릭하세요. 폴더를 선택한 뒤 조사 → 중복 → 미리보기 → 실행 순서로 누릅니다. 실행 버튼은 미리보기가 성공해야 켜집니다. preview와 apply에는 organize 설치가 필요합니다.

액세스 거부 항목이 나오면 **관리자 권한으로 다시 열기** 버튼이 나타납니다. 새 창에는 `[관리자]`가 표시되고 미리보기부터 다시 해야 합니다. 사용 중인 파일이나 Windows 보안의 차단은 관리자 권한으로 해결되지 않을 수 있습니다.

보호된 폴더를 다룰 때는 `sort-gui-admin.cmd`를 더블클릭하면 처음부터 관리자 권한으로 열립니다. 켤 때마다 UAC 승인이 필요하고, 승인을 거절하면 창이 열리지 않습니다. 평소에는 `sort-gui.cmd`를 쓰세요.

## 소속 구분하기 (survey)

창의 **소속 단서** 버튼 또는 아래 명령을 씁니다. 파일은 옮기지 않습니다.

```powershell
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step survey -Root D:\내자료
```

`<Root>_logs\survey_*.csv`를 엑셀로 열어 `소속` 칸을 채우세요. 파일 수가 많은 폴더부터 나옵니다.

- 작성자, 회사는 docx, xlsx, pptx만 읽습니다. hwp, pdf, 옛 Office 형식과 본문은 읽지 않습니다.
- 결과에는 작성자 이름과 파일명이 들어 있으니 공유할 때 주의하세요.
- 다시 실행하면 새 파일이 생깁니다. 채워 둔 `소속` 값은 옮겨지지 않습니다.

## 명령어로 쓰기

**처음에는 반드시 복사해 둔 테스트 폴더로 실행하세요.**

```powershell
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step inventory  -Root D:\test_copy
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step duplicates -Root D:\test_copy
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step preview    -Root D:\test_copy
powershell -ExecutionPolicy Bypass -File .\sort.ps1 -Step apply      -Root D:\test_copy -Yes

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
| organize | preview, apply | 실행 불가 | `python -m pip install organize-tool` |
| ExifTool | inventory | 기본 속성만 수집 | https://exiftool.org |
| Czkawka CLI | duplicates | PowerShell 해시 비교 | https://github.com/qarmin/czkawka/releases |

설치 후 `exiftool`, `czkawka_cli`, `organize` 이름으로 PATH에서 실행돼야 합니다.

## 주의

- `apply`는 파일을 옮기고 `<Out>\journal_*.csv`에 이동 기록을 남깁니다. `undo`는 최근 기록부터 한 번에 하나씩 되돌립니다.
- `undo`는 덮어쓰지 않습니다. 옮긴 뒤 내용이 바뀐 파일은 건너뜁니다.
- 삭제하거나 내용을 바꾸는 규칙은 되돌릴 수 없습니다. 분류 후 생긴 빈 폴더는 남습니다.
- `apply` 중에 창을 강제 종료하면 이동 기록이 남지 않을 수 있습니다.
- `apply` 때 `-Out`을 지정했다면 `undo`에도 같은 값을 넣으세요.
- 중복 파일은 목록만 만들고 지우지 않습니다.
- 코드 프로젝트나 프로그램 폴더는 대상으로 지정하지 마세요.
