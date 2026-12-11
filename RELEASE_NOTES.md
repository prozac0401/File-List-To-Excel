# File List to Excel v1.2.3

- **중복 검사 범위 확인** — `Summary`에 검사 방식과 하위 폴더 포함 여부를 기록합니다. 여러 폴더를 검사하면 중복이 없거나 비어 있는 폴더도 선택한 경로에 포함됩니다. 선택 파일끼리 비교한 경우에는 파일 수를, ‘같은 파일 찾기’에서는 기준 파일과 검색 대상 폴더를 확인할 수 있습니다.
- **결과 파일 구분** — 자동 생성 파일명에 선택한 폴더나 파일 이름이 들어갑니다. 여러 항목을 선택하면 `Duplicates_계약자료 외 2개_…xlsx`처럼 표시됩니다. CLI에서 `--output`으로 지정한 이름은 그대로 사용합니다.
- **큰 파일의 검사 진행 확인** — 전체 SHA-256을 계산하는 동안 `4 GB 중 1.7 GB 읽음`처럼 실제 읽은 용량을 표시합니다. 파일 두 개를 동시에 읽을 때는 각 경로와 읽은 용량을 따로 보여줍니다.

Windows 11 x64용 사용자별 설치 파일을 내려받으세요. [설치 파일](https://github.com/prozac0401/File-List-To-Excel/releases/download/v1.2.3/FileListToExcel-1.2.3-win-x64.msi) · [SHA-256 체크섬](https://github.com/prozac0401/File-List-To-Excel/releases/download/v1.2.3/SHA256SUMS.txt)

Excel 연동을 사용 중이면 작업 중인 통합문서를 저장하고 Excel을 종료한 뒤 업데이트하세요. 배포 파일은 Authenticode 서명이 없어 Windows에서 게시자 경고가 표시될 수 있습니다. [설치·사용 안내](https://github.com/prozac0401/File-List-To-Excel/blob/v1.2.3/README.md)
