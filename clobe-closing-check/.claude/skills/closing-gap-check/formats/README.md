# formats/ — 기업별 장부 형식 파일

처음 보는 장부는 `scripts/inspect_ledger.py`가 연결표 초안(`형식초안.json`)을 만들고, 사용자가 확인한 결과를 여기에 `<거래처>.json`으로 저장한다.
점검할 때 `check_ledger.py --format formats/<거래처>.json`으로 넘기면 config.json의 시트·열 이름을 덮어쓴다(코드 수정 없음).

형식 파일에 들어가는 키: `sheets`, `journal_columns`, `balance_columns`, `header_rows`, (선택) `company_keys`.
