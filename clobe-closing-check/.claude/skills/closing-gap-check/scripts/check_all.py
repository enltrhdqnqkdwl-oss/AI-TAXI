"""(v4.4부터 쓰지 않음) check_ledger.py가 check_sector.py를 직접 부른다. 예전 명령을 위해 check_ledger.py로 넘겨 준다.

사용: python check_ledger.py 장부.xlsx 점검후보.json ... 과 같다.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import check_ledger as CL  # noqa: E402

if __name__ == "__main__":
    CL.main()
