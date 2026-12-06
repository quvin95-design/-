from collections import defaultdict
from datetime import datetime
from pathlib import Path
import openpyxl

FILE_PATH = Path("재고관리_연중.xlsx")


def init_workbook(path: Path):
    """초기 엑셀 템플릿 생성"""
    wb = openpyxl.Workbook()

    # 1. 품목마스터 시트 (사용자가 이름/사이즈/안전재고 직접 편집)
    ws_master = wb.active
    ws_master.title = "품목마스터"
    ws_master.append([
        "품목코드", "업체명", "제품명", "세부제품명", "사이즈", "기초재고", "안전재고", "사용여부(Y/N)"
    ])
    ws_master.append(["ITM-001", "대한물산", "일회용장갑", "니트릴 검진용", "M", 100, 30, "Y"])
    ws_master.append(["ITM-002", "대한물산", "일회용장갑", "니트릴 검진용", "L", 120, 30, "Y"])
    ws_master.append(["ITM-003", "서울메디", "거즈패드", "멸균 4x4", "Free", 200, 50, "Y"])

    # 2. 입출고내역 시트 (연중 연속 입력)
    ws_tx = wb.create_sheet("입출고내역")
    ws_tx.append(["일자(YYYY-MM-DD)", "구분(입고/출고/조정)", "품목코드", "수량", "비고"])
    ws_tx.append(["2026-01-05", "입고", "ITM-001", 50, "1월 정기입고"])
    ws_tx.append(["2026-01-12", "출고", "ITM-001", 40, "1월 사용"])
    ws_tx.append(["2026-02-03", "출고", "ITM-002", 35, "2월 사용"])

    # 3. 연중현황 시트 (자동 집계 결과)
    ws_summary = wb.create_sheet("연중현황")
    ws_summary.append([
        "품목코드", "업체명", "제품명", "세부제품명", "사이즈",
        "기초재고", "누적입고", "누적출고", "조정합계", "현재고", "안전재고", "재고상태", "최종갱신일시"
    ])

    wb.save(path)
    print(f"템플릿 생성 완료: {path.resolve()}")


def refresh_summary(path: Path):
    """품목마스터의 최신 명칭과 입출고내역을 합산해 연중현황 갱신"""
    if not path.exists():
        init_workbook(path)

    wb = openpyxl.load_workbook(path)
    ws_master = wb["품목마스터"]
    ws_tx = wb["입출고내역"]

    master_items = {}
    for row in ws_master.iter_rows(min_row=2, values_only=True):
        code, vendor, prod, detail, size, base_qty, safe_qty, active = row[:8]
        if not code:
            continue
        code = str(code).strip()
        if str(active or "Y").strip().upper() == "N":
            continue
        master_items[code] = {
            "vendor": str(vendor or "").strip(),
            "prod": str(prod or "").strip(),
            "detail": str(detail or "").strip(),
            "size": str(size or "").strip(),
            "base": int(base_qty or 0),
            "safe": int(safe_qty or 0),
            "in_qty": 0,
            "out_qty": 0,
            "adj_qty": 0,
        }

    for row in ws_tx.iter_rows(min_row=2, values_only=True):
        _, tx_type, code, qty, _ = row[:5]
        if not code or code not in master_items:
            continue
        code = str(code).strip()
        tx_type = str(tx_type or "").strip()
        qty_val = int(qty or 0)

        if tx_type == "입고":
            master_items[code]["in_qty"] += qty_val
        elif tx_type == "출고":
            master_items[code]["out_qty"] += qty_val
        elif tx_type == "조정":
            master_items[code]["adj_qty"] += qty_val

    # 기존 연중현황 시트 초기화 후 재작성
    if "연중현황" in wb.sheetnames:
        del wb["연중현황"]
    ws_sum = wb.create_sheet("연중현황")
    ws_sum.append([
        "품목코드", "업체명", "제품명", "세부제품명", "사이즈",
        "기초재고", "누적입고", "누적출고", "조정합계", "현재고", "안전재고", "재고상태", "최종갱신일시"
    ])

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for code, info in master_items.items():
        current_stock = info["base"] + info["in_qty"] - info["out_qty"] + info["adj_qty"]
        status = "부족(발주필요)" if current_stock <= info["safe"] else "정상"
        ws_sum.append([
            code,
            info["vendor"],
            info["prod"],
            info["detail"],
            info["size"],
            info["base"],
            info["in_qty"],
            info["out_qty"],
            info["adj_qty"],
            current_stock,
            info["safe"],
            status,
            now_str,
        ])

    wb.save(path)
    print("연중현황 갱신 완료!")


if __name__ == "__main__":
    refresh_summary(FILE_PATH)