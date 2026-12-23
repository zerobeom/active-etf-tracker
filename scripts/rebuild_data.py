"""직접 올린 snapshots/*.json을 사이트에 반영한다.

snapshots 폴더를 기준으로 dates.json(날짜 목록)·latest.json(최신 자료)을 다시 만들고,
필요하면 perf.json(벤치마크 수익률)도 다시 계산한다. 운용사 사이트 접속(크롤링)은 하지 않는다.
"""
import json
import sys
from datetime import datetime

from fetch_holdings import (DATA, ETFS, KST, build_perf, diff,
                            existing_dates, load_snapshot)


def read(p):
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def write(p, obj):
    p.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


def rebuild(etf):
    edir = DATA / etf["slug"]
    snap_dir = edir / "snapshots"
    dates = existing_dates(snap_dir)
    if not dates:
        print(f"[{etf['slug']}] 자료 없음 — 건너뜀")
        return
    last = dates[-1]
    prev_date = dates[-2] if len(dates) > 1 else None
    snap = json.loads((snap_dir / f"{last}.json").read_text(encoding="utf-8"))
    prev = load_snapshot(snap_dir, prev_date) if prev_date else None

    new = {**snap, "prev_date": prev_date, "changes": diff(snap["holdings"], prev)}
    old = read(edir / "latest.json") or {}
    if read(edir / "dates.json") != dates:
        write(edir / "dates.json", dates)
    if {k: v for k, v in old.items() if k != "updated_at"} != new:
        new["updated_at"] = datetime.now(KST).strftime("%Y-%m-%d %H:%M")
        write(edir / "latest.json", new)
    print(f"[{etf['slug']}] {old.get('date')} → {last} · 총 {len(dates)}일")

    if (read(edir / "perf.json") or {}).get("as_of", "") < last:
        try:
            build_perf(etf, last)
        except Exception as e:  # 수익률이 실패해도 구성종목은 반영한다
            print(f"  [perf] 실패(건너뜀): {e}")


def main():
    failed = []
    for etf in ETFS:
        try:
            rebuild(etf)
        except Exception as e:
            print(f"[{etf['slug']}] 실패: {e}")
            failed.append(etf["slug"])
    if failed:
        print(f"::warning::반영 실패: {', '.join(failed)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
