#!/usr/bin/env python3
"""부서별 결정대기*.md 7개를 docs/review-1st/결정대기_통합.md 하나로 모은다(원본은 그대로 둔다).

앞머리(확정한 것 · 다음에 정할 것)는 docs/review-1st/결정대기_통합_머리.md 에서 읽는다.
사용: .venv/bin/python -m scripts.review1.merge_decisions
"""
from pathlib import Path

R = Path("docs/review-1st")
SRCS = [("공통 · 재정부(FIN)", "결정대기.md"), ("감사규정(ADM-103)", "결정대기_ADM-103.md"),
        ("경조사부(CEL)", "결정대기_CEL.md"), ("교육부(EDU)", "결정대기_EDU.md"),
        ("시설관리부(FAC)", "결정대기_FAC.md"), ("새가족부(NEW)", "결정대기_NEW.md"),
        ("방송팀(BRD)", "결정대기_BRD.md")]
DONE = ("확정", "적용함", "반영 완료")


def main():
    secs, summary, total, tdone = [], [], 0, 0
    for name, f in SRCS:
        lines = (R / f).read_text().splitlines()
        i = next(k for k, l in enumerate(lines) if l.startswith("|"))
        tbl = [l for l in lines[i:] if l.startswith("|")]
        rest = [l for l in lines[i:] if not l.startswith("|") and l.strip() and not l.startswith("<!--")]
        n = len(tbl) - 2
        done = sum(1 for l in tbl[2:] if any(k in l for k in DONE))
        total += n; tdone += done
        summary.append(f"| {name} | {n} | {done} | {n - done} | `{f}` |")
        secs.append(f"## {name} — {n}건\n\n원본: `{f}`\n\n" + "\n".join(tbl) + ("\n\n" + "\n".join(rest) if rest else ""))
    head = (R / "결정대기_통합_머리.md").read_text().rstrip() + "\n\n## 부서별 건수\n\n| 구분 | 전체 | 이미 반영 | 남은 결정 | 원본 |\n|---|---|---|---|---|\n"
    head += "\n".join(summary) + f"\n| **합계** | **{total}** | **{tdone}** | **{total - tdone}** | |\n\n"
    (R / "결정대기_통합.md").write_text(head + "\n\n".join(secs) + "\n")
    print(f"통합 {total}건 · 이미 반영 {tdone}건")


if __name__ == "__main__":
    main()
