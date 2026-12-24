#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""월곡제 피크닉 좌석 예매 — 학생 고유코드 532명 생성 스크립트

  · 대상: 1학년 1~6반 · 2학년 1~6반 · 3학년 1~7반 (19개 반) × 1~28번 = 532명
  · 학번 형식: 학년(1) + 반(1자리) + 번호(2자리)  예) 1101 = 1학년 1반 01번, 3728 = 3학년 7반 28번
  · 고유코드: 영문 대문자 + 숫자 6자리, 혼동 문자 0 · O · 1 · I 제외, 532명 모두 다름
  · 결과물
      1) <out>/월곡제_학번별_고유코드_532명.csv     (시트에 붙여넣거나 [CSV 가져오기]에 붙여넣기)
      2) <out>/월곡제_고유코드_반별배부표.html     (A4 절취선 배부표 19장 — 브라우저에서 열어 인쇄)

  ⚠ 이 파일들은 선생님만 보관하세요. 공개 GitHub 저장소·인터넷에 올리지 마세요.

사용 예:
    python3 generate_codes.py --out /workspace/downloads
    python3 generate_codes.py --out . --seed 20261224      # 같은 코드를 다시 만들고 싶을 때
"""
import argparse, csv, os, random, secrets, sys

ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"   # 0 O 1 I 제외 (32자)
CODE_LEN = 6

def class_list():
    out = []
    for g in (1, 2, 3):
        last = 7 if g == 3 else 6
        for c in range(1, last + 1):
            out.append((g, c))
    return out

def students():
    out = []
    for g, c in class_list():
        for n in range(1, 29):
            sid = f"{g}{c}{n:02d}"
            out.append({"studentId": sid, "grade": g, "cls": c, "num": n})
    return out

def make_codes(students, rng):
    used = set()
    for s in students:
        while True:
            code = "".join(rng.choice(ALPHABET) for _ in range(CODE_LEN))
            if code not in used:
                break
        used.add(code)
        s["code"] = code
    return students

def write_csv(path, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["학번", "학년", "반", "번호", "고유코드"])
        for s in rows:
            w.writerow([s["studentId"], s["grade"], s["cls"], s["num"], s["code"]])

PRINT_CSS = """
*{box-sizing:border-box}
body{margin:0;background:#eef1ec;color:#1c2825;font-family:"Pretendard","Apple SD Gothic Neo","Malgun Gothic","맑은 고딕",sans-serif}
.toolbar{position:sticky;top:0;z-index:10;display:flex;justify-content:space-between;align-items:center;gap:12px;padding:12px 20px;background:#0F5C4D;color:#fff;flex-wrap:wrap}
.toolbar b{font-size:16px;letter-spacing:-.01em}
.toolbar span{display:block;font-size:12px;opacity:.85;margin-top:2px}
.toolbar button{border:0;border-radius:10px;background:#F2E6BE;color:#0A4438;font-weight:800;font-size:14px;padding:10px 18px;cursor:pointer;font-family:inherit}
.tips{max-width:210mm;margin:14px auto;background:#fff;border:1px solid #d6ddd5;border-left:5px solid #0F5C4D;border-radius:10px;padding:12px 16px;font-size:12.5px;line-height:1.6;color:#3d4b46}
.tips b{color:#0A4438}
.pr-page{width:210mm;min-height:297mm;margin:14px auto;padding:9mm;background:#fff;box-shadow:0 4px 18px rgba(15,60,50,.15)}
.pr-head{display:flex;justify-content:space-between;align-items:flex-end;border-bottom:1.6pt solid #0F5C4D;padding-bottom:2mm;margin-bottom:2.4mm}
.pr-title{font-size:12pt;font-weight:800;letter-spacing:-.01em}
.pr-sub{font-size:10pt;font-weight:700;color:#0F5C4D;margin-top:.6mm}
.pr-note{font-size:7.6pt;color:#5c6864;text-align:right;line-height:1.4}
.pr-grid{display:grid;grid-template-columns:1fr 1fr;gap:1.2mm}
.pr-card{height:16.2mm;display:flex;align-items:center;justify-content:space-between;border:1px dashed #9fb0a9;border-radius:2mm;padding:0 4mm;overflow:hidden;break-inside:avoid}
.pr-id{display:flex;flex-direction:column;line-height:1.25}
.pr-id .cls{font-size:7.8pt;color:#5c6864;font-weight:700;font-family:inherit}
.pr-id .num{font-size:10.5pt;font-weight:800}
.pr-id .sid{font-size:7.8pt;color:#5c6864;font-weight:700;letter-spacing:.06em;font-family:"SFMono-Regular",Menlo,Consolas,monospace}
.pr-code{font-size:17pt;font-weight:800;letter-spacing:.14em;font-family:"SFMono-Regular",Menlo,Consolas,monospace;white-space:nowrap}
.pr-foot{margin-top:1.8mm;font-size:7.2pt;color:#7a8782}
@media print{
  body{background:#fff}
  .toolbar,.tips{display:none !important}
  @page{size:A4;margin:9mm}
  .pr-page{width:auto;min-height:0;margin:0;padding:0;box-shadow:none;page-break-after:always;break-after:page}
  .pr-page:last-child{page-break-after:auto;break-after:auto}
}
"""

def build_print_html(students, generated_at):
    groups = {}
    for s in students:
        groups.setdefault((s["grade"], s["cls"]), []).append(s)
    pages = []
    for (g, c), arr in groups.items():
        arr = sorted(arr, key=lambda s: s["num"])
        cards = []
        for s in arr:
            cards.append(
                '<div class="pr-card"><div class="pr-id">'
                f'<span class="cls">{g}학년 {c}반</span><span class="num">{s["num"]:02d}번</span>'
                f'<span class="sid">학번 {s["studentId"]}</span></div>'
                f'<div class="pr-code">{s["code"]}</div></div>'
            )
        pages.append(
            '<div class="pr-page">'
            '<div class="pr-head"><div><div class="pr-title">월곡제 피크닉 좌석 예매 — 고유코드 배부표</div>'
            f'<div class="pr-sub">{g}학년 {c}반 · {len(arr)}명</div></div>'
            '<div class="pr-note">학생에게 한 줄씩 잘라 나눠 주세요.<br>학번과 고유코드만 있으면 로그인할 수 있습니다.<br>코드를 다른 사람에게 알려 주지 마세요.</div></div>'
            f'<div class="pr-grid">{"".join(cards)}</div>'
            '<div class="pr-foot">월곡중학교 · 월곡제 피크닉 좌석 예매 · 이 종이는 학생 본인에게만 나누어 주세요.</div>'
            '</div>'
        )
    html = (
        '<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width, initial-scale=1">'
        '<title>월곡제 고유코드 반별 배부표 (532명)</title>'
        f'<style>{PRINT_CSS}</style></head><body>'
        '<div class="toolbar"><div><b>월곡제 피크닉 좌석 예매 — 고유코드 배부표</b>'
        f'<span>19개 반 · 532명 · 생성 {generated_at} · A4 19장(반마다 1장)</span></div>'
        '<button type="button" onclick="window.print()">인쇄하기 (또는 Ctrl+P)</button></div>'
        '<div class="tips"><b>사용 전 꼭 읽어 주세요.</b> ① 이 파일과 CSV에는 학생 이름이 없지만, 코드를 아는 사람은 그 학번으로 로그인할 수 있습니다. '
        '<b>학생에게만 나눠 주고 인터넷(공개 저장소·메신저·갤러리)에는 올리지 마세요.</b> '
        '② 인쇄 창에서 용지 <b>A4</b> · 배율 <b>100%</b>(기본) · 머리글/바닥글 끄기를 권합니다. '
        '③ 반별로 1장씩 인쇄해 절취선을 따라 잘라 학생에게 한 줄씩 나눠 주세요. '
        '④ 코드가 유출되면 관리자 화면 [① 고유코드 관리]에서 그 학생만 [재발급]하세요(기존 코드 즉시 무효).'
        f'</div>{"".join(pages)}</body></html>'
    )
    return html

def main():
    ap = argparse.ArgumentParser(description="월곡제 학생 고유코드 532명 생성")
    ap.add_argument("--out", default="downloads", help="결과 폴더 (기본: ./downloads)")
    ap.add_argument("--seed", type=int, default=None, help="고정 시드(재현용). 없으면 OS 난수 사용")
    args = ap.parse_args()

    os.makedirs(args.out, exist_ok=True)
    rng = random.Random(args.seed) if args.seed is not None else secrets.SystemRandom()
    st = make_codes(students(), rng)

    # 검증
    codes = [s["code"] for s in st]
    assert len(st) == 532, len(st)
    assert len(set(codes)) == 532, "중복 코드!"
    assert all(len(c) == 6 for c in codes)
    assert all(set(c) <= set(ALPHABET) for c in codes), "허용되지 않은 문자!"
    assert not any(ch in c for c in codes for ch in "0O1I"), "혼동 문자 포함!"
    assert [s["studentId"] for s in st][0] == "1101" and [s["studentId"] for s in st][-1] == "3728"
    classes = {}
    for s in st:
        classes[(s["grade"], s["cls"])] = classes.get((s["grade"], s["cls"]), 0) + 1
    assert len(classes) == 19 and all(v == 28 for v in classes.values())

    csv_path = os.path.join(args.out, "월곡제_학번별_고유코드_532명.csv")
    html_path = os.path.join(args.out, "월곡제_고유코드_반별배부표.html")
    write_csv(csv_path, st)
    from datetime import datetime
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(build_print_html(st, generated_at))

    print(f"완료: 532명 · 19개 반(반당 28명) · 코드 중복 0 · 혼동 문자(0,O,1,I) 0")
    print(f"  CSV : {csv_path}")
    print(f"  인쇄: {html_path}")
    print(f"  예시: 1101 → {st[0]['code']} / 3728 → {st[-1]['code']}")

if __name__ == "__main__":
    main()
