#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""월곡제 피크닉 좌석 예매 — 관리자 계정 난수표 생성 스크립트 (비공개)

  · 총 10개 계정
      - 총괄 관리자(master) 1명   : 모든 기능 + [④ 관리자 계정] 관리
      - 운영 관리자(admin)  3명   : 예매 오픈/마감 · 좌석 현황 관리 · 고유코드 관리
      - 조회·재발급 담당(staff) 6명 : 좌석 현황 조회 · 고유코드 발급/재발급/인쇄
  · 관리자 아이디 형식 : WG-XXXXXX  (혼동 문자 0 · O · 1 · I 제외, 6자리)
  · 비밀번호          : 영문 대소문자 + 숫자 섞인 10자리 (총괄은 12자리), 계정마다 다름
  · 결과물
      1) <out>/월곡제_관리자_계정_난수표.csv   → 구글 시트의 admins 시트에 그대로 붙여넣기
      2) <out>/월곡제_관리자_계정_난수표.html  → 인쇄해서 각자 나눠 주거나 화면으로 확인

  ⚠ 이 파일들은 절대 공개 GitHub 저장소·index.html·인터넷에 올리지 마세요.
     데모 모드의 체험용 계정(WG-DEMO1 등)과는 완전히 별개입니다.

사용 예:
    python3 generate_admins.py --out /workspace/downloads
    python3 generate_admins.py --out . --seed 20261224     # 같은 난수표를 다시 만들 때
"""
import argparse, csv, os, random, secrets, string

ID_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"          # 0 O 1 I 제외
PW_ALPHABET = "abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789"  # i l o 0 1 제외
DATE = "2026-12-24"

ACCOUNTS = (
    [("master", "총괄 관리자", 12)]
    + [("admin", f"운영 관리자 {i}", 10) for i in range(1, 4)]
    + [("staff", f"조회·재발급 담당 {i}", 10) for i in range(1, 7)]
)

ROLE_DESC = {
    "master": "총괄 관리자 — 모든 기능 + 관리자 계정 추가·비밀번호 재발급·사용 중지",
    "admin": "운영 관리자 — 예매 오픈/마감, 마감 시각, 홀드 시간, 좌석 확정 취소·강제 마감, 고유코드 관리",
    "staff": "조회·재발급 담당 — 좌석 현황 조회, 고유코드 확인·인쇄·재발급·CSV 내려받기 (예매 오픈/마감은 불가)",
}

def make_admin_id(used):
    while True:
        s = "WG-" + "".join(secrets.choice(ID_ALPHABET) for _ in range(6))
        if s not in used:
            used.add(s)
            return s

def make_password(rng, length, used):
    while True:
        chars = [rng.choice(PW_ALPHABET) for _ in range(length)]
        s = "".join(chars)
        ok_u = any(c in string.ascii_uppercase for c in s)
        ok_l = any(c in string.ascii_lowercase for c in s)
        ok_d = any(c in string.digits for c in s)
        if ok_u and ok_l and ok_d and s not in used:
            used.add(s)
            return s

def generate(seed=None):
    rng = random.Random(seed) if seed is not None else secrets.SystemRandom()
    used_ids, used_pws = set(), set()
    rows = []
    for role, label, pwlen in ACCOUNTS:
        rows.append({
            "adminId": make_admin_id(used_ids) if seed is None else _det_id(rng, used_ids),
            "password": make_password(rng, pwlen, used_pws),
            "role": role,
            "label": label,
            "active": "true",
            "updatedAt": DATE,
        })
    return rows

def _det_id(rng, used):
    while True:
        s = "WG-" + "".join(rng.choice(ID_ALPHABET) for _ in range(6))
        if s not in used:
            used.add(s)
            return s

HTML = """<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>월곡제 좌석 예매 — 관리자 계정 난수표 (비공개)</title>
<style>
*{box-sizing:border-box}
body{margin:0;background:#f1f4ef;color:#1c2825;font-family:"Pretendard","Apple SD Gothic Neo","Malgun Gothic","맑은 고딕",sans-serif}
.sheet{max-width:190mm;margin:16px auto;background:#fff;padding:14mm 13mm;box-shadow:0 4px 18px rgba(15,60,50,.15)}
.kicker{font-size:11px;font-weight:800;letter-spacing:.08em;color:#0F5C4D}
h1{font-size:22px;margin:4px 0 4px;letter-spacing:-.02em}
.sub{font-size:12.5px;color:#55625d;margin:0 0 14px;line-height:1.55}
.warn{background:#FBEAE8;border:1px solid #F0CFCB;color:#8e2f28;border-radius:10px;padding:10px 13px;font-size:12.5px;font-weight:700;line-height:1.55;margin-bottom:14px}
table{border-collapse:collapse;width:100%;font-size:12.5px}
th,td{border:1px solid #b9c6c0;padding:6px 8px;text-align:left;vertical-align:middle}
th{background:#E4F1EC;color:#0A4438;font-size:11.5px;font-weight:800;white-space:nowrap}
td.id,td.pw{font-family:"SFMono-Regular",Menlo,Consolas,monospace;font-weight:800;letter-spacing:.05em;white-space:nowrap;font-size:13.5px}
td.pw{letter-spacing:.1em;font-size:14.5px}
td.role{white-space:nowrap;font-weight:700}
.master td{background:#FFF9E6}
.badge{display:inline-block;font-size:10px;font-weight:800;border-radius:99px;padding:1px 7px;border:1px solid}
.b-master{background:#FBF0CF;border-color:#EAD79A;color:#7a5a12}
.b-admin{background:#E4F1EC;border-color:#B9DCCD;color:#0A4438}
.b-staff{background:#EEF0EC;border-color:#DDE2DA;color:#55625D}
h2{font-size:14.5px;margin:18px 0 6px;color:#0A4438}
ol,ul{margin:0;padding-left:20px;font-size:12.5px;line-height:1.7;color:#3d4b46}
code{font-family:"SFMono-Regular",Menlo,Consolas,monospace;background:#EEF1EB;border-radius:4px;padding:1px 5px;font-size:11.5px;font-weight:700}
.foot{margin-top:14px;font-size:11px;color:#7a8782;border-top:1px dashed #c9d2cc;padding-top:8px;line-height:1.55}
.toolbar{position:sticky;top:0;display:flex;justify-content:center;gap:8px;padding:10px;background:#0F5C4D}
.toolbar button{border:0;border-radius:9px;background:#F2E6BE;color:#0A4438;font-weight:800;font-size:13.5px;padding:9px 16px;cursor:pointer;font-family:inherit}
@media print{
  body{background:#fff}
  .toolbar{display:none !important}
  @page{size:A4;margin:0}
  .sheet{margin:0;box-shadow:none;max-width:none;padding:12mm 11mm}
}
</style></head><body>
<div class="toolbar"><button type="button" onclick="window.print()">인쇄하기 (Ctrl+P)</button></div>
<div class="sheet">
  <div class="kicker">월곡중학교 · 월곡제 피크닉 좌석 예매</div>
  <h1>관리자 계정 난수표 <span style="font-size:13px;color:#A23B33;font-weight:800">— 비공개 / 인쇄·보관용</span></h1>
  <p class="sub">총 10개 계정 · 발급일 __DATE__ · 아이디는 <b>WG-XXXXXX</b> 형식, 비밀번호는 영문 대소문자+숫자 난수입니다.</p>
  <div class="warn">⚠ 이 종이(또는 화면)를 학생에게 보여 주거나 인터넷(공개 저장소·메신저·갤러리)에 올리지 마세요.<br>계정을 받은 선생님은 첫 로그인 후 [운영 설정 → 내 비밀번호 변경]으로 비밀번호를 바꿔 두는 것을 권합니다.</div>
  <table>
    <thead><tr><th>#</th><th>역할</th><th>이름/메모</th><th>관리자 아이디</th><th>비밀번호</th></tr></thead>
    <tbody>
__ROWS__
    </tbody>
  </table>
  <h2>구글 시트에 넣는 방법 (처음 한 번)</h2>
  <ol>
    <li>함께 받은 <code>월곡제_관리자_계정_난수표.csv</code>를 메모장에서 열어 <b>전체 선택 → 복사</b>합니다.</li>
    <li>예매용 구글 스프레드시트에서 <b>admins</b> 시트를 열고, 2행 1칸(<code>A2</code>)을 눌러 <b>붙여넣기</b> 합니다. (첫 줄 헤더는 1행에 이미 있으므로 CSV의 헤더 줄은 빼고 붙여넣어도 됩니다.)</li>
    <li>시트 열: <code>adminId | password | role | label | active | updatedAt</code> — CSV 열과 같은 순서입니다.</li>
    <li>또는 Apps Script 편집기에서 <code>importAdminsFromDrive()</code> 함수를 실행해도 됩니다(드라이브에 CSV를 올려 둔 경우).</li>
  </ol>
  <h2>역할과 할 수 있는 일</h2>
  <ul>
    <li><span class="badge b-master">master</span> 총괄 관리자 — 모든 기능 + [④ 관리자 계정]에서 계정 추가·비밀번호 재발급·사용 중지</li>
    <li><span class="badge b-admin">admin</span> 운영 관리자 — 예매 오픈/마감, 자동 오픈·마감 시각, 예약대기(홀드) 시간, 좌석 확정 취소·강제 마감·신청 삭제, 고유코드 관리</li>
    <li><span class="badge b-staff">staff</span> 조회·재발급 담당 — 좌석 현황 조회, 고유코드 확인·인쇄·CSV 내려받기·재발급·CSV 가져오기 (예매 오픈/마감·좌석 조작은 불가)</li>
  </ul>
  <h2>잃어버렸을 때</h2>
  <ul>
    <li>본인 비밀번호를 잊었으면: 총괄 관리자가 [④ 관리자 계정]에서 <b>비밀번호 재발급</b> → 새 난수 비밀번호를 그 자리에서 한 번만 보여 줍니다.</li>
    <li>아이디를 잊었으면: 총괄 관리자가 [④ 관리자 계정] 목록에서 확인합니다.</li>
    <li>예매 화면의 <b>데모 체험용 계정</b>(<code>WG-DEMO1</code> 등)은 미리보기 전용이며 실제 운영 계정이 아닙니다.</li>
  </ul>
  <div class="foot">월곡중학교 · 월곡제 피크닉 좌석 예매 · 관리자 계정 난수표(비공개) · 생성 __DATE__ · 이 파일은 공개 GitHub 저장소나 index.html에 넣지 마세요.</div>
</div>
</body></html>
"""

def build_html(rows):
    trs = []
    for i, r in enumerate(rows, 1):
        badge = f'<span class="badge b-{r["role"]}">{r["role"]}</span>'
        cls_attr = ' class="master"' if r["role"] == "master" else ''
        trs.append(
            f'<tr{cls_attr}><td>{i}</td><td class="role">{badge}</td><td>{r["label"]}</td>'
            f'<td class="id">{r["adminId"]}</td><td class="pw">{r["password"]}</td></tr>'
        )
    return HTML.replace("__DATE__", DATE).replace("__ROWS__", "\n".join(trs))

def main():
    ap = argparse.ArgumentParser(description="월곡제 관리자 계정 난수표 생성 (비공개)")
    ap.add_argument("--out", default="downloads", help="결과 폴더 (기본: ./downloads)")
    ap.add_argument("--seed", type=int, default=None, help="고정 시드(재현용). 없으면 OS 난수 사용")
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)
    rows = generate(args.seed)

    ids = [r["adminId"] for r in rows]
    pws = [r["password"] for r in rows]
    assert len(rows) == 10 and len(set(ids)) == 10 and len(set(pws)) == 10
    for r in rows:
        assert r["adminId"].startswith("WG-") and len(r["adminId"]) == 9
        assert not any(ch in r["adminId"][3:] for ch in "0O1I")
        assert 10 <= len(r["password"]) <= 12
        assert any(c in string.ascii_uppercase for c in r["password"])
        assert any(c in string.ascii_lowercase for c in r["password"])
        assert any(c in string.digits for c in r["password"])
        assert not any(ch in r["password"] for ch in "0O1Ilo")

    csv_path = os.path.join(args.out, "월곡제_관리자_계정_난수표.csv")
    html_path = os.path.join(args.out, "월곡제_관리자_계정_난수표.html")
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["adminId", "password", "role", "label", "active", "updatedAt"])
        for r in rows:
            w.writerow([r["adminId"], r["password"], r["role"], r["label"], r["active"], r["updatedAt"]])
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(build_html(rows))

    print("완료: 관리자 계정 10개 (master 1 · admin 3 · staff 6) · 아이디/비밀번호 중복 0 · 혼동 문자 제외")
    print(f"  CSV : {csv_path}")
    print(f"  인쇄: {html_path}")

if __name__ == "__main__":
    main()
