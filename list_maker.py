"""회원목록·결제내역 엑셀로 스티비(Stibee) 메일 발송 명단을 만드는 프로그램.

인터넷 연결 없이 이 컴퓨터 안에서만 동작한다. 결과 파일은 고른 엑셀과 같은 폴더에 저장된다.
1단계 발송 후보 만들기: 유료 고객(사내 계정 제외) 명단 + '제외' 체크 칸
2단계 스티비 파일 만들기: 후보 명단에서 '제외'에 O 표시한 사람을 빼고 스티비 주소록 규격으로 저장
"""
import json
import os
import re
import subprocess
import sys
from datetime import date
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.cell.rich_text import CellRichText
    from openpyxl.styles import Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:
    # 창 없이 실행(pythonw)하면 오류가 안 보이므로 안내 창을 띄운다
    import tkinter as _tk
    from tkinter import messagebox as _mb
    _tk.Tk().withdraw()
    _mb.showerror("openpyxl이 없습니다", "터미널에서 아래 명령을 실행한 뒤 다시 열어 주세요.\n\npip install -r requirements.txt")
    sys.exit(1)

# 사내 계정 목록은 저장소에 올리지 않는 settings.json에 둔다 (settings.example.json 참고)
SETTINGS_PATH = Path(__file__).with_name("settings.json")

MEMBER_COLS = ["아이디", "닉네임", "휴대전화번호", "뉴스레터 수신여부", "가입유형", "내부 관리자 여부",
               "유료회원 여부", "최초 유료결제일", "최근 유료결제일시", "유료결제 건수",
               "누적 유료결제 금액", "유료 구독여부"]
PAYMENT_COLS = ["회원ID", "상품명", "결제상태", "구매자 이메일", "사이트"]

CANDIDATE_HEADER = ["제외", "아이디", "닉네임", "메일 주소(아이디·결제 이메일)", "휴대전화번호", "가입유형",
                    "최초 유료결제일", "최근 유료결제일시", "유료결제 건수", "누적 유료결제 금액",
                    "유료 구독여부", "뉴스레터 수신", "결제 사이트", "결제 상품"]
CANDIDATE_WIDTHS = [7, 28, 16, 40, 16, 10, 20, 20, 12, 16, 12, 12, 30, 60]
MAIL_COL = "메일 주소(아이디·결제 이메일)"

STIBEE_HEADER = ["이메일주소", "이름", "광고성 정보 수신동의"]
STIBEE_WIDTHS = [32, 20, 18]


def load_settings():
    """(사내 도메인 목록, 사내 아이디 목록, settings.json 존재 여부)를 돌려준다."""
    if not SETTINGS_PATH.exists():
        return [], [], False
    try:
        data = json.loads(SETTINGS_PATH.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise ValueError(f"settings.json 형식이 잘못됐습니다 ({e.lineno}번째 줄).")
    if not isinstance(data, dict):
        raise ValueError("settings.json은 { } 로 감싼 형식이어야 합니다. settings.example.json을 참고해 주세요.")

    def clean(key):
        values = data.get(key, [])
        if not isinstance(values, list):
            raise ValueError(f"settings.json의 {key}는 [ ] 목록이어야 합니다.")
        return [str(v).strip().lower().lstrip("@") for v in values if str(v).strip()]

    return clean("internal_domains"), clean("internal_ids"), True


def read_sheet(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        ws.reset_dimensions()  # 파일에 적힌 시트 범위가 틀려도 끝까지 읽는다
        rows = ws.iter_rows(values_only=True)
        first = next(rows, None)
        if first is None:
            raise ValueError("빈 엑셀입니다.")
        header = [str(h).strip() if h is not None else "" for h in first]
        data = []
        for r in rows:
            if any(v is not None for v in r):
                r = tuple(r) + (None,) * (len(header) - len(r))
                data.append(dict(zip(header, r)))
    finally:
        wb.close()
    return header, data


def text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def is_internal(member_id, emails, domains, ids):
    targets = [member_id.lower()] + [e.lower() for e in emails]
    if member_id.lower() in ids:
        return True
    return any(t.endswith("@" + d) or t.endswith("." + d) for t in targets for d in domains)


def amount(v):
    if isinstance(v, (int, float)):
        return v
    try:
        return float(re.sub(r"[^\d.\-]", "", text(v)) or 0)
    except ValueError:
        return 0


def as_text_cells(ws):
    """'='로 시작하는 닉네임·상품명이 엑셀 수식으로 실행되지 않게 글자로 고정한다."""
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = CellRichText(cell.value)


def unique(items):
    seen = []
    for i in items:
        if i and i not in seen:
            seen.append(i)
    return seen


def free_path(out_dir, stem):
    """같은 이름의 파일이 있으면 _2, _3을 붙여 덮어쓰지 않는다."""
    path = Path(out_dir) / f"{stem}.xlsx"
    n = 2
    while path.exists():
        path = Path(out_dir) / f"{stem}_{n}.xlsx"
        n += 1
    return str(path)


def style_sheet(ws, widths):
    thin = Side(style="thin", color="BBBBBB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="EEEEEE")
    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def check_input(path, kind):
    """고른 파일이 회원목록·결제내역 중 맞는 쪽인지 제목 줄로 확인한다."""
    header, data = read_sheet(path)
    key, cols, label = (("유료회원 여부", MEMBER_COLS, "회원목록") if kind == "member"
                        else ("결제상태", PAYMENT_COLS, "결제내역"))
    if key not in header:
        raise ValueError(f"{label} 엑셀이 아닙니다.")
    missing = [c for c in cols if c not in header]
    if missing:
        raise ValueError(f"없는 칸: {', '.join(missing)}")
    return data


def check_candidate(path):
    header, data = read_sheet(path)
    if "제외" not in header or MAIL_COL not in header:
        raise ValueError("1단계에서 만든 발송 후보 파일이 아닙니다.")
    return data


def build_candidates(member_path, payment_path, out_dir):
    members = check_input(member_path, "member")
    payments = check_input(payment_path, "payment")
    domains, ids, has_settings = load_settings()

    paid = {}
    for p in payments:
        if text(p["결제상태"]) != "완료":
            continue
        paid.setdefault(text(p["회원ID"]), []).append(p)

    rows, internal = [], 0
    for m in members:
        if text(m["유료회원 여부"]) != "O":
            continue
        mid = text(m["아이디"])
        pays = paid.get(mid, [])
        buyer_emails = unique(text(p["구매자 이메일"]) for p in pays)
        if text(m["내부 관리자 여부"]) == "O" or is_internal(mid, buyer_emails, domains, ids):
            internal += 1
            continue
        emails = unique(([mid] if "@" in mid else []) + buyer_emails)
        rows.append([
            "", mid, text(m["닉네임"]), ", ".join(emails), text(m["휴대전화번호"]), text(m["가입유형"]),
            text(m["최초 유료결제일"]), text(m["최근 유료결제일시"]), text(m["유료결제 건수"]),
            text(m["누적 유료결제 금액"]), text(m["유료 구독여부"]),
            "Y" if text(m["뉴스레터 수신여부"]).upper() in ("1", "Y", "O", "TRUE") else "N",
            ", ".join(unique(text(p["사이트"]) for p in pays)),
            " / ".join(unique(text(p["상품명"]) for p in pays)),
        ])
    rows.sort(key=lambda r: amount(r[9]), reverse=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "발송 후보"
    ws.append(CANDIDATE_HEADER)
    for r in rows:
        ws.append(r)
    if rows:
        dv = DataValidation(type="list", formula1='"O"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"A2:A{len(rows) + 1}")
    as_text_cells(ws)
    style_sheet(ws, CANDIDATE_WIDTHS)

    out = free_path(out_dir, f"유료고객_발송후보_{date.today():%Y%m%d}")
    wb.save(out)
    no_mail = sum(1 for r in rows if not r[3])
    return out, len(rows), internal, no_mail, has_settings


def stibee_name(nickname):
    return re.sub(r"\s*\(.*?\)\s*", " ", nickname).strip()


def build_stibee(path, out_dir):
    data = check_candidate(path)

    rows, seen = [], set()
    excluded = no_mail = duplicated = 0
    for r in data:
        if text(r["제외"]).upper() == "O":
            excluded += 1
            continue
        mails = [e.strip() for e in text(r[MAIL_COL]).split(",") if e.strip()]
        if not mails:
            no_mail += 1
            continue
        if mails[0].lower() in seen:
            duplicated += 1
            continue
        seen.add(mails[0].lower())
        rows.append([mails[0], stibee_name(text(r.get("닉네임"))), "Y"])

    wb = Workbook()
    ws = wb.active
    ws.title = "스티비 주소록"
    ws.append(STIBEE_HEADER)
    for r in rows:
        ws.append(r)
    as_text_cells(ws)
    style_sheet(ws, STIBEE_WIDTHS)

    out = free_path(out_dir, f"스티비주소록_{len(rows)}명_{date.today():%Y%m%d}")
    wb.save(out)
    return out, len(rows), excluded, no_mail, duplicated


def open_file(path):
    """결과 파일을 연다. 열 프로그램이 없어도 파일은 이미 저장돼 있으므로 False만 돌려준다."""
    try:
        if sys.platform == "win32":
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
        return True
    except OSError:
        return False


def main():
    import tkinter as tk
    from tkinter import filedialog, messagebox

    font = {"win32": "Malgun Gothic", "darwin": "Apple SD Gothic Neo"}.get(sys.platform, "Noto Sans CJK KR")
    gray, green, red = "#777777", "#1E7B34", "#C62828"

    root = tk.Tk()
    root.title("발송 명단 만들기")
    root.resizable(False, False)
    root.configure(padx=28, pady=20)

    picked = {"member": None, "payment": None, "candidate": None}

    def heading(title, sub):
        tk.Label(root, text=title, font=(font, 13, "bold"), anchor="w").pack(fill="x", pady=(14, 0))
        tk.Label(root, text=sub, font=(font, 9), fg=gray, anchor="w", justify="left").pack(fill="x", pady=(2, 8))

    def file_row(label, kind, title):
        row = tk.Frame(root)
        row.pack(fill="x", pady=3)
        tk.Label(row, text=label, font=(font, 10), width=14, anchor="w").pack(side="left")
        name = tk.Label(row, text="아직 고르지 않음", font=(font, 9), fg=gray, anchor="w",
                        justify="left", wraplength=300)

        def pick():
            path = filedialog.askopenfilename(title=title, filetypes=[("엑셀 파일", ("*.xlsx", "*.XLSX"))])
            if path:
                set_file(kind, path)

        tk.Button(row, text="파일 고르기", font=(font, 9), command=pick).pack(side="left", padx=(0, 10))
        name.pack(side="left", fill="x", expand=True)
        return name

    def set_file(kind, path):
        label = name_labels[kind]
        try:
            check_candidate(path) if kind == "candidate" else check_input(path, kind)
        except Exception as e:
            picked[kind] = None
            label.config(text=f"{os.path.basename(path)}  ({e})", fg=red)
        else:
            picked[kind] = path
            label.config(text=os.path.basename(path), fg=green)
        refresh()

    def refresh():
        btn1.config(state="normal" if picked["member"] and picked["payment"] else "disabled")
        btn2.config(state="normal" if picked["candidate"] else "disabled")

    def run(job):
        try:
            return job()
        except PermissionError:
            messagebox.showerror("만들지 못했습니다", "저장할 수 없습니다. 엑셀에서 열린 파일이나 폴더 권한을 확인해 주세요.")
        except Exception as e:
            messagebox.showerror("만들지 못했습니다", str(e))

    def step1():
        result = run(lambda: build_candidates(picked["member"], picked["payment"],
                                              os.path.dirname(picked["member"])))
        if not result:
            return
        out, n, internal, no_mail, has_settings = result
        msg = f"발송 후보 {n}명을 만들었습니다 (사내 계정 {internal}명 제외)."
        if not has_settings:
            msg += "\nsettings.json이 없어 사내 계정은 '내부 관리자 여부' 칸으로만 걸렀습니다."
        if no_mail:
            msg += f"\n메일 주소가 없는 사람 {no_mail}명"
        msg += "\n엑셀의 '제외' 칸에 뺄 사람만 O를 고르고 저장해 주세요."
        if not open_file(out):
            msg += f"\n파일을 자동으로 열지 못했습니다: {out}"
        status1.config(text=msg, fg=green)
        set_file("candidate", out)

    def step2():
        path = picked["candidate"]
        try:
            marked = sum(1 for r in check_candidate(path) if text(r["제외"]).upper() == "O")
        except Exception as e:
            messagebox.showerror("만들지 못했습니다", str(e))
            return
        if not marked and not messagebox.askyesno(
                "제외 표시가 없습니다",
                "'제외' 칸에 O가 하나도 없습니다. 후보 전원으로 만들까요?\n\n"
                "O를 표시했다면 엑셀(xlsx)로 저장했는지 확인해 주세요. "
                "Numbers에서는 [파일 > 내보내기 > Excel]로 저장해야 합니다."):
            return
        result = run(lambda: build_stibee(path, os.path.dirname(path)))
        if not result:
            return
        out, n, excluded, no_mail, duplicated = result
        msg = f"스티비 주소록 {n}명을 만들었습니다 (제외 표시 {excluded}명 뺌)."
        if no_mail:
            msg += f"\n메일 주소가 없어 빠진 사람 {no_mail}명"
        if duplicated:
            msg += f"\n같은 메일 주소가 겹쳐 하나로 합친 사람 {duplicated}명"
        if not open_file(out):
            msg += f"\n파일을 자동으로 열지 못했습니다: {out}"
        status2.config(text=msg, fg=green)

    heading("1단계  발송 후보 만들기", "관리자 페이지에서 내려받은 엑셀 두 개를 각각 골라 주세요.")
    name_labels = {
        "member": file_row("회원목록 엑셀", "member", "회원목록 엑셀을 고르세요"),
        "payment": file_row("결제내역 엑셀", "payment", "결제내역 엑셀을 고르세요"),
    }
    btn1 = tk.Button(root, text="발송 후보 만들기", font=(font, 10, "bold"), width=20, height=2, command=step1)
    btn1.pack(anchor="w", pady=(10, 4))
    status1 = tk.Label(root, text="", font=(font, 9), anchor="w", justify="left", wraplength=500)
    status1.pack(fill="x")

    heading("2단계  스티비 파일 만들기",
            "1단계 파일에서 '제외' 칸에 O를 고르고 저장한 뒤 눌러 주세요.\n"
            "1단계를 방금 했다면 파일이 자동으로 들어가 있습니다.")
    name_labels["candidate"] = file_row("발송 후보 엑셀", "candidate", "1단계에서 만든 발송 후보 엑셀을 고르세요")
    btn2 = tk.Button(root, text="스티비 파일 만들기", font=(font, 10, "bold"), width=20, height=2, command=step2)
    btn2.pack(anchor="w", pady=(10, 4))
    status2 = tk.Label(root, text="", font=(font, 9), anchor="w", justify="left", wraplength=500)
    status2.pack(fill="x")

    tk.Label(root, text="인터넷 연결 없이 이 컴퓨터 안에서만 동작합니다. 결과 파일은 고른 엑셀과 같은 폴더에 저장됩니다.",
             font=(font, 8), fg=gray, anchor="w", wraplength=500, justify="left").pack(fill="x", pady=(24, 0))
    refresh()
    root.mainloop()


if __name__ == "__main__":
    main()
