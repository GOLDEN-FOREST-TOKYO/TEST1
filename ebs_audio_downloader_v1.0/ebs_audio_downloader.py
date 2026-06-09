from __future__ import annotations

import queue
import random
import re
import threading
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import requests
import tkinter as tk
from bs4 import BeautifulSoup
from tkinter import filedialog, messagebox, ttk

try:
    import rookiepy
    ROOKIEPY_AVAILABLE = True
except ImportError:
    ROOKIEPY_AVAILABLE = False


APP_NAME = "EBS 5단 오디오 다운로더"
APP_VERSION = "V1.0"
BASE_URL = "https://5dang.ebs.co.kr"
REPLAY_PATH = "/auschool/sub/replay"
MAX_PAGES = 200
DEFAULT_DELAY_MIN = 1.0
DEFAULT_DELAY_MAX = 2.5
DEFAULT_TIMEOUT = 30

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/126.0.0.0 Safari/537.36"
)

AUDIO_JS_RE = re.compile(r"src:\s*'(https://wstrotu\.ebs\.co\.kr[^']+)'")
AUDIO_HTML_RE = re.compile(r'<video[^>]+\ssrc="(https://wstrotu\.ebs\.co\.kr[^"]+)"')
DATE_RE = re.compile(r'/(\d{8})_\d{6}_')
INVALID_CHAR_RE = re.compile(r'[\\/:*?"<>|\r\n\t]+')


def clean_filename(text: str) -> str:
    text = INVALID_CHAR_RE.sub("_", text or "").strip(" ._")
    text = re.sub(r"_+", "_", text)
    return text or "audio"


def extract_date_from_url(url: str) -> str:
    m = DATE_RE.search(url)
    return m.group(1) if m else datetime.now().strftime("%Y%m%d")


@dataclass
class LectureItem:
    lect_id: str
    title: str
    prod_id: str = ""
    date: str = ""
    audio_url: str = ""
    filename: str = ""
    status: str = "대기"
    checked: bool = True
    error: str = ""


class EBSClient:
    def __init__(
        self,
        delay_min: float = DEFAULT_DELAY_MIN,
        delay_max: float = DEFAULT_DELAY_MAX,
        timeout: int = DEFAULT_TIMEOUT,
        log=None,
    ):
        self.delay_min = delay_min
        self.delay_max = delay_max
        self.timeout = timeout
        self.log = log or (lambda msg: None)
        self._stop = False
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": USER_AGENT,
            "Accept": (
                "text/html,application/xhtml+xml,application/xml;q=0.9,"
                "image/avif,image/webp,image/apng,*/*;q=0.8,"
                "application/signed-exchange;v=b3;q=0.7"
            ),
            "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
            "Accept-Encoding": "gzip, deflate, br",
            "Connection": "keep-alive",
            "Upgrade-Insecure-Requests": "1",
            "Sec-Fetch-Dest": "document",
            "Sec-Fetch-Mode": "navigate",
            "Sec-Fetch-Site": "same-origin",
            "Sec-Fetch-User": "?1",
        })

    def cancel(self) -> None:
        self._stop = True

    def reset(self) -> None:
        self._stop = False

    def load_chrome_cookies(self) -> bool:
        if not ROOKIEPY_AVAILABLE:
            self.log("[오류] rookiepy 미설치 → install.bat 실행 후 다시 시도하세요")
            return False
        try:
            cookies = rookiepy.chrome(["5dang.ebs.co.kr", "ebs.co.kr"])
            for c in cookies:
                self.session.cookies.set(
                    c["name"], c["value"],
                    domain=c.get("domain", "").lstrip(".")
                )
            self.log(f"[쿠키] Chrome 쿠키 {len(cookies)}개 로드")
            return True
        except Exception as exc:
            self.log(f"[쿠키 오류] {exc}")
            return False

    def _sleep(self) -> None:
        time.sleep(random.uniform(self.delay_min, self.delay_max))

    def get_html(self, url: str, referer: str = "") -> str | None:
        if self._stop:
            return None
        headers = {"Referer": referer} if referer else {}
        try:
            self._sleep()
            r = self.session.get(url, headers=headers, timeout=self.timeout)
            r.raise_for_status()
            return r.text
        except requests.RequestException as exc:
            self.log(f"[HTTP] {url} → {exc}")
            return None

    def fetch_lecture_list_page(self, prod_id: str, page: int) -> list[LectureItem]:
        url = f"{BASE_URL}{REPLAY_PATH}?prodId={prod_id}&pageNum={page}"
        referer = (
            f"{BASE_URL}{REPLAY_PATH}?prodId={prod_id}&pageNum={page - 1}"
            if page > 1 else BASE_URL
        )
        html = self.get_html(url, referer=referer)
        if not html:
            return []

        soup = BeautifulSoup(html, "lxml")
        seen: set[str] = set()
        items: list[LectureItem] = []

        for a in soup.select('a[href*="lectId="]'):
            href = a.get("href", "")
            m = re.search(r"lectId=(\d+)", href)
            if not m:
                continue
            lect_id = m.group(1)
            if lect_id in seen:
                continue
            seen.add(lect_id)
            title = re.sub(r"\s+", " ", a.get_text()).strip()
            if title:
                items.append(LectureItem(lect_id=lect_id, title=title, prod_id=prod_id))

        return items

    def fetch_audio_url(self, prod_id: str, lect_id: str) -> str:
        url = f"{BASE_URL}{REPLAY_PATH}?prodId={prod_id}&lectId={lect_id}"
        referer = f"{BASE_URL}{REPLAY_PATH}?prodId={prod_id}"
        html = self.get_html(url, referer=referer)
        if not html:
            return ""
        for pattern in (AUDIO_JS_RE, AUDIO_HTML_RE):
            m = pattern.search(html)
            if m:
                return m.group(1)
        return ""

    def download_file(self, url: str, dest: Path, referer: str = "") -> bool:
        if self._stop:
            return False
        try:
            r = self.session.get(
                url,
                headers={"Referer": referer or BASE_URL},
                timeout=120,
                stream=True,
            )
            r.raise_for_status()
            dest.parent.mkdir(parents=True, exist_ok=True)
            with dest.open("wb") as f:
                for chunk in r.iter_content(chunk_size=16384):
                    if self._stop:
                        dest.unlink(missing_ok=True)
                        return False
                    if chunk:
                        f.write(chunk)
            return True
        except Exception as exc:
            self.log(f"[다운로드 오류] {dest.name}: {exc}")
            dest.unlink(missing_ok=True)
            return False


class EBSAudioDownloaderApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"{APP_NAME} {APP_VERSION}")
        self.geometry("1020x740")
        self.minsize(820, 600)

        self.ui_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self.lectures: list[LectureItem] = []
        self._worker: threading.Thread | None = None
        self._client: EBSClient | None = None

        self.prod_id_var = tk.StringVar(value="191")
        self.save_dir_var = tk.StringVar()
        self.skip_dup_var = tk.BooleanVar(value=True)
        self.retry_var = tk.IntVar(value=3)
        self.delay_min_var = tk.DoubleVar(value=DEFAULT_DELAY_MIN)
        self.delay_max_var = tk.DoubleVar(value=DEFAULT_DELAY_MAX)
        self.timeout_var = tk.IntVar(value=DEFAULT_TIMEOUT)
        self.status_var = tk.StringVar(value="준비됨")
        self.progress_var = tk.DoubleVar(value=0.0)

        self._build_style()
        self._build_ui()
        self.after(100, self._drain_queue)

    def _build_style(self) -> None:
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure(".", font=("Segoe UI", 10), background="#F5F4F0")
        s.configure("TFrame", background="#F5F4F0")
        s.configure("TLabelframe", background="#F5F4F0")
        s.configure(
            "TLabelframe.Label",
            background="#F5F4F0", foreground="#111111",
            font=("Segoe UI", 10, "bold"),
        )
        s.configure("TLabel", background="#F5F4F0", foreground="#222222")
        s.configure("TButton", padding=(10, 5))
        s.configure(
            "Accent.TButton",
            background="#1155CC", foreground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
        )
        s.map("Accent.TButton",
              background=[("active", "#0D44A8")],
              foreground=[("active", "#FFFFFF")])
        s.configure(
            "Stop.TButton",
            background="#CC3333", foreground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
        )
        s.map("Stop.TButton",
              background=[("active", "#AA1111")],
              foreground=[("active", "#FFFFFF")])
        s.configure(
            "Treeview",
            rowheight=26, font=("Segoe UI", 9),
            background="#FFFFFF", fieldbackground="#FFFFFF",
        )
        s.configure(
            "Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            background="#E4E2DC", foreground="#111111",
        )
        s.configure("Horizontal.TProgressbar", troughcolor="#E4E2DC", background="#1155CC")

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=10)
        root.pack(fill="both", expand=True)

        # ── 강좌 설정 ──
        inp = ttk.LabelFrame(root, text="강좌 설정", padding=8)
        inp.pack(fill="x", pady=(0, 6))
        ttk.Label(inp, text="강좌 번호 (prodId):").grid(row=0, column=0, sticky="w")
        ttk.Entry(inp, textvariable=self.prod_id_var, width=12).grid(
            row=0, column=1, sticky="w", padx=(6, 20)
        )
        ttk.Label(inp, text="저장 폴더:").grid(row=0, column=2, sticky="w")
        ttk.Entry(inp, textvariable=self.save_dir_var, width=42).grid(
            row=0, column=3, sticky="ew", padx=(6, 6)
        )
        ttk.Button(inp, text="찾아보기", command=self._choose_dir).grid(row=0, column=4)
        inp.columnconfigure(3, weight=1)

        # ── 옵션 ──
        opt = ttk.LabelFrame(root, text="옵션", padding=8)
        opt.pack(fill="x", pady=(0, 6))
        ttk.Checkbutton(
            opt, text="중복 파일 스킵 (이미 있으면 건너뜀)",
            variable=self.skip_dup_var,
        ).grid(row=0, column=0, sticky="w", padx=(0, 24))
        ttk.Label(opt, text="실패 시 재시도:").grid(row=0, column=1, sticky="w")
        ttk.Spinbox(
            opt, textvariable=self.retry_var, from_=0, to=10, width=4
        ).grid(row=0, column=2, sticky="w", padx=(6, 24))
        ttk.Label(opt, text="요청 딜레이 (초):").grid(row=0, column=3, sticky="w")
        ttk.Spinbox(
            opt, textvariable=self.delay_min_var,
            from_=0.5, to=10.0, increment=0.5, width=5,
        ).grid(row=0, column=4, sticky="w", padx=(6, 4))
        ttk.Label(opt, text="~").grid(row=0, column=5)
        ttk.Spinbox(
            opt, textvariable=self.delay_max_var,
            from_=0.5, to=10.0, increment=0.5, width=5,
        ).grid(row=0, column=6, sticky="w", padx=(4, 0))

        # ── 버튼 ──
        btn = ttk.Frame(root)
        btn.pack(fill="x", pady=(0, 6))
        ttk.Button(btn, text="Chrome 쿠키 로드", command=self._load_cookies).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(btn, text="강의 목록 조회", command=self._fetch_list).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(
            btn, text="다운로드 시작", style="Accent.TButton", command=self._start_download
        ).pack(side="left", padx=(0, 6))
        ttk.Button(btn, text="중단", style="Stop.TButton", command=self._stop).pack(
            side="left", padx=(0, 16)
        )
        ttk.Button(
            btn, text="전체 선택", command=lambda: self._set_all_checked(True)
        ).pack(side="left", padx=(0, 4))
        ttk.Button(
            btn, text="전체 해제", command=lambda: self._set_all_checked(False)
        ).pack(side="left")

        # ── 강의 목록 ──
        tf = ttk.Frame(root)
        tf.pack(fill="both", expand=True, pady=(0, 4))

        cols = ("chk", "no", "date", "title", "filename", "status")
        heads = ("체크", "No.", "날짜", "강의 제목", "저장 파일명", "상태")
        widths = {"chk": 46, "no": 46, "date": 86, "title": 320, "filename": 280, "status": 90}

        self.tree = ttk.Treeview(tf, columns=cols, show="headings", selectmode="extended")
        vsb = ttk.Scrollbar(tf, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tf, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tf.rowconfigure(0, weight=1)
        tf.columnconfigure(0, weight=1)

        for col, head in zip(cols, heads):
            self.tree.heading(col, text=head)
            self.tree.column(
                col, width=widths.get(col, 100), minwidth=40,
                stretch=col in ("title", "filename"),
            )
        self.tree.bind("<Double-1>", self._toggle_check)

        # ── 로그 ──
        self.log_box = tk.Text(
            root, height=8, wrap="word",
            bg="#111111", fg="#F0EDE4", insertbackground="#F0EDE4",
            font=("Consolas", 9),
        )
        self.log_box.pack(fill="x", pady=(0, 4))

        # ── 상태바 ──
        bar = ttk.Frame(root)
        bar.pack(fill="x")
        ttk.Label(bar, textvariable=self.status_var).pack(side="left")
        ttk.Progressbar(
            bar, variable=self.progress_var, maximum=100, length=300
        ).pack(side="right")

    # ── helpers ──

    def _choose_dir(self) -> None:
        d = filedialog.askdirectory(title="저장 폴더 선택")
        if d:
            self.save_dir_var.set(d)

    def _make_client(self) -> EBSClient:
        return EBSClient(
            delay_min=float(self.delay_min_var.get()),
            delay_max=float(self.delay_max_var.get()),
            timeout=int(self.timeout_var.get()),
            log=self._q_log,
        )

    def _q_log(self, msg: str) -> None:
        self.ui_queue.put(("log", msg))

    def _q_status(self, msg: str, progress: float | None = None) -> None:
        self.ui_queue.put(("status", (msg, progress)))

    def _drain_queue(self) -> None:
        try:
            while True:
                action, payload = self.ui_queue.get_nowait()
                if action == "log":
                    self._append_log(str(payload))
                elif action == "status":
                    msg, pct = payload
                    self.status_var.set(str(msg))
                    if pct is not None:
                        self.progress_var.set(float(pct))
                elif action == "refresh":
                    self._refresh_tree()
                elif action == "report":
                    self._show_report(payload)  # type: ignore[arg-type]
        except queue.Empty:
            pass
        self.after(100, self._drain_queue)

    def _append_log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_box.insert("end", f"{ts}  {msg}\n")
        self.log_box.see("end")

    def _refresh_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        for i, lect in enumerate(self.lectures, 1):
            chk = "[x]" if lect.checked else "[ ]"
            self.tree.insert(
                "", "end", iid=lect.lect_id,
                values=(chk, i, lect.date, lect.title, lect.filename, lect.status),
            )

    def _toggle_check(self, _event=None) -> None:
        item = self.tree.focus()
        for lect in self.lectures:
            if lect.lect_id == item:
                lect.checked = not lect.checked
                break
        self._refresh_tree()

    def _set_all_checked(self, value: bool) -> None:
        for lect in self.lectures:
            lect.checked = value
        self._refresh_tree()

    def _run_worker(self, func) -> None:
        if self._worker and self._worker.is_alive():
            messagebox.showwarning(APP_NAME, "이미 작업이 진행 중입니다.")
            return
        self._worker = threading.Thread(target=func, daemon=True)
        self._worker.start()

    # ── actions ──

    def _load_cookies(self) -> None:
        def worker() -> None:
            client = self._make_client()
            self._q_log("Chrome 쿠키 로드 중...")
            ok = client.load_chrome_cookies()
            if ok:
                self._client = client
                self._q_log("쿠키 로드 완료 — EBS 5단 로그인 상태 확인됨")
                self._q_status("쿠키 로드 완료", 100)
            else:
                self._q_status("쿠키 로드 실패 — Chrome에서 EBS에 로그인 후 다시 시도", 0)
        self._run_worker(worker)

    def _fetch_list(self) -> None:
        prod_id = self.prod_id_var.get().strip()
        if not prod_id:
            messagebox.showwarning(APP_NAME, "강좌 번호를 입력하세요.")
            return

        def worker() -> None:
            if not self._client:
                self._client = self._make_client()

            self._q_status("강의 목록 조회 중...", 5)
            self._q_log(f"강좌 {prod_id} 목록 조회 시작")
            all_items: list[LectureItem] = []
            page = 1

            while page <= MAX_PAGES:
                if self._client._stop:
                    break
                self._q_log(f"  페이지 {page} 조회 중...")
                items = self._client.fetch_lecture_list_page(prod_id, page)
                if not items:
                    break
                all_items.extend(items)
                self._q_status(
                    f"강의 목록 조회 중... {len(all_items)}개",
                    min(5 + page * 5, 90),
                )
                if len(items) < 10:
                    break
                page += 1

            self.lectures = all_items
            self.ui_queue.put(("refresh", None))
            self._q_log(f"조회 완료: 총 {len(all_items)}개 강의")
            self._q_status(f"목록 조회 완료 — {len(all_items)}개", 100)

        self._run_worker(worker)

    def _start_download(self) -> None:
        save_dir = self.save_dir_var.get().strip()
        if not save_dir:
            messagebox.showwarning(APP_NAME, "저장 폴더를 선택하세요.")
            return

        targets = [lect for lect in self.lectures if lect.checked]
        if not targets:
            messagebox.showwarning(APP_NAME, "다운로드할 강의를 선택하세요.")
            return

        if not self._client:
            messagebox.showwarning(APP_NAME, "먼저 'Chrome 쿠키 로드'를 실행하세요.")
            return

        self._client.reset()
        prod_id = self.prod_id_var.get().strip()
        skip_dup = bool(self.skip_dup_var.get())
        max_retry = int(self.retry_var.get())
        output_dir = Path(save_dir)

        def worker() -> None:
            total = len(targets)
            success = 0
            skipped = 0
            failed: list[LectureItem] = []

            self._q_log(f"다운로드 시작 — {total}개 강의")
            self._q_status("다운로드 시작...", 0)

            for idx, lect in enumerate(targets):
                if self._client._stop:  # type: ignore[union-attr]
                    self._q_log("사용자 중단")
                    break

                self._q_status(
                    f"처리 중 {idx + 1}/{total}: {lect.title[:40]}",
                    idx / max(total, 1) * 100,
                )

                # ① 오디오 URL 취득
                if not lect.audio_url:
                    lect.status = "URL 조회중"
                    self.ui_queue.put(("refresh", None))
                    self._q_log(f"[{idx + 1}/{total}] URL 조회: {lect.title}")
                    audio_url = self._client.fetch_audio_url(prod_id, lect.lect_id)  # type: ignore[union-attr]
                    if not audio_url:
                        self._q_log(f"  → 오디오 URL 없음 (만료 또는 미공개)")
                        lect.status = "URL 없음"
                        lect.error = "오디오 URL을 찾을 수 없음"
                        failed.append(lect)
                        self.ui_queue.put(("refresh", None))
                        continue
                    lect.audio_url = audio_url
                    lect.date = extract_date_from_url(audio_url)

                # ② 파일명 결정
                safe_title = clean_filename(lect.title.replace(" ", "_"))
                lect.filename = f"{lect.date}_{safe_title}.m4a"
                dest = output_dir / lect.filename
                self.ui_queue.put(("refresh", None))

                # ③ 중복 스킵
                if skip_dup and dest.exists():
                    self._q_log(f"  → 스킵 (이미 존재): {lect.filename}")
                    lect.status = "스킵"
                    skipped += 1
                    self.ui_queue.put(("refresh", None))
                    continue

                # ④ 다운로드 (재시도 포함)
                ok = False
                referer = f"{BASE_URL}{REPLAY_PATH}?prodId={prod_id}&lectId={lect.lect_id}"
                for attempt in range(max_retry + 1):
                    if self._client._stop:  # type: ignore[union-attr]
                        break
                    if attempt > 0:
                        wait = 2 * attempt
                        self._q_log(f"  재시도 {attempt}/{max_retry} ({wait}초 후)...")
                        time.sleep(wait)
                    label = f"다운로드중" if attempt == 0 else f"재시도 {attempt}"
                    lect.status = label
                    self.ui_queue.put(("refresh", None))
                    ok = self._client.download_file(lect.audio_url, dest, referer=referer)  # type: ignore[union-attr]
                    if ok:
                        break

                if ok:
                    self._q_log(f"  → 완료: {lect.filename}")
                    lect.status = "완료"
                    success += 1
                else:
                    self._q_log(f"  → 실패: {lect.filename}")
                    lect.status = "실패"
                    lect.error = f"다운로드 실패 (재시도 {max_retry}회 소진)"
                    failed.append(lect)

                self.ui_queue.put(("refresh", None))

            self._q_status(
                f"완료 {success}개 / 스킵 {skipped}개 / 실패 {len(failed)}개",
                100,
            )
            self.ui_queue.put(("report", {
                "total": total,
                "success": success,
                "skipped": skipped,
                "failed": failed,
            }))

        self._run_worker(worker)

    def _stop(self) -> None:
        if self._client:
            self._client.cancel()
            self._q_log("중단 요청 전송...")

    def _show_report(self, data: dict) -> None:
        total: int = data["total"]
        success: int = data["success"]
        skipped: int = data["skipped"]
        failed: list[LectureItem] = data["failed"]

        lines = [
            f"■ 다운로드 결과",
            f"  전체 대상: {total}개",
            f"  성공:      {success}개",
            f"  스킵:      {skipped}개",
            f"  실패:      {len(failed)}개",
        ]
        if failed:
            lines += ["", "■ 실패 목록:"]
            for lect in failed:
                lines.append(f"  - [{lect.lect_id}] {lect.title}")
                if lect.error:
                    lines.append(f"      사유: {lect.error}")

        self._append_log("")
        self._append_log("=" * 52)
        for line in lines:
            self._append_log(line)
        self._append_log("=" * 52)

        messagebox.showinfo(f"{APP_NAME} — 완료 리포트", "\n".join(lines))


def main() -> None:
    app = EBSAudioDownloaderApp()
    app.mainloop()


if __name__ == "__main__":
    main()
