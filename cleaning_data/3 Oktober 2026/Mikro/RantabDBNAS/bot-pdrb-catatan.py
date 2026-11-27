#!/usr/bin/env python3
"""
FASIH - PDRB Catatan Saja (Python + Playwright)

Versi Python dari bismillah_fasih_pdrb_catatan_retry.user.js 1.1.2.
Hanya menulis catatan pada field PDRB yang kolom nilainya terisi.
Nilai form tidak diubah.

Contoh:
    python3 bot-pdrb-catatan.py --csv "remark_nik_0.csv" --start 1
    python3 bot-pdrb-catatan.py --csv "data.csv" --retries 3 --notify

Login:
    Isi FASIH_USERNAME / FASIH_PASSWORD di bagian config file ini,
    atau pakai env, atau login manual di browser.
    Sesi tidak disimpan; login dilakukan setiap kali bot dijalankan.

Dependency:
    pip install playwright playwright-stealth
    python -m playwright install chromium
"""

import argparse
import csv
import getpass
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

try:
    from playwright.sync_api import sync_playwright
    from playwright_stealth import Stealth
except ImportError as exc:
    raise SystemExit(
        "Dependency belum terpasang.\n"
        "Install: pip install playwright playwright-stealth\n"
        "Lalu:    python -m playwright install chromium"
    ) from exc


# ---------------------------------------------------------------- config
# Isi langsung di sini kalau tidak ingin memakai env/prompt.
# Kosongkan ("") untuk memakai FASIH_USERNAME / FASIH_PASSWORD atau prompt.
# FASIH_USERNAME = "gunawanwibis-pppk"
# FASIH_PASSWORD = "Wawan_07"
FASIH_USERNAME = "harmayuna"
FASIH_PASSWORD = "all4one"

SSO_URL = "https://sso.bps.go.id"
APP_HOME_PREFIX = "https://fasih-sm.bps.go.id/app"
APP_LOGIN_URL = (
    "https://fasih-sm.bps.go.id/app/auth/login"
    "?redirect_to=https%3A%2F%2Ffasih-sm.bps.go.id%2Fapp"
)
REDIRECT_TIMEOUT_MS = 60000
LOGIN_WAIT_SECONDS = 30
LOGIN_URL_MARKERS = ("sso.bps.go.id", "/login", "/oauth")
USERNAME_SELECTOR = '#username, input[name="username"]'
PASSWORD_SELECTOR = '#password, input[name="password"], input[type="password"]'
SUBMIT_SELECTOR = '#kc-login, button[type="submit"], input[type="submit"]'
LOGGED_IN_SELECTOR = ".fasih-form-sidebar"

NOTIFY_BASE = "https://message.mkharis.my.id/message"
NOTIFY_MAX_LEN = 300

# Tutup browser dan login ulang setiap N baris/assignment.
# Contoh: 2, 5, 10. Set 0 untuk tidak pernah relogin otomatis.
<<<<<<< HEAD
RELOGIN_EVERY_N_ROWS = 20
=======
RELOGIN_EVERY_N_ROWS = 10
>>>>>>> 80f5ea88aaa40015d9eb484a2f0520265172e776

VALUE_CODES = [
    "26a", "26b", "26c", "26d", "26e",
    "27a", "27b",
    "30a", "30b", "30c", "30d", "30e",
    "31a", "31b",
]

FIELD_PREFIX = {
    "26a": "gaji",
    "26b": "biaya_produksi",
    "26c": "biaya_pembelian",
    "26d": "operasional",
    "26e": "non_operasional",
    "27a": "nilai_pendapatan",
    "27b": "pendapatan_lain",
    "30a": "gaji_bln",
    "30b": "biaya_produksi_bln",
    "30c": "biaya_pembelian_bln",
    "30d": "operasional_bln",
    "30e": "non_operasional_bln",
    "31a": "nilai_pendapatan_bln",
    "31b": "pendapatan_lain_bln",
}

NOTE_BLOCK_JS = """
(arg) => {
  const { pattern, prefix } = arg;
  const re = new RegExp(pattern, 'i');
  const visible = el => !!el && el.getClientRects().length > 0;
  const hasButton = el =>
    [...el.querySelectorAll('button[title="Catatan"]')].some(visible);

  document.querySelectorAll('[data-pdrb-note-target]')
    .forEach(el => el.removeAttribute('data-pdrb-note-target'));

  if (prefix) {
    const known = document.querySelector('[id^="' + prefix + '#"]');
    if (
      known &&
      visible(known) &&
      re.test((known.innerText || '').replace(/\\s+/g, ' ').trim().toLowerCase()) &&
      hasButton(known)
    ) {
      known.setAttribute('data-pdrb-note-target', '1');
      return true;
    }
  }

  const buttons = [...document.querySelectorAll('button[title="Catatan"]')]
    .filter(visible);
  const candidates = [];

  for (const button of buttons) {
    let parent = button.parentElement;
    let depth = 0;

    while (parent && parent !== document.body && depth < 12) {
      const text = (parent.innerText || parent.textContent || '')
        .replace(/\\s+/g, ' ')
        .trim()
        .toLowerCase();

      if (re.test(text) && parent.querySelector('button[title="Catatan"]')) {
        candidates.push({ element: parent, length: text.length });
        break;
      }

      parent = parent.parentElement;
      depth++;
    }
  }

  if (!candidates.length) return false;

  candidates.sort((a, b) => a.length - b.length);
  candidates[0].element.setAttribute('data-pdrb-note-target', '1');
  return true;
}
"""


# ---------------------------------------------------------------- helpers
class SendIncomplete(RuntimeError):
    """Pengiriman belum selesai; jangan pindah baris."""


def log(message):
    print(message, flush=True)


def norm(value):
    return re.sub(r"\s+", " ", str(value or "")).strip().lower()


def clean_name(value):
    # "OJEK <BUDI>" -> "OJEK"
    cleaned = re.sub(r"<[^>]*>", " ", str(value or ""))
    return norm(cleaned) or norm(value)


def header_key(value):
    return re.sub(r"[^a-z0-9]", "", norm(value))


def first_visible(locator):
    for index in range(locator.count()):
        item = locator.nth(index)
        try:
            if item.is_visible():
                return item
        except Exception:
            pass
    return None


def wait_visible(locator, timeout=15000, label="elemen"):
    end = time.time() + (timeout / 1000.0)
    while time.time() < end:
        item = first_visible(locator)
        if item is not None:
            return item
        time.sleep(0.3)
    raise RuntimeError(f"{label} tidak ditemukan sebelum batas waktu.")


def find_button(page, text, root=None):
    root = root or page
    pattern = re.compile(r"^\s*" + re.escape(text) + r"\s*$", re.I)

    for index in range(root.locator("button").count()):
        item = root.locator("button").nth(index)
        try:
            if not item.is_visible() or not item.is_enabled():
                continue
        except Exception:
            continue

        try:
            label = norm(item.inner_text())
            title = norm(item.get_attribute("title"))
            aria = norm(item.get_attribute("aria-label"))
        except Exception:
            continue

        if label == norm(text) or title == norm(text) or aria == norm(text):
            return item

    return None


def wait_button(page, text, timeout=15000, root=None):
    end = time.time() + (timeout / 1000.0)
    while time.time() < end:
        button = find_button(page, text, root)
        if button is not None:
            return button
        page.wait_for_timeout(300)
    raise RuntimeError(f"Tombol '{text}' tidak ditemukan sebelum batas waktu.")


def notify(args, message):
    if not args.notify:
        return

    text = str(message or "")[:NOTIFY_MAX_LEN]
    url = (
        f"{NOTIFY_BASE}/{urllib.parse.quote(args.bot_name, safe='')}/"
        f"{urllib.parse.quote(text, safe='')}"
    )

    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/131.0.0.0 Safari/537.36"
            ),
            "Accept": "*/*",
            "Referer": "https://fasih-sm.bps.go.id/",
            "Cache-Control": "no-cache",
        },
    )

    try:
        with urllib.request.urlopen(request, timeout=10) as response:
            response.read()
    except urllib.error.HTTPError as exc:
        # Sebagian server tetap mencatat pesan walau balasannya 403.
        log(f"[NOTIFY] HTTP {exc.code} ({exc.reason}) untuk pesan: {text}")
    except Exception as exc:
        log(f"[NOTIFY] gagal kirim: {exc}")


def same_path(url, target):
    try:
        left = urlparse(str(url))
        right = urlparse(str(target))
        return (
            left.scheme == right.scheme
            and left.netloc == right.netloc
            and left.path.rstrip("/") == right.path.rstrip("/")
        )
    except Exception:
        return False


def target_url(row):
    url = row["edit_url"] or row["assignment_url"]

    if not row["edit_url"] and not re.search(r"/edit/?$", url):
        url = url.rstrip("/") + "/edit"

    parsed = urlparse(url)
    if parsed.scheme != "https" or parsed.netloc != "fasih-sm.bps.go.id":
        raise RuntimeError("URL bukan domain FASIH yang diizinkan.")

    return url


def assignment_url(row):
    url = target_url(row)
    return re.sub(r"/edit/?$", "", url)


# ---------------------------------------------------------------- CSV
def read_csv(path):
    with open(path, "r", encoding="utf-8-sig", newline="") as handle:
        sample = handle.read(4096)
        handle.seek(0)

        first_line = next(
            (line for line in sample.splitlines() if line.strip()),
            "",
        )
        delimiter = max([",", ";", "\t"], key=lambda char: first_line.count(char))
        reader = csv.DictReader(handle, delimiter=delimiter)
        if not reader.fieldnames:
            raise RuntimeError("CSV tidak memiliki header.")

        headers = {header_key(name): name for name in reader.fieldnames}
        raw_rows = list(reader)

    def find_column(*names):
        for name in names:
            if name in headers:
                return headers[name]
        return None

    name_col = find_column("namausaha")
    if not name_col:
        raise RuntimeError("Kolom nama_usaha tidak ditemukan.")

    edit_col = next(
        (
            original
            for key, original in headers.items()
            if ("link" in key or "url" in key) and "fasih" in key and "edit" in key
        ),
        None,
    )
    link_col = next(
        (
            original
            for key, original in headers.items()
            if ("link" in key or "url" in key) and "fasih" in key and "edit" not in key
        ),
        None,
    )

    if not edit_col and not link_col:
        raise RuntimeError("Kolom link edit atau assignment tidak ditemukan.")

    note_col = find_column("catatan", "remark", "catatanremark")
    if not note_col:
        log(
            "[WARN] Kolom catatan tidak ditemukan. "
            "Semua baris akan dilewati tanpa dikirim."
        )

    value_cols = {}
    for code in VALUE_CODES:
        value_cols[code] = find_column(f"nilai{code}", code)

    if not any(value_cols.values()):
        raise RuntimeError("Tidak ada kolom nilai26a..nilai31b di CSV.")

    rows = []
    for raw in raw_rows:
        name = str(raw.get(name_col) or "").strip()
        edit_url = str(raw.get(edit_col) or "").strip() if edit_col else ""
        link_url = str(raw.get(link_col) or "").strip() if link_col else ""
        note = str(raw.get(note_col) or "").strip() if note_col else ""

        nilai = {}
        for code, column in value_cols.items():
            nilai[code] = str(raw.get(column) or "").strip() if column else ""

        if not name or not (edit_url or link_url):
            continue
        if not any(nilai.values()):
            continue

        rows.append({
            "name": name,
            "edit_url": edit_url,
            "assignment_url": link_url,
            "catatan": note,
            "nilai": nilai,
        })

    if not rows:
        raise RuntimeError("Tidak ada baris CSV valid.")

    return rows


# ---------------------------------------------------------------- login
def has_login_form(page):
    try:
        return page.locator(PASSWORD_SELECTOR).first.is_visible()
    except Exception:
        return False


def settle(page, timeout=15000):
    try:
        page.wait_for_load_state("networkidle", timeout=timeout)
    except Exception:
        pass


def get_credentials():
    username = FASIH_USERNAME or os.environ.get("FASIH_USERNAME", "")
    password = FASIH_PASSWORD or os.environ.get("FASIH_PASSWORD", "")

    if (not username or not password) and sys.stdin.isatty():
        log("Login SSO BPS. Kosongkan username untuk login manual di browser.")
        username = input("Username: ").strip()
        if username:
            password = getpass.getpass("Password: ")

    return username, password


def auto_fill_login(page, username, password):
    try:
        page.locator(USERNAME_SELECTOR).first.wait_for(
            state="visible", timeout=15000
        )
        page.locator(USERNAME_SELECTOR).first.fill(username)
        page.locator(PASSWORD_SELECTOR).first.fill(password)
        page.locator(SUBMIT_SELECTOR).first.click()
        return True
    except Exception as exc:
        log(f"Auto-login tidak bisa mengisi form ({type(exc).__name__}).")
        return False


def sso_login(page):
    log(f"Step 1: membuka {SSO_URL}")
    page.goto(SSO_URL, wait_until="domcontentloaded", timeout=60000)
    settle(page)

    if not has_login_form(page):
        log("SSO: sudah login.")
        return True

    username, password = get_credentials()

    if username and password and auto_fill_login(page, username, password):
        for _ in range(LOGIN_WAIT_SECONDS):
            page.wait_for_timeout(1000)
            if not has_login_form(page):
                break

    if has_login_form(page):
        if not sys.stdin.isatty():
            raise RuntimeError(
                "Login manual diperlukan, tetapi terminal tidak interaktif. "
                "Jalankan tanpa --headless dan login di browser."
            )
        input("Silakan login di browser, lalu tekan Enter di sini... ")
        settle(page)

    return not has_login_form(page)


def open_app_login(page):
    log(f"Step 2: membuka {APP_LOGIN_URL}")
    page.goto(APP_LOGIN_URL, wait_until="domcontentloaded", timeout=60000)

    def landed(url):
        value = str(url)
        return (
            value.startswith(APP_HOME_PREFIX)
            and not any(marker in value for marker in LOGIN_URL_MARKERS)
        )

    try:
        page.wait_for_url(landed, timeout=REDIRECT_TIMEOUT_MS, wait_until="load")
    except Exception:
        log(f"Redirect belum selesai (halaman: {page.url}).")
        return False

    log(f"Redirect ke: {page.url}")

    for state, timeout in (
        ("domcontentloaded", 30000),
        ("load", 30000),
        ("networkidle", 30000),
    ):
        try:
            page.wait_for_load_state(state, timeout=timeout)
        except Exception:
            pass

    log("Halaman aplikasi dimuat.")
    return True


def is_logged_in(page, check_url):
    try:
        page.goto(check_url, wait_until="domcontentloaded", timeout=60000)
    except Exception as exc:
        log(f"Tidak bisa membuka link cek login ({type(exc).__name__}).")

    if has_login_form(page):
        return False

    if any(marker in page.url for marker in LOGIN_URL_MARKERS):
        return False

    if not page.url.startswith(APP_HOME_PREFIX):
        return False

    # /edit bisa dialihkan ke halaman assignment karena dokumen approved.
    # Itu tetap berarti login berhasil.
    try:
        page.locator(LOGGED_IN_SELECTOR).first.wait_for(
            state="visible", timeout=5000
        )
    except Exception:
        pass

    return True


def do_login(page, check_url):
    if not sso_login(page):
        raise RuntimeError("Login gagal: form SSO masih tampil.")

    if not open_app_login(page):
        raise RuntimeError("Login gagal: halaman aplikasi tidak terbuka.")

    log("Step 3: verifikasi dengan link baris pertama...")
    if not is_logged_in(page, check_url):
        raise RuntimeError(
            f"Login gagal: halaman form tidak terbuka (halaman: {page.url})."
        )

    log("Login berhasil. Sesi tidak disimpan.")


def open_session(playwright, args, check_url):
    browser_type = getattr(playwright, args.browser)
    browser = browser_type.launch(headless=args.headless)

    context = browser.new_context(
        viewport={"width": 1366, "height": 768},
        locale="id-ID",
        timezone_id="Asia/Jakarta",
    )
    page = context.new_page()
    page.set_default_timeout(30000)
    page.set_default_navigation_timeout(60000)

    try:
        do_login(page, check_url)
    except Exception:
        try:
            context.close()
        except Exception:
            pass
        try:
            browser.close()
        except Exception:
            pass
        raise

    return browser, context, page


# ---------------------------------------------------------------- form
def revoke_document(page):
    for attempt in range(1, 4):
        log(f"Mencari tombol Revoke (percobaan {attempt}/3)...")

        try:
            button = page.locator("button").filter(
                has=page.locator("svg.tabler-icon-rotate-clockwise")
            ).first
            button.wait_for(state="visible", timeout=8000)
            if not button.is_enabled():
                continue
        except Exception:
            continue

        button.click()
        page.wait_for_timeout(600)

        confirm = wait_button(page, "Konfirmasi", timeout=15000)
        confirm.click()

        try:
            confirm.wait_for(state="hidden", timeout=15000)
        except Exception:
            pass

        page.wait_for_timeout(5000)
        log("Revoke + Konfirmasi selesai.")
        return True

    log("Tombol Revoke tidak ditemukan 3 kali, lanjut ke halaman edit.")
    return False


def open_edit(page, row):
    edit_url = target_url(row)
    pre_url = assignment_url(row)

    page.goto(edit_url, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(1000)

    if same_path(page.url, edit_url):
        return

    if not same_path(page.url, pre_url):
        raise RuntimeError(
            "/edit tidak terbuka dan halaman bukan assignment. "
            f"Periksa sesi login (halaman: {page.url})."
        )

    log("/edit dialihkan, melakukan Revoke...")
    revoke_document(page)

    page.goto(edit_url, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(1000)

    if same_path(page.url, edit_url):
        return

    raise RuntimeError(
        "Sudah Revoke, tetapi /edit masih dialihkan. "
        "Periksa dokumen secara manual."
    )


def open_blok_ii(page):
    menu = page.locator("div[title='SE2026 - L BLOK II']").first
    menu.wait_for(state="visible", timeout=120000)
    menu.click()
    page.wait_for_timeout(1200)


def select_business(page, name):
    target = clean_name(name)

    index = page.evaluate(
        """
        (target) => {
          const all = [...document.querySelectorAll('[data-nested-view="true"]')];
          const visible = el => el.getClientRects().length > 0;
          const matches = [];

          for (const el of all) {
            if (!visible(el)) continue;

            const texts = [...el.querySelectorAll('span, div')]
              .map(child => (child.textContent || '')
                .replace(/\\s+/g, ' ')
                .trim()
                .toLowerCase())
              .filter(text => text.includes(target));

            if (texts.length) {
              matches.push({
                element: el,
                length: Math.min(...texts.map(text => text.length))
              });
            }
          }

          matches.sort((a, b) => a.length - b.length);
          return matches.length ? all.indexOf(matches[0].element) : -1;
        }
        """,
        target,
    )

    if index < 0:
        raise RuntimeError("Kartu usaha tidak ditemukan: " + name)

    card = page.locator("[data-nested-view='true']").nth(index)
    detail = card.locator("button").filter(
        has_text=re.compile(r"lihat rincian", re.I)
    ).first

    if detail.count() and detail.is_visible() and detail.is_enabled():
        detail.click()
    else:
        card.click()

    page.wait_for_timeout(1200)


def find_note_block(page, code):
    match = re.match(r"^(\d+)([a-z])$", code, re.I)
    if not match:
        raise RuntimeError("Kode pertanyaan tidak valid: " + code)

    number, letter = match.groups()
    pattern = rf"(^|\D){number}\s*\.?\s*{letter}(?![a-z0-9])"
    prefix = FIELD_PREFIX.get(code, "")

    found = page.evaluate(
        NOTE_BLOCK_JS,
        {"pattern": pattern, "prefix": prefix},
    )

    if not found:
        raise RuntimeError(
            f"Field {code} tidak ditemukan. Pastikan kode pertanyaan "
            "dan tombol Catatan terlihat."
        )

    return page.locator("[data-pdrb-note-target='1']").first


def write_note(page, block, note):
    button = wait_visible(
        block.locator("button[title='Catatan']"),
        timeout=15000,
        label="Tombol Catatan",
    )
    button.click()

    textarea = wait_visible(
        page.locator("textarea[placeholder='Tambah catatan di sini...']"),
        timeout=15000,
        label="Kolom catatan",
    )

    dialog = page.locator("[role='dialog']").filter(has=textarea).first
    if dialog.count() == 0:
        dialog = textarea.locator("xpath=ancestor::*[@role='dialog'][1]")

    if dialog.count() == 0:
        raise RuntimeError("Dialog catatan tidak ditemukan.")

    textarea.fill(note)
    page.wait_for_timeout(250)

    save = wait_visible(
        dialog.locator("button[title='Simpan']"),
        timeout=15000,
        label="Tombol Simpan catatan",
    )
    if not save.is_enabled():
        raise RuntimeError("Tombol Simpan catatan tidak tersedia.")

    save.click()
    page.wait_for_timeout(700)

    close = dialog.locator("button[aria-label='Dismiss']").first
    try:
        if close.count() and close.is_visible():
            close.click()
            page.wait_for_timeout(250)
    except Exception:
        pass

    try:
        block.evaluate("el => el.removeAttribute('data-pdrb-note-target')")
    except Exception:
        pass


def toggle_anomali(page):
    menu = page.locator("[title='CATATAN']").filter(
        has_text=re.compile(r"^\s*catatan\s*$", re.I)
    ).first

    if not menu.count():
        menu = page.locator("[title='CATATAN']").first

    menu.wait_for(state="visible", timeout=15000)
    menu.click()
    page.wait_for_timeout(800)

    container = page.locator("#cek_anomali_button").first
    container.wait_for(state="visible", timeout=15000)

    switch = container.locator("input[role='switch']").first
    switch.wait_for(state="visible", timeout=15000)

    def is_on():
        current = container.locator("input[role='switch']").first
        group = current.locator("xpath=ancestor::*[@role='group'][1]")
        return (
            current.is_checked()
            or current.get_attribute("aria-checked") == "true"
            or current.get_attribute("data-checked") is not None
            or (
                group.count() > 0
                and group.get_attribute("data-checked") is not None
            )
        )

    if is_on():
        log("Switch anomali sudah ON.")
        return

    disabled = (
        switch.is_disabled()
        or switch.get_attribute("aria-disabled") == "true"
        or switch.get_attribute("data-disabled") is not None
    )
    if disabled:
        raise RuntimeError("Switch OFF dan disabled.")

    control = container.locator("div[id$='-control']").first
    if not control.count():
        raise RuntimeError("Kontrol switch tidak ditemukan.")

    control.click()
    page.wait_for_timeout(500)

    if not is_on():
        raise RuntimeError("Switch belum terverifikasi ON.")


LOADING_SELECTORS = (
    ".animate-spin",
    ".loading",
    ".loader",
    ".spinner",
    "[class*='loading' i]",
    "[class*='spinner' i]",
    "[class*='loader' i]",
    "[role='progressbar']",
    "[role='status']",
    "[aria-busy='true']",
)


def loading_visible(page):
    for selector in LOADING_SELECTORS:
        locator = page.locator(selector)
        for index in range(locator.count()):
            try:
                if locator.nth(index).is_visible():
                    return True
            except Exception:
                pass

    try:
        texts = page.get_by_text(
            re.compile(
                r"(memproses|menyimpan|mengirim|mohon tunggu|loading)",
                re.I,
            )
        )
        for index in range(texts.count()):
            try:
                if texts.nth(index).is_visible():
                    return True
            except Exception:
                pass
    except Exception:
        pass

    return False


def wait_for_send_complete(page, timeout_ms=60000):
    # Beri waktu overlay loading muncul setelah dialog Konfirmasi hilang.
    page.wait_for_timeout(1000)

    network_idle = False
    try:
        page.wait_for_load_state("networkidle", timeout=timeout_ms)
        network_idle = True
    except Exception:
        pass

    deadline = time.time() + (timeout_ms / 1000.0)
    quiet_since = None
    quiet_needed = 1.5 if network_idle else 3.0

    while time.time() < deadline:
        if loading_visible(page):
            quiet_since = None
        else:
            if quiet_since is None:
                quiet_since = time.time()
            elif time.time() - quiet_since >= quiet_needed:
                page.wait_for_timeout(500)
                return True
        page.wait_for_timeout(250)

    log(
        "[WARN] Loading pengiriman masih terlihat setelah "
        f"{timeout_ms // 1000} detik."
    )
    return False


def send_assignment(page, row_state, send_timeout_ms=60000):
    main = wait_button(page, "Kirim", timeout=15000)
    main.click()
    page.wait_for_timeout(500)

    dialog = wait_visible(
        page.locator("[role='dialog']"),
        timeout=15000,
        label="Dialog Kirim",
    )

    dialog_send = wait_button(page, "Kirim", timeout=15000, root=dialog)
    dialog_send.click()
    page.wait_for_timeout(500)

    confirm = wait_button(page, "Konfirmasi", timeout=15000)

    # Tunggu dialog konfirmasinya yang hilang, bukan tombol "Konfirmasi"
    # global (bisa cocok dengan tombol lain yang tetap terlihat).
    confirm_dialog = confirm.locator(
        "xpath=ancestor::*[@role='dialog'][1]"
    ).first
    if confirm_dialog.count() == 0:
        confirm_dialog = dialog

    row_state["sent"] = True
    confirm.click()
    page.wait_for_timeout(1500)

    try:
        confirm_dialog.wait_for(state="hidden", timeout=15000)
    except Exception:
        log(
            "[WARN] Dialog Konfirmasi belum tertutup setelah 15 detik; "
            "pengiriman dianggap sudah diklik."
        )

    # Dialog bisa hilang lebih dulu, sementara server masih memproses.
    if not wait_for_send_complete(page, send_timeout_ms):
        raise SendIncomplete(
            "Loading pengiriman masih terlihat setelah "
            f"{send_timeout_ms // 1000} detik; tidak pindah halaman."
        )


# ---------------------------------------------------------------- per row
def close_open_dialogs(page):
    dialogs = page.locator("[role='dialog']")
    for index in range(dialogs.count()):
        dialog = dialogs.nth(index)
        try:
            if not dialog.is_visible():
                continue
            close = dialog.locator("button[aria-label='Dismiss']").first
            if close.count() and close.is_visible():
                close.click()
                page.wait_for_timeout(250)
        except Exception:
            pass


def process_row(page, row, args, row_state):
    note = row["catatan"]

    if not note:
        log(f"{row['name']}: kolom catatan kosong, tidak ada yang ditulis.")
        return False

    open_edit(page, row)
    open_blok_ii(page)
    select_business(page, row["name"])

    written = []
    failed = []

    for code in VALUE_CODES:
        marker = row["nilai"].get(code, "")
        if not marker:
            continue

        try:
            block = find_note_block(page, code)
            write_note(page, block, note)
            written.append(code)
            log(f"{row['name']}: catatan {code} = {note}")
        except Exception as exc:
            failed.append(code)
            log(f"{row['name']}: catatan {code} gagal - {exc}")
            close_open_dialogs(page)

    if failed:
        log(
            f"{row['name']}: catatan gagal: {', '.join(failed)}; "
            f"ditulis: {', '.join(written) or '-'}"
        )

    if not written:
        log(f"{row['name']}: tidak ada catatan ditulis, tidak dikirim.")
        return False

    if not args.no_toggle_anomali:
        toggle_anomali(page)

    send_assignment(
        page,
        row_state,
        send_timeout_ms=args.send_timeout * 1000,
    )
    log(f"{row['name']}: terkirim (catatan {', '.join(written)}).")
    return True


def process_row_with_retry(page, row, args, row_state):
    for attempt in range(1, args.retries + 1):
        try:
            result = process_row(page, row, args, row_state)
            # False = tidak ada catatan yang ditulis (bukan kegagalan fatal).
            return True if result else None
        except SendIncomplete:
            raise
        except KeyboardInterrupt:
            raise
        except Exception as exc:
            if row_state["sent"]:
                log(
                    f"{row['name']}: pengiriman sudah ditandai, "
                    f"tidak diulang ({exc})."
                )
                return True

            log(
                f"ERROR percobaan {attempt}/{args.retries} "
                f"{row['name']}: {exc}"
            )
            notify(
                args,
                f"ERROR baris {row['name']} "
                f"({attempt}/{args.retries}): {exc}",
            )

            if attempt >= args.retries:
                log(
                    f"GAGAL {row['name']} setelah {args.retries} percobaan; "
                    "lanjut baris berikutnya."
                )
                notify(
                    args,
                    f"GAGAL {row['name']} setelah {args.retries} "
                    f"percobaan: {exc}",
                )
                return False

            log("Reload halaman lalu coba ulang...")
            try:
                page.reload(wait_until="domcontentloaded", timeout=60000)
            except Exception as reload_exc:
                log(f"Reload gagal: {reload_exc}")
            page.wait_for_timeout(2000)

    return False


# ---------------------------------------------------------------- progress
def progress_path(csv_path):
    return Path(f"progress_{Path(csv_path).stem}.json")


def load_progress(path):
    if not path.exists():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return None


def save_progress(path, next_row, last_row, status):
    data = {
        "next": next_row,
        "last": last_row,
        "status": status,
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


# ---------------------------------------------------------------- main
def main():
    parser = argparse.ArgumentParser(
        description="FASIH PDRB catatan saja (Python Playwright)"
    )
    parser.add_argument("--csv", required=True, help="File CSV input")
    parser.add_argument("--start", type=int, default=None,
                        help="Mulai dari baris data ke-N (1-based)")
    parser.add_argument("--limit", type=int, default=None,
                        help="Maksimal jumlah baris yang diproses")
    parser.add_argument("--retries", type=int, default=3,
                        help="Maksimal percobaan per baris (default 3)")
    parser.add_argument("--send-timeout", type=int, default=60,
                        help="Batas tunggu pengiriman selesai, detik (default 60)")
    parser.add_argument("--bot-name", default="PDRB-Catatan-Python",
                        help="Nama bot untuk notifikasi (jika --notify)")
    parser.add_argument("--notify", action="store_true",
                        help="Kirim log ke message.mkharis.my.id")
    parser.add_argument("--browser", choices=["chromium", "firefox", "webkit"],
                        default="chromium")
    parser.add_argument("--headless", action="store_true",
                        help="Jalankan browser tanpa tampilan")
    parser.add_argument("--no-toggle-anomali", action="store_true",
                        help="Jangan ubah switch anomali")
    parser.add_argument("--reset", action="store_true",
                        help="Abaikan progress file dan mulai dari --start/1")

    args = parser.parse_args()

    if args.retries < 1:
        parser.error("--retries minimal 1")
    if args.send_timeout < 1:
        parser.error("--send-timeout minimal 1")
    if args.limit is not None and args.limit < 1:
        parser.error("--limit minimal 1")

    rows = read_csv(args.csv)
    total = len(rows)

    try:
        for row in rows:
            target_url(row)
    except Exception as exc:
        raise SystemExit(f"URL tidak valid: {exc}") from exc

    progress_file = progress_path(args.csv)
    saved = None if args.reset else load_progress(progress_file)

    if args.start is not None:
        start = args.start
    elif saved and isinstance(saved.get("next"), int):
        if saved["next"] > total:
            log("Semua baris sudah selesai menurut progress file.")
            log("Gunakan --start <baris> untuk mengulang, atau --reset.")
            return
        start = saved["next"]
    else:
        start = 1

    if start < 1 or start > total:
        parser.error(f"--start harus antara 1 dan {total}")

    end = total if args.limit is None else min(total, start - 1 + args.limit)

    log(f"CSV: {args.csv}")
    log(f"Baris: {start}..{end} dari {total}")
    log(f"Retries: {args.retries} | Toggle anomali: {not args.no_toggle_anomali}")
    log(
        "Relogin setiap: "
        f"{RELOGIN_EVERY_N_ROWS if RELOGIN_EVERY_N_ROWS > 0 else 'tidak pernah'}"
        " baris"
    )

    check_url = target_url(rows[0])

    # playwright-stealth 2.x: terapkan stealth ke semua page/context.
    stealth = Stealth(navigator_languages_override=("id-ID", "id"))

    if RELOGIN_EVERY_N_ROWS < 0:
        parser.error("RELOGIN_EVERY_N_ROWS tidak boleh negatif")

    with stealth.use_sync(sync_playwright()) as playwright:
        browser = None
        context = None
        page = None

        ok = 0
        failed = 0
        skipped = 0

        try:
            browser, context, page = open_session(
                playwright, args, check_url
            )
            rows_since_login = 0

            for index in range(start - 1, end):
                if (
                    RELOGIN_EVERY_N_ROWS > 0
                    and rows_since_login >= RELOGIN_EVERY_N_ROWS
                ):
                    log("")
                    log(
                        "Menutup browser dan login ulang setelah "
                        f"{rows_since_login} baris..."
                    )
                    notify(
                        args,
                        f"RELOGIN setelah {rows_since_login} baris",
                    )

                    try:
                        if context is not None:
                            context.close()
                    except Exception:
                        pass
                    try:
                        if browser is not None:
                            browser.close()
                    except Exception:
                        pass

                    browser, context, page = open_session(
                        playwright, args, check_url
                    )
                    rows_since_login = 0

                row = rows[index]
                log("")
                log(f"[{index + 1}/{total}] {row['name']}")
                notify(args, f"Baris {index + 1}/{total}: {row['name']} - mulai")

                row_state = {"sent": False}
                result = process_row_with_retry(page, row, args, row_state)
                rows_since_login += 1

                if result is True:
                    ok += 1
                    status = "success"
                elif result is None:
                    skipped += 1
                    status = "skipped"
                else:
                    failed += 1
                    status = "failed"

                save_progress(
                    progress_file,
                    index + 2,
                    row["name"],
                    status,
                )
                notify(
                    args,
                    f"{status.upper()} baris "
                    f"{index + 1}/{total}: {row['name']}",
                )

        except SendIncomplete as exc:
            log(f"\nBERHENTI: {exc}")
            log(
                "Baris ini belum ditandai selesai. Periksa status di FASIH "
                "sebelum melanjutkan dengan --start."
            )
        except KeyboardInterrupt:
            log("\nDihentikan oleh pengguna. Progress tersimpan.")
        finally:
            try:
                if context is not None:
                    context.close()
            except Exception:
                pass
            try:
                if browser is not None:
                    browser.close()
            except Exception:
                pass

        log("")
        log(
            f"Selesai. Sukses: {ok}, dilewati: {skipped}, gagal: {failed}."
        )
        if failed:
            log(
                "Baris gagal bisa diulang dengan --start <baris> "
                "atau edit progress file."
            )


if __name__ == "__main__":
    main()
