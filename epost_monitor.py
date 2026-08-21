#!/usr/bin/env python3
"""
epost_monitor.py  —  E-Post Mail Server 配送監視 Windowsサービス

【設計方針】
  - inlog をマスターとして扱い、outlocallog の欠損を許容する
  - outlocallog に証跡がなければ senderlog でフォールバック
  - 真の配送異常のみアラートを発報する（誤報を排除）

【ログファイル命名規則】
  YYMMDD.log  例: 260529.log
  <LOG_DIR>/<種別>/260529.log

【Windowsサービスとして登録する手順】
  pip install pywin32
  python epost_monitor.py install   # サービス登録
  python epost_monitor.py start     # サービス開始
  python epost_monitor.py stop      # サービス停止
  python epost_monitor.py remove    # サービス削除

【直接起動する場合】
  python epost_monitor.py debug     # フォアグラウンド実行（動作確認用）
"""

import ctypes
import csv
import io
import logging
import logging.handlers
import msvcrt
import os
import re
import socket
import subprocess
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from enum import Enum
from pathlib import Path
from typing import Optional

# pywin32 —— サービス登録に必要。pip install pywin32
import servicemanager
import win32event
import win32service
import win32serviceutil


# ═══════════════════════════════════════════════════════════════
# 設定
# ═══════════════════════════════════════════════════════════════

class Config:
    # ── E-Postログベースディレクトリ ────────────────────────
    LOG_DIR             = r"C:\mail"

    # ── ホスト名サブディレクトリ ─────────────────────────────
    # 実パス: <LOG_DIR>/<kind>/<LOG_HOST>/<YYMMDD>.log
    # 例: C:\mail\inlog\WIN-PC09LDT1AUJ\260605.log
    LOG_HOST            = "WIN-PC09LDT1AUJ"

    # ── 監視対象ローカルドメイン（複数指定可）───────────────
    LOCAL_DOMAINS       = ["logger.jp"]

    # ── senderlog反映待ち猶予秒数 ────────────────────────────
    # EPSTDSのリトライ間隔より長く設定すること
    CHECK_DELAY_SEC     = 180  # EPSTDSリトライ間隔120秒 + 余裕60秒

    # ── ポーリング間隔（秒）─────────────────────────────────
    POLL_INTERVAL_SEC   = 60

    # ── 監視方式 ─────────────────────────────────────────
    # True: ログファイル単位の更新遅延だけを見る（高流量向け・低負荷）
    # False: 個別メールIDを追跡する（詳細調査用・高流量時は重い）
    LOG_FILE_MONITOR_ONLY = True
    LOG_FILE_MONITOR_KINDS = [
        "acceptlog",
        "receivelog",
        "inlog",
        "outlocallog",
        "senderlog",
    ]

    # ── ログ更新直後の読み取り待避秒数 ─────────────────────
    # メールサーバのログ確実反映処理と競合しないよう、更新直後は触らない。
    LOG_STABLE_DELAY_SEC = 5

    # ── 更新中ログの末尾保護領域 ─────────────────────────
    # 更新が止まらないログでも、末尾の書き込み中領域を残して古い部分だけ読む。
    LOG_READ_SAFETY_MARGIN_BYTES = 64 * 1024

    # ── リカバリ再スキャンの最大読み取り量 ─────────────────
    # サーバ側ログ書き込みへの排他影響を抑えるため、全文再スキャンは避ける。
    RESCAN_MAX_BYTES    = 1 * 1024 * 1024   # 1 MB
    RESCAN_MAX_PER_CYCLE = 20

    # ── ログ書き込み排他待ち疑いの監視閾値 ───────────────
    LOG_WRITE_LAG_WARN_SEC  = 120
    LOG_WRITE_LAG_ALERT_SEC = 300

    # ── メールサーバ本体ヘルスチェック ───────────────────
    SMTP_HEALTH_HOST        = "192.168.1.101"
    SMTP_HEALTH_PORT        = 25
    SMTP_HEALTH_TIMEOUT_SEC = 5
    SMTP_HEALTH_SLOW_MS     = 3000
    ENABLE_SMTP_HEALTH      = True
    ENABLE_SERVICE_HEALTH   = False
    ENABLE_PROCESS_HEALTH   = False

    # サービス名または表示名に含まれる文字列（EPostMonitor自身は除外）
    MAIL_SERVICE_PATTERNS   = ["E-Post", "EPOST", "EPSTDS"]

    # tasklist の ImageName に含まれる文字列
    MAIL_PROCESS_PATTERNS   = ["EPOST", "EPSTDS"]

    # ── 処理済みレコードの保持期間（日）────────────────────
    RECORD_TTL_DAYS     = 2
    EVICT_INTERVAL_SEC  = 3600

    # ── モニタ自身の負荷制御・診断 ───────────────────────
    # 最新ログでは通常重いサイクルが20-24秒程度だったため、余裕を見て設定。
    MONITOR_SLOW_WARN_SEC  = 45
    MONITOR_SLOW_ALERT_SEC = 120

    # inbox実ファイル確認は最も重い処理なので、低負荷側に倒す。
    INBOX_CHECK_MAX_PER_CYCLE = 100
    INBOX_RECHECK_INTERVAL_SEC = 300

    # SMTP/サービス/プロセス確認は毎分ではなく5分ごとに行う。
    HEALTH_CHECK_INTERVAL_SEC = 300

    # ── アラートログ出力先 ───────────────────────────────────
    ALERT_LOG_PATH      = r"C:\mail\monitor_alert.log"

    # ── デーモン動作ログ出力先 ───────────────────────────────
    DAEMON_LOG_PATH     = r"C:\mail\monitor_daemon.log"
    # 通常運用ではINFO以上のみ出力する。個別IDの追跡が必要な時だけDEBUGへ変更する。
    DAEMON_LOG_LEVEL    = logging.INFO

    # ── inboxフォルダ（ファイル実体確認用）────────────────────
    # C:\mail\inbox\<ユーザ名>\BxxxxxxX.MSG の1階層のみ検索
    INBOX_DIR           = r"C:\mail\inbox"

    # ── 起動時の読み込み範囲（分）────────────────────────────
    # 再起動時に過去ログを大量読み込みしてメモリが膨らむのを防ぐ。
    # 起動時はこの時間以内のログのみ対象とする。
    STARTUP_LOOKBACK_MIN = 10

    # ── ログローテーション ───────────────────────────────────
    LOG_MAX_BYTES       = 10 * 1024 * 1024   # 10 MB
    LOG_BACKUP_COUNT    = 5

    # ── Windowsサービス定義 ──────────────────────────────────
    SVC_NAME            = "EPostMonitor"
    SVC_DISPLAY_NAME    = "E-Post 配送監視サービス"
    SVC_DESCRIPTION     = "E-Post Mail Server の配送ログを監視し、異常をアラートログに記録します."


# ═══════════════════════════════════════════════════════════════
# データ構造
# ═══════════════════════════════════════════════════════════════

class DeliveryStatus(Enum):
    PENDING        = "pending"        # 判定中
    DELIVERED      = "delivered"      # outlocallog で配送確認済み（正常）
    DELIVERED_LATE = "delivered_late" # outlocallog なし・senderlog 成功（遅延のみ）
    LOG_MISSING    = "log_missing"    # senderlog にも証跡なし・ログ欠損のみ
    ALERT          = "alert"          # 真の配送異常（実損）
    RECV_ALERT     = "recv_alert"     # inbox未着信（受領未完了）


@dataclass
class Recipient:
    address: str


@dataclass
class MailRecord:
    message_id: str
    domain:     str
    timestamp:  datetime
    sender:     str
    recipients: list[Recipient]
    delivery:   dict[str, DeliveryStatus] = field(default_factory=dict)
    log_write_lag_warn_logged: bool = False
    log_write_lag_alert_logged: bool = False

    def __post_init__(self):
        for r in self.recipients:
            self.delivery[r.address] = DeliveryStatus.PENDING

    def has_alert(self) -> bool:
        return any(s == DeliveryStatus.ALERT for s in self.delivery.values())

    def is_all_settled(self) -> bool:
        return all(s != DeliveryStatus.PENDING for s in self.delivery.values())


@dataclass
class SenderLogEntry:
    message_id:     str
    success:        bool
    new_message_id: Optional[str] = None


# ─── acceptlog/receivelog 突き合わせ用 ──────────────────────

@dataclass
class AcceptRecord:
    message_id:         str        # B0000117827 （ドメイン部なし）
    timestamp:          datetime
    status:             str        # "ok" または "abort"
    inbox_seen:         bool = False   # C:\mail\inbox\*\BxxxxxxX.MSG が存在したか
    recv_354_seen:      bool = False   # receivelog に354行が存在したか（欠損記録用）
    recv_missing_logged: bool = False  # recv_missing を既にDEBUG出力済みか
    recv_alert_logged: bool = False    # RECV_ALERT を既にWARNING出力済みか
    log_write_lag_warn_logged: bool = False
    log_write_lag_alert_logged: bool = False
    next_inbox_check_at: datetime = field(default_factory=lambda: datetime.min)
    last_inbox_check_at: datetime = field(default_factory=lambda: datetime.min)


@dataclass
class CycleStats:
    inlog_records: int = 0
    accept_records: int = 0
    recv_354: int = 0
    outlocal_delivered: int = 0
    senderlog_delivered: int = 0
    senderlog_alert: int = 0
    inbox_checked: int = 0
    inbox_seen: int = 0
    recv_missing: int = 0
    recv_alert: int = 0
    finalized_late: int = 0
    finalized_log_missing: int = 0
    finalized_alert: int = 0
    inbox_deferred: int = 0
    rescan_recv: int = 0
    rescan_sender: int = 0
    rescan_deferred: int = 0
    lag_accept_warn: int = 0
    lag_accept_alert: int = 0
    lag_delivery_warn: int = 0
    lag_delivery_alert: int = 0
    log_file_ok: int = 0
    log_file_idle: int = 0
    log_file_warn: int = 0
    log_file_alert: int = 0
    log_file_missing: int = 0


@dataclass
class LogFileStatus:
    kind: str
    path: Path
    exists: bool
    size: int = 0
    mtime_lag_sec: Optional[int] = None
    line_lag_sec: Optional[int] = None
    latest_line_ts: Optional[datetime] = None
    previous_size: Optional[int] = None
    size_changed: bool = False
    level: str = "missing"


# ═══════════════════════════════════════════════════════════════
# Win32 共有モードファイル読み込み
# ═══════════════════════════════════════════════════════════════
#
# Windowsは fopen() 等でファイルを開く際、デフォルトで他プロセスの
# 書き込みをブロックするロックが掛かる場合がある。
# EPSTDSが書き込み中のログファイルを読む際に PermissionError が
# 発生しないよう、CreateFileW で FILE_SHARE_WRITE を明示して開く。

_kernel32 = ctypes.windll.kernel32
_kernel32.CreateFileW.restype = ctypes.c_void_p
_kernel32.CreateFileW.argtypes = (
    ctypes.c_wchar_p,
    ctypes.c_uint32,
    ctypes.c_uint32,
    ctypes.c_void_p,
    ctypes.c_uint32,
    ctypes.c_uint32,
    ctypes.c_void_p,
)
_kernel32.CloseHandle.argtypes = (ctypes.c_void_p,)

GENERIC_READ        = 0x80000000
FILE_SHARE_READ     = 0x00000001
FILE_SHARE_WRITE    = 0x00000002   # ← EPSTDS書き込み中でも読める
FILE_SHARE_DELETE   = 0x00000004   # ローテーション時のrename/deleteを妨げない
OPEN_EXISTING       = 3
INVALID_HANDLE      = ctypes.c_void_p(-1).value   # INVALID_HANDLE_VALUE (Win32)


def _open_shared(path: Path) -> Optional[io.TextIOWrapper]:
    """
    FILE_SHARE_WRITE を指定して UTF-8 テキストとして開く。
    失敗時は None を返す（PermissionError を raise しない）。
    """
    handle = _kernel32.CreateFileW(
        str(path),
        GENERIC_READ,
        FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
        None,
        OPEN_EXISTING,
        0,
        None,
    )
    if handle in (None, INVALID_HANDLE):
        return None

    # Win32 HANDLE → C ランタイム fd → Python ファイルオブジェクト
    try:
        fd = msvcrt.open_osfhandle(handle, os.O_RDONLY)
    except OSError:
        _kernel32.CloseHandle(handle)
        return None

    return io.open(fd, mode='r', encoding='utf-8', errors='replace')


def _seek_near_tail(fobj: io.TextIOWrapper, path: Path,
                    max_bytes: int) -> bool:
    """
    ファイル末尾から max_bytes 以内へ移動する。
    移動した場合は途中行を1行捨て、次の完全な行から読む。
    """
    if max_bytes <= 0:
        return True
    try:
        file_size = path.stat().st_size
        if file_size <= max_bytes:
            return True
        fobj.seek(file_size - max_bytes)
        fobj.readline()
        return True
    except OSError:
        return False


def _is_stable_for_read(stat_result, stable_delay_sec: int) -> bool:
    """更新直後のログファイルを読まず、サーバ側の排他区間を避ける。"""
    if stable_delay_sec <= 0:
        return True
    return (time.time() - stat_result.st_mtime) >= stable_delay_sec


# ═══════════════════════════════════════════════════════════════
# ログファイルパス解決
# ═══════════════════════════════════════════════════════════════

def log_path(log_dir: str, kind: str, dt: datetime,
             host: str = "") -> Path:
    """
    kind : "inlog" | "outlocallog" | "senderlog"
    形式 : <LOG_DIR>/<kind>/<host>/YYMMDD.log
    例   : C:\\mail\\inlog\\WIN-PC09LDT1AUJ\\260605.log
    host が空の場合はサブディレクトリなし（後方互換）
    """
    base = Path(log_dir) / kind
    if host:
        base = base / host
    return base / dt.strftime("%y%m%d.log")


# ═══════════════════════════════════════════════════════════════
# パーサ
# ═══════════════════════════════════════════════════════════════

# ── inlog ────────────────────────────────────────────────────
# <B0000056477@dns.san-sho.co.jp> [08/May/2026:15:20:01] src_ip src_host from rcpt...
_INLOG_RE    = re.compile(
    r'<(?P<msgid>B\d+@[\w.\-]+)>\s+'
    r'\[(?P<ts>[^\]]+)\]\s+'
    r'\S+\s+\S+\s+'          # src_ip  src_host
    r'(?P<from>\S+)\s+'
    r'(?P<rcpts>.+)$'
)
_INLOG_TS    = "%d/%b/%Y:%H:%M:%S"


def parse_inlog_line(line: str) -> Optional[MailRecord]:
    m = _INLOG_RE.match(line.strip())
    if not m:
        return None
    raw_id = m.group('msgid')
    try:
        ts = datetime.strptime(m.group('ts'), _INLOG_TS)
    except ValueError:
        return None
    rcpts = [Recipient(a) for a in m.group('rcpts').split() if a]
    return MailRecord(
        message_id = raw_id.split('@')[0],
        domain     = raw_id.split('@')[1],
        timestamp  = ts,
        sender     = m.group('from'),
        recipients = rcpts,
    )


# ── outlocallog ──────────────────────────────────────────────
# B0000056477@dns.san-sho.co.jp sent on [...] to IP from addr to addr
_OUTLOCAL_RE = re.compile(
    r'(?P<msgid>B\d+)@[\w.\-]+\s+sent on\s+\[[^\]]+\]\s+'
    r'to\s+\S+\s+from\s+\S+\s+to\s+(?P<to>\S+)'
)


def parse_outlocal_line(line: str) -> Optional[tuple[str, str]]:
    """(message_id, to_address) を返す"""
    m = _OUTLOCAL_RE.match(line.strip())
    if not m:
        return None
    return m.group('msgid'), m.group('to')


# ── senderlog ────────────────────────────────────────────────
# ブロック構造: [HH:MM:SS:mmm] [BxxxxxxxID(-枝番)?] ...
_SENDER_ID_RE   = re.compile(r'\[(?P<msgid>B\d+)(?:[-\w]+)?\]')
_SENDER_354_RE  = re.compile(r'354 Start mail input;id <(?P<newid>B\d+)>')
_SENDER_250_RE  = re.compile(r'250 2\.0\.0 Message received ok')
_SENDER_FAIL_RE = re.compile(r'X_MoveFile\(.+?\) Failed')


def parse_senderlog(lines: list[str]) -> dict[str, SenderLogEntry]:
    """message_id → SenderLogEntry"""
    results: dict[str, SenderLogEntry] = {}
    cur_id:  Optional[str] = None
    new_id:  Optional[str] = None
    failed       = False
    success_seen = False

    def _flush():
        nonlocal cur_id, new_id, failed, success_seen
        if cur_id and (success_seen or failed):
            results[cur_id] = SenderLogEntry(
                message_id     = cur_id,
                success        = success_seen and not failed,
                new_message_id = new_id,
            )
        cur_id = new_id = None
        failed = success_seen = False

    for line in lines:
        id_m = _SENDER_ID_RE.search(line)
        if id_m:
            found = id_m.group('msgid')
            if cur_id and found != cur_id:
                _flush()
            cur_id = found
        if _SENDER_FAIL_RE.search(line):
            failed = True
        if _SENDER_250_RE.search(line):
            success_seen = True
        m354 = _SENDER_354_RE.search(line)
        if m354:
            new_id = m354.group('newid')

    _flush()
    return results


# ── acceptlog ────────────────────────────────────────────────
# [05/Jun/2026:13:43:41], (logger.jp), 192.168.1.101[192.168.1.101], user@addr, <B0000117827>, ok
_ACCEPT_RE = re.compile(
    r'\[(?P<ts>[^\]]+)\],\s*'
    r'\([^)]+\),\s*'           # (domain)
    r'\S+,\s*'                 # IP[IP]
    r'\S+,\s*'                 # from@addr  ※カンマ後スペースなしの場合あり
    r'<(?P<msgid>B\d+)>,\s*'
    r'(?P<status>ok|abort)'
)
_ACCEPT_TS = "%d/%b/%Y:%H:%M:%S"


def parse_accept_line(line: str) -> Optional[AcceptRecord]:
    """acceptlog 1行 → AcceptRecord（ok/abort のみ対象）"""
    m = _ACCEPT_RE.match(line.strip())
    if not m:
        return None
    try:
        ts = datetime.strptime(m.group('ts'), _ACCEPT_TS)
    except ValueError:
        return None
    return AcceptRecord(
        message_id = m.group('msgid'),
        timestamp  = ts,
        status     = m.group('status'),
    )


# ── receivelog ───────────────────────────────────────────────
# ログ欠損の記録用。アラート判定には使用しない。
# [05/Jun/2026:13:43:41], 0048bf00, 354 Start mail input;id <B0000117827> end with ...
_RECV_354_RE = re.compile(r'354 Start mail input;id <(?P<msgid>B\d+)>')


def parse_recv_ids(lines: list[str]) -> set[str]:
    """receivelog の新規行から354確認済みメッセージIDセットを返す"""
    ids: set[str] = set()
    for line in lines:
        m = _RECV_354_RE.search(line)
        if m:
            ids.add(m.group('msgid'))
    return ids


_RECV_TS_RE = re.compile(r'\[(?P<ts>\d{2}/[A-Za-z]{3}/\d{4}:\d{2}:\d{2}:\d{2})\]')
_OUTLOCAL_TS_RE = re.compile(r'sent on\s+\[(?P<ts>[^\]]+)\]')
_SENDER_TIME_RE = re.compile(r'\[(?P<time>\d{2}:\d{2}:\d{2})(?::\d{1,3})?\]')


def _parse_log_line_timestamp(kind: str, line: str,
                              file_dt: datetime) -> Optional[datetime]:
    text = line.strip()
    if not text:
        return None
    if kind == "acceptlog":
        rec = parse_accept_line(text)
        return rec.timestamp if rec is not None else None
    if kind == "inlog":
        rec = parse_inlog_line(text)
        return rec.timestamp if rec is not None else None
    if kind == "receivelog":
        m = _RECV_TS_RE.search(text)
        if not m:
            return None
        try:
            return datetime.strptime(m.group("ts"), _ACCEPT_TS)
        except ValueError:
            return None
    if kind == "outlocallog":
        m = _OUTLOCAL_TS_RE.search(text)
        if not m:
            return None
        for fmt in (_INLOG_TS, _ACCEPT_TS):
            try:
                return datetime.strptime(m.group("ts"), fmt)
            except ValueError:
                continue
        return None
    if kind == "senderlog":
        m = _SENDER_TIME_RE.search(text)
        if not m:
            return None
        try:
            tm = datetime.strptime(m.group("time"), "%H:%M:%S").time()
        except ValueError:
            return None
        return datetime.combine(file_dt.date(), tm)
    return None


def _read_tail_lines(path: Path, max_bytes: int = 64 * 1024) -> list[str]:
    fobj = _open_shared(path)
    if fobj is None:
        return []
    try:
        if not _seek_near_tail(fobj, path, max_bytes):
            return []
        return fobj.readlines()
    except OSError:
        return []
    finally:
        fobj.close()


# ── inbox ファイル実体確認 ───────────────────────────────────

# receivelog の354行フォーマット:
# 354 Start mail input;id <B0000832733> end with <CRLF>.<CRLF>
# INBOX内MSGファイルの Received: ヘッダフォーマット:
# Received: ... with ESMTP id <B0000832733@logger.jp>;
# いずれも "id <BxxxxxxX" を含むため、この形式で厳密に検索する
_INBOX_ID_PATTERN_1 = "id <{msg_id}>"    # receivelog形式（ドメインなし）
_INBOX_ID_PATTERN_2 = "id <{msg_id}@"    # Received:ヘッダ形式（ドメインあり）


def _search_inbox_subdir(inbox_subdir: Path, message_id: str,
                         since: datetime) -> bool:
    """
    INBOX サブフォルダ内の MSG ファイルを更新時刻でフィルタして
    中身から message_id を厳密に検索する。

    検索パターン:
      "id <BxxxxxxX>"  （receivelogの354行フォーマット）
      "id <BxxxxxxX@"  （Received:ヘッダのフォーマット）
    単純な message_id の部分一致は誤検出の原因になるため使用しない。
    """
    pat1 = _INBOX_ID_PATTERN_1.format(msg_id=message_id)
    pat2 = _INBOX_ID_PATTERN_2.format(msg_id=message_id)
    since_ts = since.timestamp()
    try:
        entries = list(inbox_subdir.iterdir())
    except OSError:
        return False
    for entry in entries:
        if not entry.is_file():
            continue
        if not entry.name.upper().endswith('.MSG'):
            continue
        try:
            if entry.stat().st_mtime < since_ts:
                continue
        except OSError:
            continue
        try:
            fobj = _open_shared(entry)
            if fobj is None:
                continue
            with fobj as f:
                head = f.read(4096)
            if pat1 in head or pat2 in head:
                return True
        except (OSError, UnicodeDecodeError):
            continue
    return False


def inbox_msg_exists(inbox_dir: str, message_id: str,
                     since: Optional[datetime] = None) -> bool:
    """
    Message-ID に対応する MSG ファイルが inbox に存在するか確認。

    確認順序:
      1. <inbox>/<user>/BxxxxxxX.MSG  （直下・ファイル名で照合・高速）
      2. <inbox>/<user>/INBOX/*.MSG   （サブフォルダ・中身を厳密検索）

    since を指定すると INBOX サブフォルダの検索を更新時刻でフィルタする。
    """
    target = f"{message_id}.MSG"
    base   = Path(inbox_dir)
    try:
        if not base.exists():
            return False
        user_dirs = [p for p in base.iterdir() if p.is_dir()]
    except OSError:
        return False

    for user_dir in user_dirs:
        # ── 直下: ファイル名で照合（高速）──────────────
        try:
            if (user_dir / target).exists():
                return True
        except OSError:
            continue

    # ── INBOX サブフォルダ: 中身を厳密検索（直下で見つからない場合）──
    # 直下で見つからない場合のみINBOX検索を行う（パフォーマンス最適化）
    for user_dir in user_dirs:
        inbox_sub = user_dir / "INBOX"
        try:
            has_inbox_subdir = inbox_sub.is_dir()
        except OSError:
            continue
        if has_inbox_subdir:
            if _search_inbox_subdir(inbox_sub, message_id,
                                    since or datetime.min):
                return True

    return False


# ═══════════════════════════════════════════════════════════════
# TailReader  —  差分読み込み・ローテーション対応
# ═══════════════════════════════════════════════════════════════

class TailReader:
    """
    ポーリングごとに新規行だけ返す。
    ファイルが縮小（ローテーション）したら先頭から読み直す。
    読み込みには _open_shared() を使用し、EPSTDS書き込みと競合しない。
    """

    def __init__(self, stable_delay_sec: int = 0,
                 safety_margin_bytes: int = 0):
        self._offsets: dict[str, int] = {}
        self._stable_delay_sec = stable_delay_sec
        self._safety_margin_bytes = max(0, safety_margin_bytes)

    def read_new_lines(self, path: Path) -> list[str]:
        key = str(path)
        try:
            stat_result = path.stat()
            file_size = stat_result.st_size
            if _is_stable_for_read(stat_result, self._stable_delay_sec):
                readable_size = file_size
            else:
                readable_size = max(0, file_size - self._safety_margin_bytes)
        except OSError:
            return []

        offset    = self._offsets.get(key, 0)

        # ファイルが縮小 → ローテーション発生 → 先頭から
        if file_size < offset:
            offset = 0

        if readable_size <= offset:
            return []

        fobj = _open_shared(path)
        if fobj is None:
            return []   # 一時的にアクセスできない場合は次回に持ち越す

        try:
            fobj.seek(offset)
            data = fobj.read(readable_size - offset)
            last_newline = max(data.rfind('\n'), data.rfind('\r'))
            if last_newline < 0:
                return []
            complete = data[:last_newline + 1]
            fobj.seek(offset)
            fobj.read(len(complete))
            self._offsets[key] = fobj.tell()
        finally:
            fobj.close()

        return complete.splitlines(True)


# ═══════════════════════════════════════════════════════════════
# HealthMonitor  —  メールサーバ本体の生存監視
# ═══════════════════════════════════════════════════════════════

_SERVICE_STATES = {
    win32service.SERVICE_STOPPED: "STOPPED",
    win32service.SERVICE_START_PENDING: "START_PENDING",
    win32service.SERVICE_STOP_PENDING: "STOP_PENDING",
    win32service.SERVICE_RUNNING: "RUNNING",
    win32service.SERVICE_CONTINUE_PENDING: "CONTINUE_PENDING",
    win32service.SERVICE_PAUSE_PENDING: "PAUSE_PENDING",
    win32service.SERVICE_PAUSED: "PAUSED",
}


class HealthMonitor:

    def __init__(self, cfg: Config, logger: logging.Logger):
        self.cfg = cfg
        self.logger = logger
        self._last_process_pids: dict[str, str] = {}

    def check_all(self):
        if self.cfg.ENABLE_SMTP_HEALTH:
            self._check_smtp()
        if self.cfg.ENABLE_SERVICE_HEALTH:
            self._check_services()
        if self.cfg.ENABLE_PROCESS_HEALTH:
            self._check_processes()

    def _check_smtp(self):
        host = self.cfg.SMTP_HEALTH_HOST
        port = self.cfg.SMTP_HEALTH_PORT
        start = time.monotonic()
        try:
            with socket.create_connection(
                (host, port),
                timeout=self.cfg.SMTP_HEALTH_TIMEOUT_SEC,
            ):
                pass
            elapsed_ms = int((time.monotonic() - start) * 1000)
            if elapsed_ms >= self.cfg.SMTP_HEALTH_SLOW_MS:
                self.logger.warning(
                    "SMTP_HEALTH|slow|host=%s|port=%d|connect_ms=%d",
                    host, port, elapsed_ms)
            else:
                self.logger.info(
                    "SMTP_HEALTH|ok|host=%s|port=%d|connect_ms=%d",
                    host, port, elapsed_ms)
        except OSError as exc:
            elapsed_ms = int((time.monotonic() - start) * 1000)
            self.logger.error(
                "SMTP_HEALTH|fail|host=%s|port=%d|connect_ms=%d|error=%s",
                host, port, elapsed_ms, exc)

    def _check_services(self):
        patterns = [p.upper() for p in self.cfg.MAIL_SERVICE_PATTERNS]
        matches = []
        scm = None
        try:
            scm = win32service.OpenSCManager(
                None, None, win32service.SC_MANAGER_ENUMERATE_SERVICE)
            services = win32service.EnumServicesStatus(
                scm,
                win32service.SERVICE_WIN32,
                win32service.SERVICE_STATE_ALL,
            )
            for name, display_name, status in services:
                if name == self.cfg.SVC_NAME:
                    continue
                haystack = f"{name} {display_name}".upper()
                if not any(pattern in haystack for pattern in patterns):
                    continue
                state = _SERVICE_STATES.get(status[1], str(status[1]))
                matches.append((name, display_name, state))
        except Exception as exc:
            self.logger.error("SERVICE_HEALTH|error|error=%s", exc)
            return
        finally:
            if scm is not None:
                win32service.CloseServiceHandle(scm)

        if not matches:
            self.logger.warning(
                "SERVICE_HEALTH|not_found|patterns=%s",
                self.cfg.MAIL_SERVICE_PATTERNS)
            return

        for name, display_name, state in matches:
            if state == "RUNNING":
                self.logger.info(
                    "SERVICE_HEALTH|ok|name=%s|display=%s|state=%s",
                    name, display_name, state)
            else:
                self.logger.error(
                    "SERVICE_HEALTH|fail|name=%s|display=%s|state=%s",
                    name, display_name, state)

    def _check_processes(self):
        patterns = [p.upper() for p in self.cfg.MAIL_PROCESS_PATTERNS]
        try:
            result = subprocess.run(
                ["tasklist", "/fo", "csv", "/nh"],
                capture_output=True,
                text=True,
                encoding="mbcs",
                errors="replace",
                timeout=10,
                check=False,
            )
        except Exception as exc:
            self.logger.error("PROCESS_HEALTH|error|error=%s", exc)
            return

        if result.returncode != 0:
            self.logger.error(
                "PROCESS_HEALTH|error|returncode=%d|stderr=%s",
                result.returncode, result.stderr.strip())
            return

        matches = []
        current_pids: dict[str, str] = {}
        for row in csv.reader(result.stdout.splitlines()):
            if len(row) < 2:
                continue
            image_name = row[0]
            pid = row[1]
            if any(pattern in image_name.upper() for pattern in patterns):
                matches.append(f"{image_name}:{pid}")
                current_pids[image_name] = pid

        if matches:
            for image_name, pid in current_pids.items():
                old_pid = self._last_process_pids.get(image_name)
                if old_pid is not None and old_pid != pid:
                    self.logger.warning(
                        "PROCESS_RESTARTED|name=%s|old_pid=%s|new_pid=%s",
                        image_name, old_pid, pid)
            self._last_process_pids = current_pids
            self.logger.info(
                "PROCESS_HEALTH|ok|matches=%s",
                ",".join(matches))
        else:
            self._last_process_pids = {}
            self.logger.warning(
                "PROCESS_HEALTH|not_found|patterns=%s",
                self.cfg.MAIL_PROCESS_PATTERNS)


# ═══════════════════════════════════════════════════════════════
# LogFileLagMonitor  —  ログファイル単位の低負荷遅延監視
# ═══════════════════════════════════════════════════════════════

class LogFileLagMonitor:

    _EXPECTED_GROUPS = (
        frozenset(("acceptlog", "receivelog")),
        frozenset(("inlog", "outlocallog", "senderlog")),
    )

    def __init__(self, cfg: Config, logger: logging.Logger):
        self.cfg = cfg
        self.logger = logger
        self._last_sizes: dict[str, int] = {}

    def check_all(self, now: datetime, stats: CycleStats) -> list[LogFileStatus]:
        statuses = [
            self._check_one(kind, now)
            for kind in self.cfg.LOG_FILE_MONITOR_KINDS
        ]
        active_groups = self._active_groups(statuses)
        for status in statuses:
            self._classify_status(status, active_groups)
            if status.level == "ok":
                stats.log_file_ok += 1
            elif status.level == "idle":
                stats.log_file_idle += 1
            elif status.level == "warn":
                stats.log_file_warn += 1
            elif status.level == "alert":
                stats.log_file_alert += 1
            else:
                stats.log_file_missing += 1
        self._log_summary(statuses)
        return statuses

    def _check_one(self, kind: str, now: datetime) -> LogFileStatus:
        path = log_path(self.cfg.LOG_DIR, kind, now, self.cfg.LOG_HOST)
        if not path.exists():
            yesterday = log_path(
                self.cfg.LOG_DIR, kind, now - timedelta(days=1),
                self.cfg.LOG_HOST)
            if yesterday.exists():
                path = yesterday
            else:
                return LogFileStatus(kind=kind, path=path, exists=False)

        try:
            stat_result = path.stat()
        except OSError:
            return LogFileStatus(kind=kind, path=path, exists=False)

        mtime = datetime.fromtimestamp(stat_result.st_mtime)
        mtime_lag = max(0, int((now - mtime).total_seconds()))
        latest_line_ts = self._latest_line_timestamp(kind, path, now)
        line_lag = None
        if latest_line_ts is not None:
            line_lag = max(0, int((now - latest_line_ts).total_seconds()))
        previous_size = self._last_sizes.get(kind)
        size_changed = (
            previous_size is None or stat_result.st_size != previous_size
        )
        self._last_sizes[kind] = stat_result.st_size
        return LogFileStatus(
            kind=kind,
            path=path,
            exists=True,
            size=stat_result.st_size,
            mtime_lag_sec=mtime_lag,
            line_lag_sec=line_lag,
            latest_line_ts=latest_line_ts,
            previous_size=previous_size,
            size_changed=size_changed,
            level="ok",
        )

    def _active_groups(self, statuses: list[LogFileStatus]) -> set[frozenset[str]]:
        active_groups: set[frozenset[str]] = set()
        by_kind = {status.kind: status for status in statuses}
        for group in self._EXPECTED_GROUPS:
            if any(by_kind.get(kind) and by_kind[kind].size_changed
                   for kind in group):
                active_groups.add(group)
        return active_groups

    def _expected_group(self, kind: str) -> Optional[frozenset[str]]:
        for group in self._EXPECTED_GROUPS:
            if kind in group:
                return group
        return None

    def _classify_status(self, status: LogFileStatus,
                         active_groups: set[frozenset[str]]):
        if not status.exists:
            return
        if status.previous_size is None or status.size_changed:
            status.level = "ok"
            return
        expected_group = self._expected_group(status.kind)
        if expected_group is None or expected_group not in active_groups:
            status.level = "idle"
            return

        # line_lagは無通信でも伸びるため、警告判定には使わない。
        # 同じ期待グループの他ログが増えている周期に、このログだけ
        # 更新されない場合だけmtime_lagで「期待ログ停止」を判定する。
        mtime_lag = status.mtime_lag_sec or 0
        if mtime_lag >= self.cfg.LOG_WRITE_LAG_ALERT_SEC:
            status.level = "alert"
        elif mtime_lag >= self.cfg.LOG_WRITE_LAG_WARN_SEC:
            status.level = "warn"
        else:
            status.level = "ok"

    def _latest_line_timestamp(self, kind: str, path: Path,
                               now: datetime) -> Optional[datetime]:
        lines = _read_tail_lines(path)
        if not lines:
            return None
        file_dt = now
        try:
            file_dt = datetime.strptime(path.stem, "%y%m%d")
        except ValueError:
            pass
        for line in reversed(lines):
            ts = _parse_log_line_timestamp(kind, line, file_dt)
            if ts is not None:
                return ts
        return None

    def _log_summary(self, statuses: list[LogFileStatus]):
        parts = []
        worst = "ok"
        for status in statuses:
            if not status.exists:
                parts.append(f"{status.kind}=missing")
                worst = "alert"
                continue
            mlag = status.mtime_lag_sec
            llag = status.line_lag_sec
            parts.append(
                f"{status.kind}={status.level}:mtime_lag={mlag}s:"
                f"line_lag={llag if llag is not None else '-'}s:"
                f"size={status.size}")
            if status.level == "alert":
                worst = "alert"
            elif status.level == "warn" and worst != "alert":
                worst = "warn"

        message = "LOG_FILE_LAG_SUMMARY|" + "|".join(parts)
        if worst == "alert":
            self.logger.error(message)
        elif worst == "warn":
            self.logger.warning(message)
        else:
            self.logger.info(message)


# ═══════════════════════════════════════════════════════════════
# DeliveryChecker  —  判定エンジン
# ═══════════════════════════════════════════════════════════════

class DeliveryChecker:

    def __init__(self, cfg: Config, logger: logging.Logger):
        self.cfg     = cfg
        self.logger  = logger
        self.records: dict[str, MailRecord] = {}
        # acceptlog → AcceptRecord（受領突き合わせ用）
        self.accept_records: dict[str, AcceptRecord] = {}
        self._active_accept_ids: set[str] = set()
        self._active_delivery_ids: set[str] = set()
        self._recv_alert_ids: set[str] = set()
        self._alert_record_ids: set[str] = set()
        self._tail   = TailReader(
            cfg.LOG_STABLE_DELAY_SEC,
            cfg.LOG_READ_SAFETY_MARGIN_BYTES,
        )
        self._health = HealthMonitor(cfg, logger)
        self._log_file_monitor = LogFileLagMonitor(cfg, logger)
        # 起動時刻から STARTUP_LOOKBACK_MIN 分前を下限とする
        # これより古いログエントリは起動時の一括読み込みでスキップする
        self._startup_cutoff: datetime = (
            datetime.now() - timedelta(minutes=cfg.STARTUP_LOOKBACK_MIN)
        )
        self._last_evict_at = datetime.min
        self._last_health_at = datetime.min
        self.logger.info(
            "startup_cutoff: %s（過去%d分以内のログのみ読み込み）",
            self._startup_cutoff.strftime("%Y-%m-%d %H:%M:%S"),
            cfg.STARTUP_LOOKBACK_MIN,
        )

    # ── acceptlog 差分取り込み ────────────────────────────
    def _ingest_accept(self, dt: datetime, stats: CycleStats):
        path = log_path(self.cfg.LOG_DIR, "acceptlog", dt, self.cfg.LOG_HOST)
        for line in self._tail.read_new_lines(path):
            rec = parse_accept_line(line)
            if rec is None:
                continue
            # ok のみ監視（abort は正常拒絶なので対象外）
            if rec.status != "ok":
                continue
            # 起動時の一括読み込みでは startup_cutoff より古いエントリをスキップ
            if rec.timestamp < self._startup_cutoff:
                continue
            if rec.message_id not in self.accept_records:
                self.accept_records[rec.message_id] = rec
                self._active_accept_ids.add(rec.message_id)
                stats.accept_records += 1
                self.logger.debug("accept +%s ok", rec.message_id)

    # ── receivelog 差分取り込み（欠損記録用）────────────
    def _ingest_recv(self, dt: datetime, stats: CycleStats):
        """
        receivelogの354行を確認し recv_354_seen を記録する。
        アラート判定には使用しない。欠損をdaemon_logに残すための処理。
        """
        path  = log_path(self.cfg.LOG_DIR, "receivelog", dt, self.cfg.LOG_HOST)
        lines = self._tail.read_new_lines(path)
        if not lines:
            return
        recv_ids = parse_recv_ids(lines)
        for msg_id in recv_ids:
            rec = self.accept_records.get(msg_id)
            if rec is not None and not rec.recv_354_seen:
                rec.recv_354_seen = True
                stats.recv_354 += 1
                if self._is_accept_settled(rec):
                    self._active_accept_ids.discard(msg_id)
                self.logger.debug("recv   %s 354確認", msg_id)

    # ── inbox ファイル実体確認 ───────────────────────────
    def _rescan_recv(self, msg_id: str, now: datetime) -> bool:
        """
        receivelog をチャンク単位でスキャンして msg_id の354行が存在するか確認する。
        全文読み込みを避けてMemoryErrorを防止する。
        TailReader のオフセット競合で読み飛ばした場合のリカバリ用。
        """
        target  = f"<{msg_id}>"
        chunk   = 256 * 1024   # 256KB ずつ読む
        overlap = len(target)  # chunk境界をまたぐヒットを見逃さないための重複幅

        for dt in (now - timedelta(days=1), now):
            path = log_path(self.cfg.LOG_DIR, "receivelog", dt, self.cfg.LOG_HOST)
            try:
                stat_result = path.stat()
                if not _is_stable_for_read(
                    stat_result, self.cfg.LOG_STABLE_DELAY_SEC):
                    continue
            except OSError:
                continue
            fobj = _open_shared(path)
            if fobj is None:
                continue
            try:
                if not _seek_near_tail(fobj, path, self.cfg.RESCAN_MAX_BYTES):
                    continue
                prev_tail = ""
                while True:
                    block = fobj.read(chunk)
                    if not block:
                        break
                    # 前ブロック末尾と今ブロック先頭を結合してchunk境界をカバー
                    combined = prev_tail + block
                    if target in combined:
                        return True
                    prev_tail = block[-overlap:]
            except OSError:
                continue
            finally:
                fobj.close()
        return False

    def _rescan_sender(self, msg_id: str, now: datetime) -> Optional[bool]:
        """
        senderlog をチャンク単位でスキャンして msg_id の配送成否を確認する。
        全文読み込みを避けてMemoryErrorを防止する。
        TailReader のオフセット競合で読み飛ばした場合のリカバリ用。

        戻り値:
          True  → 配送成功（250 2.0.0 Message received ok.）
          False → 配送失敗（X_MoveFile Failed）
          None  → 証跡なし
        """
        target_re    = re.compile(rf'\[{re.escape(msg_id)}(?:[-\w]+)?\]')
        _other_id_re = re.compile(r'\[(B\d+)(?:[-\w]+)?\]')
        chunk        = 256 * 1024   # 256KB ずつ読む
        overlap      = 512          # chunk境界をまたぐ行を見逃さないための重複幅

        for dt in (now - timedelta(days=1), now):
            path = log_path(self.cfg.LOG_DIR, "senderlog", dt, self.cfg.LOG_HOST)
            try:
                stat_result = path.stat()
                if not _is_stable_for_read(
                    stat_result, self.cfg.LOG_STABLE_DELAY_SEC):
                    continue
            except OSError:
                continue
            fobj = _open_shared(path)
            if fobj is None:
                continue
            try:
                if not _seek_near_tail(fobj, path, self.cfg.RESCAN_MAX_BYTES):
                    continue
                in_block = False
                success  = False
                failed   = False
                prev_tail = ""
                while True:
                    block = fobj.read(chunk)
                    if not block:
                        break
                    combined = prev_tail + block
                    for line in combined.splitlines():
                        if target_re.search(line):
                            in_block = True
                        elif in_block:
                            m = _other_id_re.search(line)
                            if m and m.group(1) != msg_id:
                                # 別IDブロック開始 → このIDの判定終了
                                if success or failed:
                                    return success and not failed
                                in_block = False
                        if in_block:
                            if '250 2.0.0 Message received ok' in line:
                                success = True
                            if 'X_MoveFile' in line and 'Failed' in line:
                                failed = True
                    prev_tail = block[-overlap:]
            except OSError:
                continue
            finally:
                fobj.close()
            if success or failed:
                return success and not failed
        return None

    def _is_accept_settled(self, rec: AcceptRecord) -> bool:
        recv_done = rec.recv_354_seen or rec.recv_missing_logged
        return recv_done and rec.inbox_seen

    def _is_delivery_settled(self, rec: MailRecord) -> bool:
        return all(
            status not in (DeliveryStatus.PENDING, DeliveryStatus.LOG_MISSING)
            for status in rec.delivery.values()
        )

    def _pending_accept_count(self) -> int:
        return sum(
            1 for msg_id in self._active_accept_ids
            if msg_id in self.accept_records
        )

    def _pending_delivery_count(self) -> int:
        pending = 0
        for msg_id in self._active_delivery_ids:
            rec = self.records.get(msg_id)
            if rec is None:
                continue
            pending += sum(
                1 for status in rec.delivery.values()
                if status in (DeliveryStatus.PENDING, DeliveryStatus.LOG_MISSING)
            )
        return pending

    def _max_pending_accept_sec(self, now: datetime) -> int:
        max_sec = 0
        for msg_id in self._active_accept_ids:
            rec = self.accept_records.get(msg_id)
            if rec is None or rec.inbox_seen:
                continue
            max_sec = max(max_sec, int((now - rec.timestamp).total_seconds()))
        return max_sec

    def _max_pending_delivery_sec(self, now: datetime) -> int:
        max_sec = 0
        for msg_id in self._active_delivery_ids:
            rec = self.records.get(msg_id)
            if rec is None or self._is_delivery_settled(rec):
                continue
            max_sec = max(max_sec, int((now - rec.timestamp).total_seconds()))
        return max_sec

    def _log_monitor_slow(self, cycle_sec: float, stats: CycleStats,
                          pending_delivery: int, pending_accept: int):
        if cycle_sec >= self.cfg.MONITOR_SLOW_ALERT_SEC:
            log = self.logger.error
            level = "alert"
        elif cycle_sec >= self.cfg.MONITOR_SLOW_WARN_SEC:
            log = self.logger.warning
            level = "warn"
        else:
            return
        log(
            "MONITOR_SLOW|%s|cycle_sec=%.3f|pending_delivery=%d|"
            "pending_accept=%d|inbox_checked=%d|inbox_deferred=%d",
            level, cycle_sec, pending_delivery, pending_accept,
            stats.inbox_checked, stats.inbox_deferred)

    def _can_rescan_recv(self, stats: CycleStats) -> bool:
        if (stats.rescan_recv + stats.rescan_sender
                >= self.cfg.RESCAN_MAX_PER_CYCLE):
            stats.rescan_deferred += 1
            return False
        stats.rescan_recv += 1
        return True

    def _can_rescan_sender(self, stats: CycleStats) -> bool:
        if (stats.rescan_recv + stats.rescan_sender
                >= self.cfg.RESCAN_MAX_PER_CYCLE):
            stats.rescan_deferred += 1
            return False
        stats.rescan_sender += 1
        return True

    def _check_health_if_due(self, now: datetime):
        elapsed = (now - self._last_health_at).total_seconds()
        if elapsed < self.cfg.HEALTH_CHECK_INTERVAL_SEC:
            return
        self._health.check_all()
        self._last_health_at = now

    def _check_inbox(self, now: datetime, stats: CycleStats):
        """
        accept_records の未確認エントリに対して inbox を確認する。
          直下  : <inbox>/<user>/BxxxxxxX.MSG （ファイル名照合）
          INBOX : <inbox>/<user>/INBOX/*.MSG  （中身照合・時刻フィルタあり）

        inbox確認前に recv_354_seen が False の場合は receivelog を再スキャンして
        TailReader のオフセット競合による読み飛ばしをリカバリする。
        """
        checked = 0
        for msg_id in list(self._active_accept_ids):
            rec = self.accept_records.get(msg_id)
            if rec is None:
                self._active_accept_ids.discard(msg_id)
                continue
            if rec.inbox_seen:
                if self._is_accept_settled(rec):
                    self._active_accept_ids.discard(msg_id)
                continue
            if rec.next_inbox_check_at > now:
                continue
            if checked >= self.cfg.INBOX_CHECK_MAX_PER_CYCLE:
                stats.inbox_deferred += 1
                continue
            checked += 1
            stats.inbox_checked += 1
            rec.last_inbox_check_at = now
            rec.next_inbox_check_at = (
                now + timedelta(seconds=self.cfg.INBOX_RECHECK_INTERVAL_SEC)
            )
            # inbox確認前に recv_354_seen を確定させる（オフセット競合リカバリ）
            if not rec.recv_354_seen and self._can_rescan_recv(stats):
                if self._rescan_recv(msg_id, now):
                    rec.recv_354_seen = True
                    stats.recv_354 += 1
                    self.logger.debug(
                        "recv_rescan %s 354確認（_check_inbox再スキャン）", msg_id)
            if inbox_msg_exists(self.cfg.INBOX_DIR, msg_id, since=rec.timestamp):
                rec.inbox_seen = True
                self._recv_alert_ids.discard(msg_id)
                stats.inbox_seen += 1
                if rec.recv_354_seen:
                    # receivelog も正常 → 通常の確認
                    self.logger.debug("inbox  %s MSG確認", msg_id)
                else:
                    # receivelog が欠損していたがinboxで正常着信を確認
                    self.logger.debug(
                        "inbox  %s MSG確認 (receivelog欠損→inbox正常着信確認)", msg_id)
            if self._is_accept_settled(rec):
                self._active_accept_ids.discard(msg_id)

    # ── acceptlog 猶予超過 → receivelog欠損記録 + inbox未確認ALERT ──
    def _finalize_accept(self, now: datetime, stats: CycleStats):
        threshold = now - timedelta(seconds=self.cfg.CHECK_DELAY_SEC)
        for msg_id in list(self._active_accept_ids):
            rec = self.accept_records.get(msg_id)
            if rec is None:
                self._active_accept_ids.discard(msg_id)
                continue
            if rec.timestamp > threshold:
                continue  # まだ猶予中
            # receivelogの354行が欠損している場合、猶予超過時点で再スキャンする。
            # acceptlog と receivelog が同一秒に書かれた場合、前サイクルの
            # TailReader オフセットの都合で354行を読み飛ばす場合があるため。
            if not rec.recv_354_seen:
                if not self._can_rescan_recv(stats):
                    continue
                if self._rescan_recv(msg_id, now):
                    rec.recv_354_seen = True
                    stats.recv_354 += 1
                    self.logger.debug(
                        "recv_rescan %s 354確認（_finalize再スキャン）", msg_id)
            # 再スキャン後も354なし → 本物の欠損としてINFOで記録（初回のみ）
            if not rec.recv_354_seen and not rec.recv_missing_logged:
                rec.recv_missing_logged = True
                stats.recv_missing += 1
                self.logger.debug(
                    "recv_missing %s receivelogに354なし（ログ欠損）", msg_id)
            # inbox未着信の場合はWARNING（アラート発報対象・初回のみ）
            inbox_checked_after_delay = rec.last_inbox_check_at >= threshold
            if (not rec.inbox_seen and inbox_checked_after_delay
                    and not rec.recv_alert_logged):
                rec.recv_alert_logged = True
                self._recv_alert_ids.add(msg_id)
                stats.recv_alert += 1
                self.logger.debug(
                    "accept_finalize %s RECV_ALERT (inbox未着信・猶予超過)", msg_id)
            if self._is_accept_settled(rec):
                self._active_accept_ids.discard(msg_id)

    # ── RECV_ALERT レコード取得 ───────────────────────────
    def pop_recv_alerts(self, now: datetime) -> list[AcceptRecord]:
        threshold = now - timedelta(seconds=self.cfg.CHECK_DELAY_SEC)
        return [
            rec for msg_id in self._recv_alert_ids
            for rec in [self.accept_records.get(msg_id)]
            if rec is not None and not rec.inbox_seen and rec.timestamp <= threshold
        ]

    # ── 古い accept_records を解放 ────────────────────────
    def _evict_accept_old(self, now: datetime):
        cutoff  = now - timedelta(days=self.cfg.RECORD_TTL_DAYS)
        expired = [mid for mid, rec in self.accept_records.items()
                   if rec.timestamp < cutoff]
        for mid in expired:
            del self.accept_records[mid]
            self._active_accept_ids.discard(mid)
            self._recv_alert_ids.discard(mid)

    # ── ログ書き込み排他待ち疑いの監視 ─────────────────────
    def _check_log_write_lag(self, now: datetime, stats: CycleStats):
        warn_sec  = self.cfg.LOG_WRITE_LAG_WARN_SEC
        alert_sec = self.cfg.LOG_WRITE_LAG_ALERT_SEC

        for msg_id in list(self._active_accept_ids):
            rec = self.accept_records.get(msg_id)
            if rec is None:
                self._active_accept_ids.discard(msg_id)
                continue
            elapsed = (now - rec.timestamp).total_seconds()
            if rec.recv_354_seen or rec.inbox_seen:
                if self._is_accept_settled(rec):
                    self._active_accept_ids.discard(msg_id)
                continue
            if elapsed >= alert_sec and not rec.log_write_lag_alert_logged:
                rec.log_write_lag_alert_logged = True
                stats.lag_accept_alert += 1
                self.logger.debug(
                    "LOG_LOCK_WAIT_SUSPECTED|accept|%s|elapsed=%ds|"
                    "receivelog/inbox未反映",
                    msg_id, int(elapsed))
            elif elapsed >= warn_sec and not rec.log_write_lag_warn_logged:
                rec.log_write_lag_warn_logged = True
                stats.lag_accept_warn += 1
                self.logger.debug(
                    "LOG_LOCK_WAIT_SUSPECTED|accept|%s|elapsed=%ds|"
                    "receivelog/inbox未反映",
                    msg_id, int(elapsed))

        for msg_id in list(self._active_delivery_ids):
            rec = self.records.get(msg_id)
            if rec is None:
                self._active_delivery_ids.discard(msg_id)
                continue
            elapsed = (now - rec.timestamp).total_seconds()
            pending = [
                addr for addr, status in rec.delivery.items()
                if status in (DeliveryStatus.PENDING, DeliveryStatus.LOG_MISSING)
            ]
            if not pending:
                self._active_delivery_ids.discard(msg_id)
                continue
            if elapsed >= alert_sec and not rec.log_write_lag_alert_logged:
                rec.log_write_lag_alert_logged = True
                stats.lag_delivery_alert += 1
                self.logger.debug(
                    "LOG_LOCK_WAIT_SUSPECTED|delivery|%s|elapsed=%ds|"
                    "outlocallog/senderlog未反映|to=%s",
                    rec.message_id, int(elapsed), pending)
            elif elapsed >= warn_sec and not rec.log_write_lag_warn_logged:
                rec.log_write_lag_warn_logged = True
                stats.lag_delivery_warn += 1
                self.logger.debug(
                    "LOG_LOCK_WAIT_SUSPECTED|delivery|%s|elapsed=%ds|"
                    "outlocallog/senderlog未反映|to=%s",
                    rec.message_id, int(elapsed), pending)

    def _log_write_lag_summary(self, stats: CycleStats):
        total_alert = stats.lag_accept_alert + stats.lag_delivery_alert
        total_warn = stats.lag_accept_warn + stats.lag_delivery_warn
        if total_alert:
            log = self.logger.error
        elif total_warn:
            log = self.logger.warning
        else:
            return
        log(
            "LOG_WRITE_LAG_SUMMARY|accept_warn=%d|accept_alert=%d|"
            "delivery_warn=%d|delivery_alert=%d",
            stats.lag_accept_warn,
            stats.lag_accept_alert,
            stats.lag_delivery_warn,
            stats.lag_delivery_alert,
        )

    # ── inlog 差分取り込み ─────────────────────────────────
    def _ingest_inlog(self, dt: datetime, stats: CycleStats):
        path = log_path(self.cfg.LOG_DIR, "inlog", dt, self.cfg.LOG_HOST)
        for line in self._tail.read_new_lines(path):
            rec = parse_inlog_line(line)
            if rec is None:
                continue
            # 起動時の一括読み込みでは startup_cutoff より古いエントリをスキップ
            if rec.timestamp < self._startup_cutoff:
                continue
            local = [
                r for r in rec.recipients
                if any(r.address.endswith(f'@{d}') for d in self.cfg.LOCAL_DOMAINS)
            ]
            if not local:
                continue
            rec.recipients = local
            rec.delivery   = {r.address: DeliveryStatus.PENDING for r in local}
            if rec.message_id not in self.records:
                self.records[rec.message_id] = rec
                self._active_delivery_ids.add(rec.message_id)
                stats.inlog_records += 1
                self.logger.debug("inlog  +%s  from=%s  rcpts=%s",
                                  rec.message_id, rec.sender,
                                  [r.address for r in local])

    # ── outlocallog 差分取り込み ───────────────────────────
    def _ingest_outlocal(self, dt: datetime, stats: CycleStats):
        path = log_path(self.cfg.LOG_DIR, "outlocallog", dt, self.cfg.LOG_HOST)
        for line in self._tail.read_new_lines(path):
            result = parse_outlocal_line(line)
            if result is None:
                continue
            msg_id, to_addr = result
            rec = self.records.get(msg_id)
            if rec is None:
                continue
            if rec.delivery.get(to_addr) == DeliveryStatus.PENDING:
                rec.delivery[to_addr] = DeliveryStatus.DELIVERED
                stats.outlocal_delivered += 1
                self.logger.debug("outlocal %s → %s DELIVERED", msg_id, to_addr)
                if self._is_delivery_settled(rec):
                    self._active_delivery_ids.discard(msg_id)

    # ── senderlog 差分取り込み ────────────────────────────
    def _ingest_senderlog(self, dt: datetime, stats: CycleStats):
        path  = log_path(self.cfg.LOG_DIR, "senderlog", dt, self.cfg.LOG_HOST)
        lines = self._tail.read_new_lines(path)
        if not lines:
            return
        for msg_id, entry in parse_senderlog(lines).items():
            rec = self.records.get(msg_id)
            if rec is None:
                continue
            for addr, status in rec.delivery.items():
                if status != DeliveryStatus.PENDING:
                    continue
                if entry.success:
                    rec.delivery[addr] = DeliveryStatus.DELIVERED_LATE
                    stats.senderlog_delivered += 1
                    self.logger.debug("senderlog %s → %s DELIVERED_LATE", msg_id, addr)
                else:
                    rec.delivery[addr] = DeliveryStatus.ALERT
                    self._alert_record_ids.add(msg_id)
                    stats.senderlog_alert += 1
                    self.logger.warning("senderlog %s → %s ALERT (配送失敗)", msg_id, addr)
            if self._is_delivery_settled(rec):
                self._active_delivery_ids.discard(msg_id)

    # ── 猶予超過: PENDING → LOG_MISSING、LOG_MISSING → ALERT ─
    def _finalize_pending(self, now: datetime, stats: CycleStats):
        threshold = now - timedelta(seconds=self.cfg.CHECK_DELAY_SEC)
        for msg_id in list(self._active_delivery_ids):
            rec = self.records.get(msg_id)
            if rec is None:
                self._active_delivery_ids.discard(msg_id)
                continue
            if rec.timestamp > threshold:
                continue
            for addr, status in rec.delivery.items():
                if status == DeliveryStatus.PENDING:
                    # senderlog を再スキャンしてオフセット競合のリカバリを試みる
                    if not self._can_rescan_sender(stats):
                        continue
                    rescan = self._rescan_sender(rec.message_id, now)
                    if rescan is True:
                        rec.delivery[addr] = DeliveryStatus.DELIVERED_LATE
                        stats.finalized_late += 1
                        self.logger.debug(
                            "sender_rescan %s → %s DELIVERED_LATE（再スキャン）",
                            rec.message_id, addr)
                    elif rescan is False:
                        rec.delivery[addr] = DeliveryStatus.ALERT
                        self._alert_record_ids.add(rec.message_id)
                        stats.finalized_alert += 1
                        self.logger.warning(
                            "sender_rescan %s → %s ALERT (配送失敗・再スキャン)",
                            rec.message_id, addr)
                    else:
                        # 再スキャンでも証跡なし（GetTryServerのみ等）
                        # → inboxを直接確認してフォールバック
                        if inbox_msg_exists(self.cfg.INBOX_DIR, rec.message_id,
                                            since=rec.timestamp):
                            rec.delivery[addr] = DeliveryStatus.DELIVERED_LATE
                            stats.finalized_late += 1
                            self.logger.info(
                                "finalize %s → %s DELIVERED_LATE"
                                " (senderlog不完全→inbox実ファイル確認)",
                                rec.message_id, addr)
                        else:
                            # inboxにも存在しない → LOG_MISSING（次サイクルでALERT）
                            rec.delivery[addr] = DeliveryStatus.LOG_MISSING
                            stats.finalized_log_missing += 1
                            self.logger.info(
                                "finalize %s → %s LOG_MISSING (senderlog証跡なし)",
                                rec.message_id, addr)
                elif status == DeliveryStatus.LOG_MISSING:
                    # LOG_MISSING が猶予を超えて継続
                    # → inbox実ファイルで最終確認してから判定
                    user = addr.split('@')[0]   # user220@logger.jp → user220
                    # inbox直下＋INBOXサブフォルダを確認（since=rec.timestamp）
                    if inbox_msg_exists(self.cfg.INBOX_DIR, rec.message_id,
                                        since=rec.timestamp):
                        # ファイルが存在 → ログ欠損のみ・実際は配送済み
                        rec.delivery[addr] = DeliveryStatus.DELIVERED_LATE
                        stats.finalized_late += 1
                        self.logger.info(
                            "finalize %s → %s DELIVERED_LATE (inbox実ファイル確認)",
                            rec.message_id, addr)
                    else:
                        # ファイルも存在しない → 実損
                        rec.delivery[addr] = DeliveryStatus.ALERT
                        self._alert_record_ids.add(rec.message_id)
                        stats.finalized_alert += 1
                        self.logger.warning(
                            "finalize %s → %s ALERT (LOG_MISSING継続・inbox未存在・実損)",
                            rec.message_id, addr)
            if self._is_delivery_settled(rec):
                self._active_delivery_ids.discard(msg_id)

    # ── 古いレコードを解放 ────────────────────────────────
    def _evict_old(self, now: datetime):
        cutoff  = now - timedelta(days=self.cfg.RECORD_TTL_DAYS)
        expired = [mid for mid, rec in self.records.items()
                   if rec.timestamp < cutoff]
        for mid in expired:
            del self.records[mid]
            self._active_delivery_ids.discard(mid)
            self._alert_record_ids.discard(mid)
        if expired:
            self.logger.debug("evict %d件解放", len(expired))

    def _evict_if_due(self, now: datetime):
        elapsed = (now - self._last_evict_at).total_seconds()
        if elapsed < self.cfg.EVICT_INTERVAL_SEC:
            return
        self._evict_accept_old(now)
        self._evict_old(now)
        self._last_evict_at = now

    # ── アラートレコード取得 ──────────────────────────────
    def pop_alerts(self) -> list[MailRecord]:
        return [
            rec for msg_id in self._alert_record_ids
            for rec in [self.records.get(msg_id)]
            if rec is not None and rec.has_alert()
        ]

    # ── 1サイクル ─────────────────────────────────────────
    def run_cycle(self, now: datetime):
        cycle_start = time.monotonic()
        stats = CycleStats()
        if self.cfg.LOG_FILE_MONITOR_ONLY:
            self._log_file_monitor.check_all(now, stats)
            self._check_health_if_due(now)
            cycle_sec = time.monotonic() - cycle_start
            self._log_monitor_slow(cycle_sec, stats, 0, 0)
            self.logger.info(
                "HEARTBEAT mode=file poll=%d cycle_sec=%.3f "
                "log_file_ok=%d log_file_idle=%d log_file_warn=%d "
                "log_file_alert=%d log_file_missing=%d",
                self.cfg.POLL_INTERVAL_SEC,
                cycle_sec,
                stats.log_file_ok,
                stats.log_file_idle,
                stats.log_file_warn,
                stats.log_file_alert,
                stats.log_file_missing,
            )
            return

        # 日またぎを考慮して前日分も読む
        for dt in (now - timedelta(days=1), now):
            # acceptlog を優先で処理
            self._ingest_accept(dt, stats)
            # receivelogは accept の直後に処理（同一秒書き込みの競合を最小化）
            self._ingest_recv(dt, stats)
            # 既存の配送確認フロー
            self._ingest_inlog(dt, stats)
            self._ingest_outlocal(dt, stats)
            self._ingest_senderlog(dt, stats)
        # 後続ログの反映遅延を、配送異常とは別に排他待ち疑いとして監視
        self._check_log_write_lag(now, stats)
        self._log_write_lag_summary(stats)
        # receivelog再スキャン・欠損記録（check_inboxより前に実行）
        # → check_inbox でINFOを出す前にrecv_354_seenを正しく確定させる
        self._finalize_accept(now, stats)
        # inboxファイル実体確認（ログ欠損に依存しない）
        self._check_inbox(now, stats)
        self._finalize_pending(now, stats)
        self._evict_if_due(now)
        self._check_health_if_due(now)
        cycle_sec = time.monotonic() - cycle_start
        pending_delivery = self._pending_delivery_count()
        pending_accept = self._pending_accept_count()
        max_pending_delivery_sec = self._max_pending_delivery_sec(now)
        max_pending_accept_sec = self._max_pending_accept_sec(now)
        self._log_monitor_slow(
            cycle_sec, stats, pending_delivery, pending_accept)
        self.logger.info(
            "HEARTBEAT poll=%d cycle_sec=%.3f records=%d accept_records=%d "
            "pending_delivery=%d pending_accept=%d active_delivery=%d "
            "active_accept=%d max_pending_delivery_sec=%d "
            "max_pending_accept_sec=%d ingest_inlog=%d ingest_accept=%d "
            "recv_354=%d outlocal=%d sender_ok=%d sender_alert=%d "
            "inbox_checked=%d inbox_seen=%d inbox_deferred=%d "
            "rescan_recv=%d rescan_sender=%d rescan_deferred=%d "
            "recv_missing=%d recv_alert=%d finalized_late=%d "
            "finalized_log_missing=%d finalized_alert=%d "
            "lag_accept_warn=%d lag_accept_alert=%d "
            "lag_delivery_warn=%d lag_delivery_alert=%d",
            self.cfg.POLL_INTERVAL_SEC,
            cycle_sec,
            len(self.records),
            len(self.accept_records),
            pending_delivery,
            pending_accept,
            len(self._active_delivery_ids),
            len(self._active_accept_ids),
            max_pending_delivery_sec,
            max_pending_accept_sec,
            stats.inlog_records,
            stats.accept_records,
            stats.recv_354,
            stats.outlocal_delivered,
            stats.senderlog_delivered,
            stats.senderlog_alert,
            stats.inbox_checked,
            stats.inbox_seen,
            stats.inbox_deferred,
            stats.rescan_recv,
            stats.rescan_sender,
            stats.rescan_deferred,
            stats.recv_missing,
            stats.recv_alert,
            stats.finalized_late,
            stats.finalized_log_missing,
            stats.finalized_alert,
            stats.lag_accept_warn,
            stats.lag_accept_alert,
            stats.lag_delivery_warn,
            stats.lag_delivery_alert,
        )


# ═══════════════════════════════════════════════════════════════
# AlertReporter  —  アラート発報・重複抑制
# ═══════════════════════════════════════════════════════════════

class AlertReporter:

    def __init__(self, alert_logger: logging.Logger):
        self._logger   = alert_logger
        self._reported: set[str] = set()   # 発報済みキー (msg_id:addr)

    def report(self, records: list[MailRecord]):
        """配送異常アラート（outlocallog/senderlog 系）"""
        for rec in records:
            for addr, status in rec.delivery.items():
                if status != DeliveryStatus.ALERT:
                    continue
                key = f"{rec.message_id}:{addr}"
                if key in self._reported:
                    continue
                self._reported.add(key)
                self._logger.error(
                    "ALERT|%s|%s|from=%s|to=%s",
                    rec.timestamp.strftime("%Y-%m-%d %H:%M:%S"),
                    rec.message_id,
                    rec.sender,
                    addr,
                )

    def report_recv(self, accept_records: list[AcceptRecord]):
        """受領未完了アラート（acceptlog/receivelog 系）"""
        for rec in accept_records:
            key = f"recv:{rec.message_id}"
            if key in self._reported:
                continue
            self._reported.add(key)
            self._logger.error(
                "RECV_ALERT|%s|%s|inbox未着信",
                rec.timestamp.strftime("%Y-%m-%d %H:%M:%S"),
                rec.message_id,
            )


# ═══════════════════════════════════════════════════════════════
# ロガー初期化
# ═══════════════════════════════════════════════════════════════

def _setup_logger(name: str, path: str,
                  level: int = logging.DEBUG) -> logging.Logger:
    logger  = logging.getLogger(name)
    logger.setLevel(level)
    logger.propagate = False
    if logger.handlers:
        return logger

    handler = logging.handlers.RotatingFileHandler(
        path,
        maxBytes    = Config.LOG_MAX_BYTES,
        backupCount = Config.LOG_BACKUP_COUNT,
        encoding    = 'utf-8',
    )
    fmt = logging.Formatter(
        '%(asctime)s %(levelname)s %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    )
    handler.setFormatter(fmt)
    logger.addHandler(handler)
    return logger


# ═══════════════════════════════════════════════════════════════
# Windowsサービス本体
# ═══════════════════════════════════════════════════════════════

class EPostMonitorService(win32serviceutil.ServiceFramework):
    """
    pywin32 ServiceFramework を継承した Windowsサービスクラス。

    SCM (Service Control Manager) からの制御:
      - SvcStop  : サービス停止要求
      - SvcDoRun : サービス本体ループ
    """

    _svc_name_         = Config.SVC_NAME
    _svc_display_name_ = Config.SVC_DISPLAY_NAME
    _svc_description_  = Config.SVC_DESCRIPTION

    def __init__(self, args):
        super().__init__(args)
        # SCM への停止通知用イベント
        self._stop_event = win32event.CreateEvent(None, 0, 0, None)
        self._cfg        = Config()
        self._daemon_log = _setup_logger(
            "daemon", self._cfg.DAEMON_LOG_PATH,
            level=self._cfg.DAEMON_LOG_LEVEL)
        self._alert_log  = _setup_logger("alert",  self._cfg.ALERT_LOG_PATH,
                                         level=logging.WARNING)

    # ── SCM から停止要求を受けたとき ──────────────────────
    def SvcStop(self):
        self.ReportServiceStatus(win32service.SERVICE_STOP_PENDING)
        win32event.SetEvent(self._stop_event)
        self._daemon_log.info("停止要求受信")

    # ── サービスメインループ ───────────────────────────────
    def SvcDoRun(self):
        servicemanager.LogMsg(
            servicemanager.EVENTLOG_INFORMATION_TYPE,
            servicemanager.PYS_SERVICE_STARTED,
            (self._svc_name_, ''),
        )
        self._daemon_log.info(
            "%s 起動 (poll=%ds, delay=%ds, mode=%s)",
            self._svc_name_,
            self._cfg.POLL_INTERVAL_SEC,
            self._cfg.CHECK_DELAY_SEC,
            "file" if self._cfg.LOG_FILE_MONITOR_ONLY else "message",
        )

        checker  = DeliveryChecker(self._cfg, self._daemon_log)
        reporter = AlertReporter(self._alert_log)

        poll_ms = self._cfg.POLL_INTERVAL_SEC * 1000   # WaitForSingleObject は ms 単位

        while True:
            # poll_ms 待機 または 停止イベント発火で抜ける
            rc = win32event.WaitForSingleObject(self._stop_event, poll_ms)
            if rc == win32event.WAIT_OBJECT_0:
                break   # 停止イベント受信

            try:
                now = datetime.now()
                checker.run_cycle(now)
                reporter.report(checker.pop_alerts())
                reporter.report_recv(checker.pop_recv_alerts(now))
            except Exception:
                self._daemon_log.exception("run_cycle 中に例外発生")

        self._daemon_log.info("%s 停止", self._svc_name_)
        servicemanager.LogMsg(
            servicemanager.EVENTLOG_INFORMATION_TYPE,
            servicemanager.PYS_SERVICE_STOPPED,
            (self._svc_name_, ''),
        )


# ═══════════════════════════════════════════════════════════════
# エントリポイント
# ═══════════════════════════════════════════════════════════════
#
# サービス操作:
#   python epost_monitor.py install   サービス登録
#   python epost_monitor.py start     開始
#   python epost_monitor.py stop      停止
#   python epost_monitor.py remove    削除
#   python epost_monitor.py debug     フォアグラウンド実行（動作確認用）

if __name__ == '__main__':
    if len(sys.argv) == 1:
        # 引数なし = SCM から起動された場合
        servicemanager.Initialize()
        servicemanager.PrepareToHostSingle(EPostMonitorService)
        servicemanager.StartServiceCtrlDispatcher()
    else:
        win32serviceutil.HandleCommandLine(EPostMonitorService)
