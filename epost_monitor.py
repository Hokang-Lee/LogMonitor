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
import io
import logging
import logging.handlers
import msvcrt
import os
import re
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

    # ── 処理済みレコードの保持期間（日）────────────────────
    RECORD_TTL_DAYS     = 2

    # ── アラートログ出力先 ───────────────────────────────────
    ALERT_LOG_PATH      = r"C:\mail\monitor_alert.log"

    # ── デーモン動作ログ出力先 ───────────────────────────────
    DAEMON_LOG_PATH     = r"C:\mail\monitor_daemon.log"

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
    recv_missing_logged: bool = False  # recv_missing を既にINFO出力済みか
    recv_alert_logged: bool = False    # RECV_ALERT を既にWARNING出力済みか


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
        FILE_SHARE_READ | FILE_SHARE_WRITE,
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
            with _open_shared(entry) or open(entry, encoding='utf-8',
                                             errors='replace') as f:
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

    def __init__(self):
        self._offsets: dict[str, int] = {}

    def read_new_lines(self, path: Path) -> list[str]:
        key = str(path)
        try:
            if not path.exists():
                return []
            file_size = path.stat().st_size
        except OSError:
            return []

        offset    = self._offsets.get(key, 0)

        # ファイルが縮小 → ローテーション発生 → 先頭から
        if file_size < offset:
            offset = 0

        if file_size == offset:
            return []

        fobj = _open_shared(path)
        if fobj is None:
            return []   # 一時的にアクセスできない場合は次回に持ち越す

        try:
            fobj.seek(offset)
            lines = fobj.readlines()
            self._offsets[key] = fobj.tell()
        finally:
            fobj.close()

        return lines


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
        self._tail   = TailReader()
        # 起動時刻から STARTUP_LOOKBACK_MIN 分前を下限とする
        # これより古いログエントリは起動時の一括読み込みでスキップする
        self._startup_cutoff: datetime = (
            datetime.now() - timedelta(minutes=cfg.STARTUP_LOOKBACK_MIN)
        )
        self.logger.info(
            "startup_cutoff: %s（過去%d分以内のログのみ読み込み）",
            self._startup_cutoff.strftime("%Y-%m-%d %H:%M:%S"),
            cfg.STARTUP_LOOKBACK_MIN,
        )

    # ── acceptlog 差分取り込み ────────────────────────────
    def _ingest_accept(self, dt: datetime):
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
                self.logger.debug("accept +%s ok", rec.message_id)

    # ── receivelog 差分取り込み（欠損記録用）────────────
    def _ingest_recv(self, dt: datetime):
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
            if not path.exists():
                continue
            fobj = _open_shared(path) or open(
                path, encoding='utf-8', errors='replace')
            try:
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
            if not path.exists():
                continue
            fobj = _open_shared(path) or open(
                path, encoding='utf-8', errors='replace')
            try:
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

    def _check_inbox(self):
        """
        accept_records の未確認エントリに対して inbox を確認する。
          直下  : <inbox>/<user>/BxxxxxxX.MSG （ファイル名照合）
          INBOX : <inbox>/<user>/INBOX/*.MSG  （中身照合・時刻フィルタあり）

        inbox確認前に recv_354_seen が False の場合は receivelog を再スキャンして
        TailReader のオフセット競合による読み飛ばしをリカバリする。
        """
        now = datetime.now()
        for msg_id, rec in self.accept_records.items():
            if rec.inbox_seen:
                continue
            # inbox確認前に recv_354_seen を確定させる（オフセット競合リカバリ）
            if not rec.recv_354_seen:
                if self._rescan_recv(msg_id, now):
                    rec.recv_354_seen = True
                    self.logger.debug(
                        "recv_rescan %s 354確認（_check_inbox再スキャン）", msg_id)
            if inbox_msg_exists(self.cfg.INBOX_DIR, msg_id, since=rec.timestamp):
                rec.inbox_seen = True
                if rec.recv_354_seen:
                    # receivelog も正常 → 通常の確認
                    self.logger.debug("inbox  %s MSG確認", msg_id)
                else:
                    # receivelog が欠損していたがinboxで正常着信を確認
                    self.logger.info(
                        "inbox  %s MSG確認 (receivelog欠損→inbox正常着信確認)", msg_id)

    # ── acceptlog 猶予超過 → receivelog欠損記録 + inbox未確認ALERT ──
    def _finalize_accept(self, now: datetime):
        threshold = now - timedelta(seconds=self.cfg.CHECK_DELAY_SEC)
        for msg_id, rec in self.accept_records.items():
            if rec.timestamp > threshold:
                continue  # まだ猶予中
            # receivelogの354行が欠損している場合、猶予超過時点で再スキャンする。
            # acceptlog と receivelog が同一秒に書かれた場合、前サイクルの
            # TailReader オフセットの都合で354行を読み飛ばす場合があるため。
            if not rec.recv_354_seen:
                if self._rescan_recv(msg_id, now):
                    rec.recv_354_seen = True
                    self.logger.debug(
                        "recv_rescan %s 354確認（_finalize再スキャン）", msg_id)
            # 再スキャン後も354なし → 本物の欠損としてINFOで記録（初回のみ）
            if not rec.recv_354_seen and not rec.recv_missing_logged:
                rec.recv_missing_logged = True
                self.logger.info(
                    "recv_missing %s receivelogに354なし（ログ欠損）", msg_id)
            # inbox未着信の場合はWARNING（アラート発報対象・初回のみ）
            if not rec.inbox_seen and not rec.recv_alert_logged:
                rec.recv_alert_logged = True
                self.logger.warning(
                    "accept_finalize %s RECV_ALERT (inbox未着信・猶予超過)", msg_id)

    # ── RECV_ALERT レコード取得 ───────────────────────────
    def pop_recv_alerts(self, now: datetime) -> list[AcceptRecord]:
        threshold = now - timedelta(seconds=self.cfg.CHECK_DELAY_SEC)
        return [
            rec for rec in self.accept_records.values()
            if not rec.inbox_seen and rec.timestamp <= threshold
        ]

    # ── 古い accept_records を解放 ────────────────────────
    def _evict_accept_old(self, now: datetime):
        cutoff  = now - timedelta(days=self.cfg.RECORD_TTL_DAYS)
        expired = [mid for mid, rec in self.accept_records.items()
                   if rec.timestamp < cutoff]
        for mid in expired:
            del self.accept_records[mid]

    # ── inlog 差分取り込み ─────────────────────────────────
    def _ingest_inlog(self, dt: datetime):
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
                self.logger.debug("inlog  +%s  from=%s  rcpts=%s",
                                  rec.message_id, rec.sender,
                                  [r.address for r in local])

    # ── outlocallog 差分取り込み ───────────────────────────
    def _ingest_outlocal(self, dt: datetime):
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
                self.logger.debug("outlocal %s → %s DELIVERED", msg_id, to_addr)

    # ── senderlog 差分取り込み ────────────────────────────
    def _ingest_senderlog(self, dt: datetime):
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
                    self.logger.debug("senderlog %s → %s DELIVERED_LATE", msg_id, addr)
                else:
                    rec.delivery[addr] = DeliveryStatus.ALERT
                    self.logger.warning("senderlog %s → %s ALERT (配送失敗)", msg_id, addr)

    # ── 猶予超過: PENDING → LOG_MISSING、LOG_MISSING → ALERT ─
    def _finalize_pending(self, now: datetime):
        threshold = now - timedelta(seconds=self.cfg.CHECK_DELAY_SEC)
        for rec in self.records.values():
            if rec.timestamp > threshold:
                continue
            for addr, status in rec.delivery.items():
                if status == DeliveryStatus.PENDING:
                    # senderlog を再スキャンしてオフセット競合のリカバリを試みる
                    rescan = self._rescan_sender(rec.message_id, now)
                    if rescan is True:
                        rec.delivery[addr] = DeliveryStatus.DELIVERED_LATE
                        self.logger.debug(
                            "sender_rescan %s → %s DELIVERED_LATE（再スキャン）",
                            rec.message_id, addr)
                    elif rescan is False:
                        rec.delivery[addr] = DeliveryStatus.ALERT
                        self.logger.warning(
                            "sender_rescan %s → %s ALERT (配送失敗・再スキャン)",
                            rec.message_id, addr)
                    else:
                        # 再スキャンでも証跡なし（GetTryServerのみ等）
                        # → inboxを直接確認してフォールバック
                        if inbox_msg_exists(self.cfg.INBOX_DIR, rec.message_id,
                                            since=rec.timestamp):
                            rec.delivery[addr] = DeliveryStatus.DELIVERED_LATE
                            self.logger.info(
                                "finalize %s → %s DELIVERED_LATE"
                                " (senderlog不完全→inbox実ファイル確認)",
                                rec.message_id, addr)
                        else:
                            # inboxにも存在しない → LOG_MISSING（次サイクルでALERT）
                            rec.delivery[addr] = DeliveryStatus.LOG_MISSING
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
                        self.logger.info(
                            "finalize %s → %s DELIVERED_LATE (inbox実ファイル確認)",
                            rec.message_id, addr)
                    else:
                        # ファイルも存在しない → 実損
                        rec.delivery[addr] = DeliveryStatus.ALERT
                        self.logger.warning(
                            "finalize %s → %s ALERT (LOG_MISSING継続・inbox未存在・実損)",
                            rec.message_id, addr)

    # ── 古いレコードを解放 ────────────────────────────────
    def _evict_old(self, now: datetime):
        cutoff  = now - timedelta(days=self.cfg.RECORD_TTL_DAYS)
        expired = [mid for mid, rec in self.records.items()
                   if rec.timestamp < cutoff]
        for mid in expired:
            del self.records[mid]
        if expired:
            self.logger.debug("evict %d件解放", len(expired))

    # ── アラートレコード取得 ──────────────────────────────
    def pop_alerts(self) -> list[MailRecord]:
        return [rec for rec in self.records.values() if rec.has_alert()]

    # ── 1サイクル ─────────────────────────────────────────
    def run_cycle(self, now: datetime):
        # 日またぎを考慮して前日分も読む
        for dt in (now - timedelta(days=1), now):
            # acceptlog を優先で処理
            self._ingest_accept(dt)
            # receivelogは accept の直後に処理（同一秒書き込みの競合を最小化）
            self._ingest_recv(dt)
            # 既存の配送確認フロー
            self._ingest_inlog(dt)
            self._ingest_outlocal(dt)
            self._ingest_senderlog(dt)
        # receivelog再スキャン・欠損記録（check_inboxより前に実行）
        # → check_inbox でINFOを出す前にrecv_354_seenを正しく確定させる
        self._finalize_accept(now)
        # inboxファイル実体確認（ログ欠損に依存しない）
        self._check_inbox()
        self._finalize_pending(now)
        self._evict_accept_old(now)
        self._evict_old(now)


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
        self._daemon_log = _setup_logger("daemon", self._cfg.DAEMON_LOG_PATH)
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
            "%s 起動 (poll=%ds, delay=%ds)",
            self._svc_name_,
            self._cfg.POLL_INTERVAL_SEC,
            self._cfg.CHECK_DELAY_SEC,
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
