import argparse
import html
import json
import os
import queue
import re
import sys
import threading
import time
import winreg
from datetime import datetime
from pathlib import Path
from typing import Any

import pythoncom
import websocket
import win32com.client

CONFIG_PATH = Path(__file__).resolve().parent / "config.json"
EXAMPLE_CONFIG_PATH = Path(__file__).resolve().parent / "config.example.json"

DEFAULT_CONFIG: dict[str, Any] = {
    "ws_url": "ws://127.0.0.1:3001/",
    "token": "",
    "groups": [],
    "voice": "Yaoyao",
    "rate": 1,
    "volume": 100,
    "speak_sender": True,
    "speak_group_name": False,
    "same_sender_cooldown_sec": 15,
    "read_self": False,
    "read_poke": True,
    "skip_pure_media": False,
    "max_name_len": 10,
    "max_text_len": 80,
    "max_queue_size": 15,
    "ignore_users": [],
    "ignore_prefixes": [],
}

URL_RE = re.compile(r"https?://\S+", re.IGNORECASE)
CQ_RE = re.compile(r"\[CQ:([a-zA-Z0-9_]+)(?:,([^\]]*))?\]")
REPEAT_CHAR_RE = re.compile(r"(.)\1{4,}")
WHITESPACE_RE = re.compile(r"\s+")

# SAPI SpeechVoiceSpeakFlags
SVSF_ASYNC = 1
SVSF_PURGE_BEFORE_SPEAK = 2


def log(msg: str) -> None:
    now = datetime.now().strftime("%H:%M:%S")
    print(f"[{now}] {msg}", flush=True)


def enumerate_system_voices() -> list[dict[str, str]]:
    """枚举 Windows 系统内置语音（包含 Win10/11 OneCore 语音与传统 SAPI5 语音，无需任何模型）。"""
    pythoncom.CoInitialize()
    reg_roots = [
        r"SOFTWARE\Microsoft\Speech_OneCore\Voices\Tokens",
        r"SOFTWARE\Microsoft\Speech\Voices\Tokens",
    ]
    voices: list[dict[str, str]] = []
    seen_names: set[str] = set()

    for base in reg_roots:
        try:
            key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, base)
        except OSError:
            continue
        count = winreg.QueryInfoKey(key)[0]
        for i in range(count):
            try:
                sub = winreg.EnumKey(key, i)
                token_id = f"HKEY_LOCAL_MACHINE\\{base}\\{sub}"
                tok = win32com.client.Dispatch("SAPI.SpObjectToken")
                tok.SetId(token_id)
                desc = tok.GetDescription()
                source = "OneCore" if "Speech_OneCore" in base else "SAPI5"
                dedup_key = desc.lower().replace(" desktop", "")
                if dedup_key in seen_names:
                    continue
                seen_names.add(dedup_key)
                voices.append(
                    {
                        "key": sub,
                        "id": token_id,
                        "description": desc,
                        "source": source,
                    }
                )
            except Exception:
                continue
        winreg.CloseKey(key)
    return voices


def select_voice(voices: list[dict[str, str]], preferred: str) -> dict[str, str] | None:
    if not voices:
        return None
    if preferred:
        pref_lower = preferred.lower()
        for v in voices:
            if pref_lower in v["description"].lower() or pref_lower in v["key"].lower():
                return v
    for kw in ("yaoyao", "huihui", "kangkang", "zhcn", "chinese"):
        for v in voices:
            if kw in v["description"].lower() or kw in v["key"].lower():
                return v
    return voices[0]


class WindowsSystemTTS:
    """基于 Windows 原生 SAPI / OneCore COM 接口的异步朗读队列。"""

    def __init__(self, voice_query: str = "Yaoyao", rate: int = 1, volume: int = 100, max_queue: int = 15):
        self.voice_query = voice_query
        self.rate = max(-10, min(10, int(rate)))
        self.volume = max(0, min(100, int(volume)))
        self.max_queue = max(1, int(max_queue))
        self._queue: queue.Queue[str | None] = queue.Queue()
        self._stop_event = threading.Event()
        self._ready_event = threading.Event()
        self.selected_voice_desc: str = ""
        self._thread = threading.Thread(target=self._worker, name="TTSWorker", daemon=True)
        self._thread.start()
        self._ready_event.wait(timeout=5.0)

    def enqueue(self, text: str) -> None:
        text = text.strip()
        if not text or self._stop_event.is_set():
            return
        while self._queue.qsize() >= self.max_queue:
            try:
                dropped = self._queue.get_nowait()
                self._queue.task_done()
                if dropped is None:
                    self._queue.put_nowait(None)
                    break
            except queue.Empty:
                break
        self._queue.put(text)

    def wait_idle(self) -> None:
        self._queue.join()

    def stop(self) -> None:
        self._stop_event.set()
        self._queue.put(None)
        self._thread.join(timeout=2.0)

    def _worker(self) -> None:
        pythoncom.CoInitialize()
        try:
            sp_voice = win32com.client.Dispatch("SAPI.SpVoice")
            voices = enumerate_system_voices()
            chosen = select_voice(voices, self.voice_query)
            if chosen:
                tok = win32com.client.Dispatch("SAPI.SpObjectToken")
                tok.SetId(chosen["id"])
                sp_voice.Voice = tok
                self.selected_voice_desc = f"{chosen['description']} ({chosen['source']})"
            else:
                self.selected_voice_desc = "系统默认语音"

            sp_voice.Rate = self.rate
            sp_voice.Volume = self.volume
            self._ready_event.set()

            while not self._stop_event.is_set():
                try:
                    item = self._queue.get(timeout=0.3)
                except queue.Empty:
                    continue
                try:
                    if item is None or self._stop_event.is_set():
                        break
                    sp_voice.Speak(item, SVSF_ASYNC)
                    while not self._stop_event.is_set():
                        if sp_voice.WaitUntilDone(150):
                            break
                    if self._stop_event.is_set():
                        sp_voice.Speak("", SVSF_ASYNC | SVSF_PURGE_BEFORE_SPEAK)
                        break
                except Exception as e:
                    log(f"[TTS 异常] {e}")
                finally:
                    self._queue.task_done()
        finally:
            self._ready_event.set()
            pythoncom.CoUninitialize()


def parse_cq_string_to_segments(raw: str) -> list[dict[str, Any]]:
    """兼容 CQ 码字符串格式，统一转为 OneBot v11 array 消息段。"""
    segments: list[dict[str, Any]] = []
    pos = 0
    for m in CQ_RE.finditer(raw):
        if m.start() > pos:
            segments.append({"type": "text", "data": {"text": html.unescape(raw[pos : m.start()])}})
        seg_type = m.group(1)
        params_raw = m.group(2) or ""
        data: dict[str, str] = {}
        if params_raw:
            for part in params_raw.split(","):
                if "=" in part:
                    k, v = part.split("=", 1)
                    data[k] = html.unescape(v)
        segments.append({"type": seg_type, "data": data})
        pos = m.end()
    if pos < len(raw):
        segments.append({"type": "text", "data": {"text": html.unescape(raw[pos:])}})
    return segments


def clean_text(text: str, max_len: int = 0) -> str:
    text = URL_RE.sub("链接", text)
    text = WHITESPACE_RE.sub(" ", text).strip()
    text = REPEAT_CHAR_RE.sub(r"\1\1\1", text)
    if max_len > 0 and len(text) > max_len:
        text = text[:max_len].rstrip() + "，以下省略"
    return text


def clean_name(name: str, max_len: int = 10) -> str:
    name = WHITESPACE_RE.sub(" ", name).strip()
    if max_len > 0 and len(name) > max_len:
        name = name[:max_len]
    return name


class DanmuFormatter:
    """将 OneBot v11 群消息/事件转换为适合弹幕姬朗读的自然口语。"""

    def __init__(self, config: dict[str, Any]):
        self.config = config
        self.member_names: dict[tuple[int, int], str] = {}
        self.group_names: dict[int, str] = {}
        self._last_speaker: dict[int, tuple[int, float]] = {}

    def remember_member(self, group_id: int, user_id: int, card: str = "", nickname: str = "") -> str:
        chosen = (card or "").strip() or (nickname or "").strip() or str(user_id)
        self.member_names[(group_id, user_id)] = chosen
        return chosen

    def get_member_name(self, group_id: int, user_id: int) -> str:
        return self.member_names.get((group_id, user_id), str(user_id))

    def format_group_message(self, event: dict[str, Any]) -> tuple[str, str] | None:
        group_id = int(event.get("group_id", 0))
        user_id = int(event.get("user_id", 0))
        self_id = int(event.get("self_id", 0))

        if not self.config.get("read_self", False) and user_id == self_id:
            return None

        ignore_users = {int(u) for u in self.config.get("ignore_users", []) if str(u).isdigit()}
        if user_id in ignore_users:
            return None

        sender = event.get("sender") or {}
        raw_sender_name = self.remember_member(
            group_id,
            user_id,
            card=str(sender.get("card") or ""),
            nickname=str(sender.get("nickname") or ""),
        )
        speaker = clean_name(raw_sender_name, int(self.config.get("max_name_len", 10)))

        msg_field = event.get("message")
        if isinstance(msg_field, list):
            segments = msg_field
        elif isinstance(msg_field, str):
            segments = parse_cq_string_to_segments(msg_field)
        else:
            segments = parse_cq_string_to_segments(str(event.get("raw_message") or ""))

        text_parts: list[str] = []
        media_actions: list[str] = []
        display_parts: list[str] = []

        for seg in segments:
            seg_type = seg.get("type", "")
            data = seg.get("data") or {}

            if seg_type == "text":
                t = str(data.get("text") or "")
                if t.strip():
                    display_parts.append(t.strip())
                    cleaned = clean_text(t)
                    if cleaned:
                        text_parts.append(cleaned)

            elif seg_type == "at":
                qq = str(data.get("qq") or "")
                if qq == "all":
                    target_name = "全体成员"
                else:
                    at_name = str(data.get("name") or "").lstrip("@").strip()
                    if not at_name and qq.isdigit():
                        at_name = self.get_member_name(group_id, int(qq))
                    target_name = clean_name(at_name or qq, int(self.config.get("max_name_len", 10)))
                display_parts.append(f"@{target_name}")
                text_parts.append(f"艾特{target_name}")

            elif seg_type == "image":
                summary = str(data.get("summary") or "").strip("[]")
                sub_type = str(data.get("sub_type") or data.get("subType") or "0")
                is_sticker = sub_type != "0" or "表情" in summary
                label = summary if summary else ("动画表情" if is_sticker else "图片")
                display_parts.append(f"[{label}]")
                media_actions.append("发了动画表情" if is_sticker else "发了张图片")

            elif seg_type == "face":
                display_parts.append("[表情]")
                media_actions.append("发了个表情")

            elif seg_type == "record":
                display_parts.append("[语音]")
                media_actions.append("发了条语音")

            elif seg_type == "video":
                display_parts.append("[视频]")
                media_actions.append("发了个视频")

            elif seg_type == "forward":
                display_parts.append("[合并转发]")
                media_actions.append("发了合并转发消息")

            elif seg_type == "file":
                fname = clean_text(str(data.get("file") or ""), 20)
                display_parts.append(f"[文件:{fname}]" if fname else "[文件]")
                media_actions.append(f"发了文件{fname}" if fname else "发了个文件")

            elif seg_type in ("json", "xml"):
                card_title = self._extract_card_prompt(str(data.get("data") or ""))
                display_parts.append(f"[卡片:{card_title}]" if card_title else "[卡片]")
                if card_title:
                    text_parts.append(f"分享了{clean_text(card_title, 35)}")
                else:
                    media_actions.append("分享了卡片")

            elif seg_type == "reply":
                display_parts.append("[回复]")

        full_display = " ".join(display_parts).strip() or str(event.get("raw_message") or "")
        joined_text = "，".join(p for p in text_parts if p).strip()

        for prefix in self.config.get("ignore_prefixes", []):
            if prefix and joined_text.startswith(prefix):
                return None

        max_text_len = int(self.config.get("max_text_len", 80))
        if joined_text and len(joined_text) > max_text_len:
            joined_text = joined_text[:max_text_len].rstrip() + "，以下省略"

        group_prefix = ""
        if self.config.get("speak_group_name", False):
            gname = clean_name(self.group_names.get(group_id, str(group_id)), 10)
            group_prefix = f"{gname}群，"

        now = time.monotonic()
        cooldown = float(self.config.get("same_sender_cooldown_sec", 15))
        prev = self._last_speaker.get(group_id)
        is_same_recent = prev is not None and prev[0] == user_id and (now - prev[1]) <= cooldown

        if joined_text:
            if media_actions and "图片" in "".join(media_actions):
                joined_text = f"{joined_text}，附图"
            self._last_speaker[group_id] = (user_id, now)
            if self.config.get("speak_sender", True) and not is_same_recent:
                spoken = f"{group_prefix}{speaker}说：{joined_text}"
            else:
                spoken = f"{group_prefix}{joined_text}"
            return full_display, spoken

        if media_actions:
            if self.config.get("skip_pure_media", False):
                return None
            self._last_speaker[group_id] = (user_id, now)
            action = media_actions[0]
            spoken = f"{group_prefix}{speaker}{action}"
            return full_display, spoken

        return None

    def format_poke_notice(self, event: dict[str, Any]) -> tuple[str, str] | None:
        if not self.config.get("read_poke", True):
            return None
        group_id = int(event.get("group_id", 0))
        actor_id = int(event.get("user_id", 0))
        target_id = int(event.get("target_id", 0))
        max_n = int(self.config.get("max_name_len", 10))
        actor = clean_name(self.get_member_name(group_id, actor_id), max_n)
        target = clean_name(self.get_member_name(group_id, target_id), max_n)
        text = f"{actor}戳了戳{target}"
        return f"[戳一戳] {text}", text

    @staticmethod
    def _extract_card_prompt(raw_json: str) -> str:
        if not raw_json:
            return ""
        try:
            obj = json.loads(raw_json)
            if isinstance(obj, dict):
                prompt = str(obj.get("prompt") or "").strip()
                if prompt:
                    return re.sub(r"^\[[^\]]+\]\s*", "", prompt)
                meta = obj.get("meta") or {}
                if isinstance(meta, dict):
                    for v in meta.values():
                        if isinstance(v, dict) and v.get("title"):
                            return str(v["title"]).strip()
        except Exception:
            pass
        return ""


class OneBotDanmuji:
    """基于同步/多线程 websocket-client 的 OneBot v11 客户端（避免 Windows asyncio 事件循环阻塞问题）。"""

    def __init__(self, config: dict[str, Any], tts: WindowsSystemTTS | None = None, listen_all_groups: bool = False):
        self.config = config
        self.tts = tts
        self.listen_all_groups = listen_all_groups
        self.formatter = DanmuFormatter(config)
        self.target_groups: set[int] = {int(g) for g in config.get("groups", [])}
        self._echo_seq = 0
        self._lock = threading.Lock()
        self._pending_calls: dict[str, tuple[threading.Event, dict[str, Any]]] = {}
        self._listening_active = False

    def _connect_ws(self) -> websocket.WebSocket:
        ws_url = self.config["ws_url"]
        headers: list[str] = []
        token = str(self.config.get("token") or "").strip()
        if token:
            headers.append(f"Authorization: Bearer {token}")
        return websocket.create_connection(ws_url, timeout=8, header=headers)

    def _call_api(self, ws: websocket.WebSocket, action: str, params: dict[str, Any] | None = None, timeout: float = 8.0) -> Any:
        with self._lock:
            self._echo_seq += 1
            echo = f"danmuji_{self._echo_seq}"
            ev = threading.Event()
            box: dict[str, Any] = {}
            self._pending_calls[echo] = (ev, box)

        payload = {"action": action, "params": params or {}, "echo": echo}
        try:
            ws.send(json.dumps(payload, ensure_ascii=False))
            if ev.wait(timeout=timeout):
                resp = box.get("resp") or {}
                if resp.get("status") == "ok":
                    return resp.get("data")
            return None
        except Exception:
            return None
        finally:
            with self._lock:
                self._pending_calls.pop(echo, None)

    def _reader_loop(self, ws: websocket.WebSocket, stop_flag: threading.Event) -> None:
        ws.settimeout(1.0)
        last_ping = time.monotonic()
        while not stop_flag.is_set():
            try:
                raw = ws.recv()
                if not raw:
                    break
            except websocket.WebSocketTimeoutException:
                if time.monotonic() - last_ping >= 20.0:
                    try:
                        ws.ping()
                        last_ping = time.monotonic()
                    except Exception:
                        break
                continue
            except Exception:
                break

            if isinstance(raw, bytes):
                raw = raw.decode("utf-8", errors="replace")
            try:
                data = json.loads(raw)
            except Exception:
                continue

            echo = data.get("echo")
            if isinstance(echo, str):
                with self._lock:
                    entry = self._pending_calls.get(echo)
                if entry is not None:
                    ev, box = entry
                    box["resp"] = data
                    ev.set()
                    continue

            if self._listening_active:
                self._handle_event(data)

    def _handle_event(self, event: dict[str, Any]) -> None:
        post_type = event.get("post_type")

        if post_type == "message" and event.get("message_type") == "group":
            group_id = int(event.get("group_id", 0))
            if not self.listen_all_groups and group_id not in self.target_groups:
                return
            result = self.formatter.format_group_message(event)
            if not result:
                return
            display_msg, spoken_msg = result
            gname = self.formatter.group_names.get(group_id, str(group_id))
            sender = event.get("sender") or {}
            sname = str(sender.get("card") or sender.get("nickname") or event.get("user_id") or "").strip()
            log(f"[{gname}] {sname}: {display_msg}\n           -> 朗读: {spoken_msg}")
            if self.tts:
                self.tts.enqueue(spoken_msg)

        elif post_type == "notice" and event.get("notice_type") == "notify" and event.get("sub_type") == "poke":
            group_id = int(event.get("group_id", 0))
            if not group_id:
                return
            if not self.listen_all_groups and group_id not in self.target_groups:
                return
            result = self.formatter.format_poke_notice(event)
            if result:
                display_msg, spoken_msg = result
                gname = self.formatter.group_names.get(group_id, str(group_id))
                log(f"[{gname}] {display_msg}")
                if self.tts:
                    self.tts.enqueue(spoken_msg)

    def _interactive_pick_groups(self, groups: list[dict[str, Any]]) -> None:
        if not groups:
            log("未获取到任何 QQ 群列表，请检查机器人是否已加群，或在 config.json 中手动填写群号。")
            sys.exit(1)

        print("\n================ 当前账号已加入的群聊 ================")
        for idx, g in enumerate(groups, start=1):
            gid = int(g.get("group_id", 0))
            gname = str(g.get("group_name") or "")
            mcnt = g.get("member_count", "?")
            print(f"  [{idx:2d}] {gid:<12d} | {gname} ({mcnt}人)")
        print("======================================================")
        print("请输入要监听朗读的【序号】或【群号】（多个用空格或逗号隔开，输入 all 监听全部群）：")

        raw_input = input("> ").strip()
        if not raw_input:
            log("未输入群号，程序退出。")
            sys.exit(0)

        if raw_input.lower() == "all":
            self.listen_all_groups = True
            return

        tokens = [t for t in re.split(r"[\s,，]+", raw_input) if t]
        chosen: list[int] = []
        for tok in tokens:
            if not tok.isdigit():
                continue
            val = int(tok)
            if 1 <= val <= len(groups) and len(tok) <= 4:
                chosen.append(int(groups[val - 1]["group_id"]))
            else:
                chosen.append(val)

        if not chosen:
            log("未识别到有效群号，程序退出。")
            sys.exit(0)

        self.target_groups = set(chosen)
        save_ans = input(f"是否将群号 {sorted(self.target_groups)} 保存到 config.json？[Y/n]: ").strip().lower()
        if save_ans in ("", "y", "yes"):
            self.config["groups"] = sorted(self.target_groups)
            save_config(self.config)
            log(f"已保存到 {CONFIG_PATH}")

    def _preload_group_members(self, ws: websocket.WebSocket) -> None:
        for gid in list(self.target_groups):
            members = self._call_api(ws, "get_group_member_list", {"group_id": gid})
            if isinstance(members, list):
                for m in members:
                    uid = int(m.get("user_id", 0))
                    if uid:
                        self.formatter.remember_member(
                            gid,
                            uid,
                            card=str(m.get("card") or ""),
                            nickname=str(m.get("nickname") or ""),
                        )

    def list_groups_only(self) -> None:
        ws = self._connect_ws()
        stop_flag = threading.Event()
        reader = threading.Thread(target=self._reader_loop, args=(ws, stop_flag), daemon=True)
        reader.start()
        try:
            login = self._call_api(ws, "get_login_info") or {}
            log(f"已连接 NapCat: {login.get('nickname', '?')} ({login.get('user_id', '?')})")
            groups = self._call_api(ws, "get_group_list") or []
            print(f"共获取到 {len(groups)} 个群聊：")
            for idx, g in enumerate(groups, start=1):
                print(f"  [{idx:2d}] {int(g.get('group_id', 0)):<12d} | {g.get('group_name', '')}")
        finally:
            stop_flag.set()
            try:
                ws.close()
            except Exception:
                pass
            reader.join(timeout=1.5)

    def run_forever(self) -> None:
        ws_url = self.config["ws_url"]
        first_connect = True

        while True:
            ws: websocket.WebSocket | None = None
            stop_flag = threading.Event()
            reader: threading.Thread | None = None
            try:
                self._listening_active = False
                log(f"正在连接 OneBot WebSocket: {ws_url} ...")
                ws = self._connect_ws()
                reader = threading.Thread(target=self._reader_loop, args=(ws, stop_flag), name="WSReader", daemon=True)
                reader.start()

                login = self._call_api(ws, "get_login_info") or {}
                bot_name = login.get("nickname", "未知")
                bot_qq = login.get("user_id", "未知")
                log(f"连接成功！当前登录 QQ: {bot_name} ({bot_qq})")

                groups = self._call_api(ws, "get_group_list") or []
                if isinstance(groups, list):
                    for g in groups:
                        gid = int(g.get("group_id", 0))
                        if gid:
                            self.formatter.group_names[gid] = str(g.get("group_name") or gid)

                if not self.listen_all_groups and not self.target_groups:
                    if sys.stdin.isatty():
                        self._interactive_pick_groups(groups if isinstance(groups, list) else [])
                    else:
                        log("未指定监听群号！请使用 --group <群号> 或在 config.json 的 groups 中填入群号。")
                        return

                if not self.listen_all_groups:
                    self._preload_group_members(ws)
                    desc = ", ".join(
                        f"{gid}({self.formatter.group_names.get(gid, '未知群名')})"
                        for gid in sorted(self.target_groups)
                    )
                    log(f"开始监听群消息 -> {desc} （按 Ctrl+C 停止）")
                else:
                    log("开始监听【全部群聊】消息 （按 Ctrl+C 停止）")

                self._listening_active = True
                if first_connect and self.tts:
                    self.tts.enqueue("弹幕姬已连接")
                    first_connect = False

                while reader.is_alive():
                    reader.join(timeout=0.5)

                log("WebSocket 连接已断开，5 秒后重连...")
            except KeyboardInterrupt:
                raise
            except Exception as e:
                log(f"WebSocket 连接异常: {e}，5 秒后重连...")
            finally:
                stop_flag.set()
                if ws is not None:
                    try:
                        ws.close()
                    except Exception:
                        pass
                if reader is not None:
                    reader.join(timeout=1.5)

            time.sleep(5)


def load_config() -> dict[str, Any]:
    cfg = dict(DEFAULT_CONFIG)
    if not CONFIG_PATH.exists() and EXAMPLE_CONFIG_PATH.exists():
        try:
            CONFIG_PATH.write_text(EXAMPLE_CONFIG_PATH.read_text(encoding="utf-8"), encoding="utf-8")
            log("首次运行：已根据 config.example.json 自动生成本地 config.json，请按需修改 ws_url。")
        except Exception:
            pass
    if CONFIG_PATH.exists():
        try:
            user_cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(user_cfg, dict):
                cfg.update(user_cfg)
        except Exception as e:
            log(f"读取 config.json 失败，使用默认配置: {e}")
    env_ws = os.environ.get("ONEBOT_WS_URL", "").strip()
    env_token = os.environ.get("ONEBOT_TOKEN", "").strip()
    if env_ws:
        cfg["ws_url"] = env_ws
    if env_token:
        cfg["token"] = env_token
    return cfg


def save_config(cfg: dict[str, Any]) -> None:
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="NapCat OneBot v11 群消息系统原生 TTS 弹幕姬")
    p.add_argument("--ws", help="OneBot 正向 WebSocket 地址 (默认读取 config.json)")
    p.add_argument("--token", help="OneBot Access Token")
    p.add_argument("-g", "--group", type=int, nargs="+", help="要监听朗读的 QQ 群号（可填多个，空格分隔）")
    p.add_argument("--all-groups", action="store_true", help="监听并朗读所有群的消息")
    p.add_argument("--list-groups", action="store_true", help="列出当前机器人加入的所有群号与群名并退出")
    p.add_argument("--list-voices", action="store_true", help="列出 Windows 系统自带的所有可用 TTS 语音并退出")
    p.add_argument("--voice", help="指定语音名称关键字（如 Yaoyao / Huihui / Kangkang）")
    p.add_argument("--rate", type=int, help="语速 (-10 到 10，默认 1)")
    p.add_argument("--volume", type=int, help="音量 (0 到 100，默认 100)")
    p.add_argument("--test-tts", help="测试朗读一段文字并退出")
    return p


def main() -> None:
    args = build_arg_parser().parse_args()

    if args.list_voices:
        voices = enumerate_system_voices()
        print(f"检测到 {len(voices)} 个 Windows 系统内置 TTS 语音：")
        for idx, v in enumerate(voices, start=1):
            print(f"  [{idx}] {v['description']}  (来源: {v['source']}, Key: {v['key']})")
        return

    cfg = load_config()
    if args.ws:
        cfg["ws_url"] = args.ws
    if args.token is not None:
        cfg["token"] = args.token
    if args.group:
        cfg["groups"] = args.group
    if args.voice:
        cfg["voice"] = args.voice
    if args.rate is not None:
        cfg["rate"] = args.rate
    if args.volume is not None:
        cfg["volume"] = args.volume

    if args.list_groups:
        client = OneBotDanmuji(cfg)
        client.list_groups_only()
        return

    tts = WindowsSystemTTS(
        voice_query=str(cfg.get("voice") or "Yaoyao"),
        rate=int(cfg.get("rate", 1)),
        volume=int(cfg.get("volume", 100)),
        max_queue=int(cfg.get("max_queue_size", 15)),
    )
    log(f"已启用系统内置语音: {tts.selected_voice_desc} | 语速: {tts.rate} | 音量: {tts.volume}")

    if args.test_tts:
        log(f"测试朗读: {args.test_tts}")
        tts.enqueue(args.test_tts)
        tts.wait_idle()
        tts.stop()
        return

    client = OneBotDanmuji(cfg, tts, listen_all_groups=args.all_groups)
    try:
        client.run_forever()
    except KeyboardInterrupt:
        log("收到退出指令，正在停止弹幕姬...")
    finally:
        tts.stop()


if __name__ == "__main__":
    main()
