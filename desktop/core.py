# -*- coding: utf-8 -*-
"""
doc2mp3 核心模块
职责：文档文本抽取、文本清洗与分段、语音合成（Edge TTS 在线 / SAPI 离线双引擎）。

引擎：
  - edge  ：微软在线神经网络语音，音质自然，含云健男声（视频同款），需联网；直接输出 MP3。
  - sapi  ：Windows 内置离线语音，无需联网，输出 WAV 后由 lameenc 编码 MP3。

依赖：python-docx（DOCX）、edge-tts（在线语音）、comtypes（SAPI）、
      lameenc（MP3 编码）、pywin32（旧版 DOC）。
"""

from __future__ import annotations

import os
import re
import wave
from typing import Callable, List, Optional

SUPPORTED_EXTS = (".txt", ".docx", ".doc")

# SAPI Language 属性为 Windows LCID，这里只映射常见值用于界面显示
_LANG_NAME = {"804": "中文", "409": "英文", "411": "日文", "412": "韩文"}

# Edge TTS 常用中文语音（中文名、性别、风格）。云健排在首位（用户指定的视频男声）。
_EDGE_VOICES = [
    ("zh-CN-YunjianNeural", "云健 Yunjian", "男", "激情 · 视频同款"),
    ("zh-CN-YunyangNeural", "云扬 Yunyang", "男", "专业可靠 · 新闻播报"),
    ("zh-CN-YunxiNeural", "云希 Yunxi", "男", "阳光活泼"),
    ("zh-CN-YunxiaNeural", "云夏 Yunxia", "男", "可爱少年"),
    ("zh-CN-XiaoxiaoNeural", "晓晓 Xiaoxiao", "女", "温暖 · 通用"),
    ("zh-CN-XiaoyiNeural", "晓伊 Xiaoyi", "女", "活泼"),
    ("zh-CN-liaoning-XiaobeiNeural", "晓北 Xiaobei", "女", "东北方言 · 幽默"),
    ("zh-CN-shaanxi-XiaoniNeural", "晓妮 Xiaoni", "女", "陕西方言 · 开朗"),
]


# ---------------------------------------------------------------- 文本抽取

def _decode_bytes(raw: bytes) -> str:
    """按常见编码依次尝试，兼容中文 TXT 的 UTF-8 / GBK / UTF-16。"""
    for enc in ("utf-8-sig", "utf-8", "gb18030", "utf-16", "big5", "latin-1"):
        try:
            return raw.decode(enc)
        except (UnicodeDecodeError, UnicodeError):
            continue
    return raw.decode("utf-8", errors="ignore")


def read_txt(path: str) -> str:
    with open(path, "rb") as f:
        return _decode_bytes(f.read())


def read_docx(path: str) -> str:
    """读取 DOCX 的正文段落与表格文字。"""
    from docx import Document

    doc = Document(path)
    lines: List[str] = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            lines.append(text)
    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if cells:
                lines.append("，".join(cells))
    return "\n".join(lines)


def read_doc(path: str) -> str:
    """用本机 Word COM 读取旧版 .doc（Office 12 / Word 2007 实测可用）。"""
    import pythoncom
    import win32com.client as win32

    pythoncom.CoInitialize()
    app = None
    try:
        try:
            app = win32.DispatchEx("Word.Application")
        except Exception:
            app = win32.Dispatch("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        doc = app.Documents.Open(
            os.path.abspath(path),
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
            ConfirmConversions=False,
        )
        try:
            return doc.Content.Text or ""
        finally:
            doc.Close(False)
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def extract_text(path: str) -> str:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".txt":
        text = read_txt(path)
    elif ext == ".docx":
        text = read_docx(path)
    elif ext == ".doc":
        text = read_doc(path)
    else:
        raise ValueError(f"不支持的文档格式：{ext or '(无扩展名)'}")
    return clean_text(text)


# ---------------------------------------------------------------- 文本处理

def clean_text(text: str) -> str:
    """去除控制字符、压缩空白、丢弃空行与无字词的纯标点行。

    注意：纯标点（如省略号「…………」）会让 edge-tts 返回空音频，
    必须剔除，否则整段合成会因单次失败而中断。
    """
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)
    text = text.replace("\u3000", " ").replace("\xa0", " ")

    def has_word(line: str) -> bool:
        # 含任意汉字、字母或数字即视为有效行；纯标点/空白行丢弃
        return bool(re.search(r"[\u4e00-\u9fffA-Za-z0-9]", line))

    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.split("\n")]
    return "\n".join(line for line in lines if line and has_word(line))


_SENT_END = re.compile(r"(?<=[。！？!?；;])")


def split_chunks(text: str, max_len: int = 160) -> List[str]:
    """按段落与句末标点切分，单段不超过 max_len，用于进度回调。"""
    chunks: List[str] = []
    for para in text.split("\n"):
        para = para.strip()
        if not para:
            continue
        buf = ""
        for sent in _SENT_END.split(para):
            if not sent:
                continue
            while len(sent) > max_len:
                if buf:
                    chunks.append(buf)
                    buf = ""
                chunks.append(sent[:max_len])
                sent = sent[max_len:]
            if buf and len(buf) + len(sent) > max_len:
                chunks.append(buf)
                buf = ""
            buf += sent
        if buf:
            chunks.append(buf)
    return chunks


# ---------------------------------------------------------------- 语音列表

def _lang_dec(value) -> str:
    raw = str(value)
    try:
        return str(int(raw, 16) if raw.lower().startswith("0x") else int(raw))
    except ValueError:
        return raw


def list_voices() -> List[dict]:
    """枚举可用语音：Edge 在线语音（含云健男声）优先，SAPI 离线语音在后。

    每项含 key / source / raw_id / name / gender / personalities / display。
    Edge 列表内置，无需联网即可显示；实际合成时才连接微软服务。
    """
    result: List[dict] = []
    for voice_id, name, gender, style in _EDGE_VOICES:
        tag = "男声" if gender == "男" else "女声"
        result.append(
            {
                "key": "edge:" + voice_id,
                "source": "edge",
                "raw_id": voice_id,
                "name": name,
                "gender": gender,
                "lang_name": "中文",
                "personalities": style,
                "display": f"[在线·{tag}] {name}（{style}）",
            }
        )

    try:
        import comtypes.client as cc

        voice = cc.CreateObject("SAPI.SpVoice")
        tokens = voice.GetVoices()
        for i in range(tokens.Count):
            token = tokens.Item(i)
            lang = _lang_dec(token.GetAttribute("Language"))
            name = token.GetAttribute("Name")
            result.append(
                {
                    "key": "sapi:" + str(token.Id),
                    "source": "sapi",
                    "raw_id": str(token.Id),
                    "name": name,
                    "gender": "未知",
                    "lang_name": _LANG_NAME.get(lang, lang),
                    "personalities": "离线内置",
                    "display": f"[离线] {name} [{_LANG_NAME.get(lang, lang)}]",
                }
            )
    except Exception:
        pass  # SAPI 不可用时仅提供 Edge 语音
    return result


# ---------------------------------------------------------------- 合成：Edge 在线

def _synthesize_edge(
    text: str,
    out_path: str,
    voice_id: str,
    rate: int,
    volume: int,
    progress: Optional[Callable[[int, int, str], None]],
    cancelled: Optional[Callable[[], bool]],
) -> str:
    """用 edge-tts 分段合成并合并为单个 MP3。rate 映射到百分比。

    音频字节在内存中累积，全部成功后一次性写入 out_path，
    不产生任何中间文件，因此中断/失败不会在输出目录留下残留。
    """
    import asyncio

    import edge_tts

    # 界面值直接是百分比偏移：0=原速，11=+11%（与视频同款语速一致）。
    # edge-tts 合法范围约 -100%~+100%，做安全带裁剪。
    rate_pct = max(-90, min(90, int(rate)))
    rate_str = f"{rate_pct:+d}%"
    volume_str = f"{int(volume) - 100:+d}%"   # 0..100 -> -100%..+0%
    chunks = split_chunks(text, max_len=400)  # 段越长请求越少
    total = len(chunks)

    async def synth_chunk(chunk: str, tries: int = 4) -> bytes:
        """单段合成，失败重试；返回音频字节，空音频视为失败。"""
        last: Optional[Exception] = None
        for attempt in range(tries):
            if cancelled and cancelled():
                raise InterruptedError("用户已取消")
            buf = bytearray()
            try:
                communicate = edge_tts.Communicate(
                    chunk, voice_id, rate=rate_str, volume=volume_str
                )
                async for message in communicate.stream():
                    if message["type"] == "audio":
                        buf.extend(message["data"])
                if buf:
                    return bytes(buf)
                last = RuntimeError("合成返回空音频")
            except Exception as exc:  # noqa: BLE001 - 网络异常类型多样
                last = exc
            await asyncio.sleep(1 + attempt)  # 退避后重试
        raise RuntimeError(f"段合成失败（重试 {tries} 次）：{last}")

    async def run() -> bytes:
        audio = bytearray()
        for index, chunk in enumerate(chunks, 1):
            if cancelled and cancelled():
                raise InterruptedError("用户已取消")
            audio.extend(await synth_chunk(chunk))
            if progress:
                progress(index, total, chunk[:24])
        return bytes(audio)

    audio_bytes = asyncio.run(run())
    if cancelled and cancelled():
        raise InterruptedError("用户已取消")
    if not audio_bytes:
        raise RuntimeError("未产生任何音频数据")
    with open(out_path, "wb") as fout:
        fout.write(audio_bytes)
    return out_path


# ---------------------------------------------------------------- 合成：SAPI 离线

def _synthesize_sapi(
    text: str,
    out_path: str,
    voice_id: Optional[str],
    rate: int,
    volume: int,
    progress: Optional[Callable[[int, int, str], None]],
    cancelled: Optional[Callable[[], bool]],
) -> str:
    """用 Windows SAPI 合成 WAV，再由 lameenc 编码 MP3。"""
    import comtypes.client as cc

    tmp_wav = out_path + ".part.wav"
    voice = None
    stream = None
    try:
        voice = cc.CreateObject("SAPI.SpVoice")
        if voice_id:
            tokens = voice.GetVoices()
            for i in range(tokens.Count):
                token = tokens.Item(i)
                if str(token.Id) == str(voice_id):
                    voice.Voice = token
                    break
        voice.Rate = max(-10, min(10, int(rate)))
        voice.Volume = max(0, min(100, int(volume)))

        stream = cc.CreateObject("SAPI.SpFileStream")
        stream.Open(tmp_wav, 3, False)
        voice.AudioOutputStream = stream

        chunks = split_chunks(text)
        total = len(chunks)
        for index, chunk in enumerate(chunks, 1):
            if cancelled and cancelled():
                raise InterruptedError("用户已取消")
            voice.Speak(chunk, 0)
            if progress:
                progress(index, total, chunk[:24])

        stream.Close()
        stream = None

        if cancelled and cancelled():
            raise InterruptedError("用户已取消")

        with wave.open(tmp_wav, "rb") as wf:
            sample_rate = wf.getframerate()
            channels = wf.getnchannels()
            sample_width = wf.getsampwidth()
            pcm = wf.readframes(wf.getnframes())

        if sample_width != 2:
            raise RuntimeError(f"不支持的音频位宽：{sample_width} 字节")
        if not pcm:
            raise RuntimeError("语音合成未产生音频数据")

        import lameenc

        encoder = lameenc.Encoder()
        encoder.set_bit_rate(128)
        encoder.set_in_sample_rate(sample_rate)
        encoder.set_channels(channels)
        encoder.set_quality(2)
        mp3_bytes = encoder.encode(pcm) + encoder.flush()

        with open(out_path, "wb") as f:
            f.write(mp3_bytes)
        return out_path
    finally:
        if stream is not None:
            try:
                stream.Close()
            except Exception:
                pass
        if os.path.exists(tmp_wav):
            try:
                os.remove(tmp_wav)
            except OSError:
                pass


# ---------------------------------------------------------------- 合成入口

def synthesize_mp3(
    text: str,
    out_path: str,
    voice: Optional[dict] = None,
    rate: int = 0,
    volume: int = 100,
    progress: Optional[Callable[[int, int, str], None]] = None,
    cancelled: Optional[Callable[[], bool]] = None,
) -> str:
    """把文本合成为单个 MP3。voice 为 list_voices() 返回的语音字典。"""
    if voice is None:
        voice = list_voices()[0]
    source = voice.get("source", "sapi")
    if source == "edge":
        return _synthesize_edge(
            text, out_path, voice["raw_id"], rate, volume, progress, cancelled
        )
    return _synthesize_sapi(
        text, out_path, voice.get("raw_id"), rate, volume, progress, cancelled
    )


def convert_document(
    src: str,
    out_dir: str,
    voice: Optional[dict] = None,
    rate: int = 0,
    volume: int = 100,
    progress: Optional[Callable[[int, int, str], None]] = None,
    cancelled: Optional[Callable[[], bool]] = None,
) -> str:
    """完整转换一个文档，返回输出 MP3 路径。"""
    text = extract_text(src)
    if not text.strip():
        raise ValueError("文档中未找到可朗读的文字")
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(src))[0]
    dst = os.path.join(out_dir, base + ".mp3")
    return synthesize_mp3(text, dst, voice, rate, volume, progress, cancelled)
