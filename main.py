"""本地读文件插件。

AstrBot 自带的文件解析只支持 Moonshot AI 且要 API key，没配就不读。
本插件在本地把用户发来的文本文件读出来，塞进上下文，不依赖任何外部服务。

支持：
    纯文本类：txt md markdown csv tsv json jsonl yaml yml xml html htm
              py js ts java c cpp h go rs php rb sql sh bat ini cfg conf
              log srt vtt tex rst
    代码/配置优先按原文读，不做任何解析

不支持（需要第三方解析库）：
    pdf docx xlsx pptx 图片 OCR —— 遇到时明确提示，不假装读过
"""

from __future__ import annotations

import os
import re
from pathlib import Path

from astrbot.api.event import AstrMessageEvent, filter
from astrbot.api.star import Context, Star

from astrbot.api import logger  # 上架规则：logger 只能从 astrbot.api 导入

# 直接按文本读的扩展名
TEXT_EXTS = {
    "txt", "text", "md", "markdown", "csv", "tsv", "json", "jsonl", "yaml", "yml",
    "xml", "html", "htm", "css", "scss", "less",
    "py", "js", "mjs", "ts", "jsx", "tsx", "java", "c", "h", "cpp", "hpp", "cc",
    "go", "rs", "php", "rb", "lua", "pl", "r", "m",
    "sh", "bash", "zsh", "bat", "cmd", "ps1",
    "sql", "ini", "cfg", "conf", "toml", "env", "properties",
    "log", "srt", "vtt", "tex", "rst", "gitignore", "dockerfile", "makefile",
}

# 明确做不了的，给个理由而不是沉默
UNSUPPORTED = {
    "pdf": "PDF 需要专用解析库，本插件不处理",
    "doc": "旧版 Word 格式，建议另存为 docx 或 txt",
    "docx": "Word 文档需要解析库，可以复制内容直接发文字",
    "xls": "旧版 Excel，建议另存为 csv",
    "xlsx": "Excel 需要解析库，可以另存为 csv 再发",
    "ppt": "PPT 格式，建议导出为 PDF 或截图",
    "pptx": "PPT 格式，建议导出为 PDF 或截图",
    "png": "图片内容需要 OCR，本插件不处理",
    "jpg": "图片内容需要 OCR，本插件不处理",
    "jpeg": "图片内容需要 OCR，本插件不处理",
    "zip": "压缩包不解压，请发具体文件",
    "rar": "压缩包不解压，请发具体文件",
    "7z": "压缩包不解压，请发具体文件",
}


def guess_ext(name: str) -> str:
    name = (name or "").strip().lower()
    if "." not in name:
        # 无扩展名时按特殊文件名猜
        if name in ("dockerfile", "makefile", "readme", "license"):
            return name
        return ""
    return name.rsplit(".", 1)[-1]


def decode_bytes(raw: bytes) -> tuple[str, str]:
    """按常见中文编码依次尝试，返回 (文本, 用到的编码)。"""
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk", "big5", "utf-16"):
        try:
            return raw.decode(enc), enc
        except (UnicodeDecodeError, LookupError):
            continue
    return raw.decode("utf-8", errors="replace"), "utf-8(有损)"


def truncate(text: str, limit: int) -> tuple[str, bool]:
    if len(text) <= limit:
        return text, False
    head = text[:limit]
    return head, True


class FileReaderPlugin(Star):
    def __init__(self, context: Context, config: dict | None = None) -> None:
        super().__init__(context)
        self.config: dict = config or {}
        self.enabled = bool(self.config.get("enabled", True))
        self.max_bytes = int(self.config.get("max_kb", 512) or 512) * 1024
        self.max_chars = int(self.config.get("max_chars", 12000) or 12000)
        self.include_name = bool(self.config.get("include_name", True))
        self.log_level = str(self.config.get("log_level", "info") or "info").lower()

    # ---------- 读取 ----------

    def _read_one(self, path: str, name: str) -> tuple[str | None, str]:
        """返回 (注入文本, 状态说明)。文本为 None 表示读不了。"""
        ext = guess_ext(name or path)
        p = Path(path)

        if ext in UNSUPPORTED:
            return None, f"「{name}」读不了：{UNSUPPORTED[ext]}。"

        is_text = ext in TEXT_EXTS or ext == ""
        if not is_text:
            # 未知扩展名：看看是不是能按文本解出来
            pass

        try:
            size = p.stat().st_size
        except OSError:
            return None, f"「{name}」找不到文件，可能下载失败了。"

        if size > self.max_bytes:
            def _fmt(n: int) -> str:
                return f"{n}B" if n < 1024 else f"{n / 1024:.0f}KB"

            return None, (
                f"「{name}」有 {_fmt(size)}，超过单文件上限 "
                f"{_fmt(self.max_bytes)}，没读。可以在配置里调大。"
            )

        try:
            raw = p.read_bytes()
        except OSError as exc:
            return None, f"「{name}」读取失败：{exc}"

        # 二进制探测：前 4KB 有 NUL 字节就当二进制
        if b"\x00" in raw[:4096]:
            if ext in TEXT_EXTS:
                # 文本扩展名但有 NUL，可能是 UTF-16
                text, enc = decode_bytes(raw)
                if "\x00" in text[:500]:
                    return None, f"「{name}」看起来是二进制文件，不是文本。"
            else:
                return None, f"「{name}」是二进制文件（.{ext or '未知'}），本插件只读文本。"

        text, enc = decode_bytes(raw)
        body, cut = truncate(text, self.max_chars)

        header = f"[文件：{name}" if self.include_name else "[文件"
        header += f"，共 {len(text)} 字"
        if enc not in ("utf-8", "utf-8-sig"):
            header += f"，编码 {enc}"
        if cut:
            header += f"，只读了前 {self.max_chars} 字"
        header += "]"

        return f"{header}\n{body}", f"已读「{name}」（{len(text)} 字）"

    # ---------- 钩子 ----------

    @filter.on_llm_request()
    async def inject_files(self, event: AstrMessageEvent, req) -> None:
        if not self.enabled:
            return
        try:
            from astrbot.api.message_components import File, Reply
        except Exception:
            logger.debug("[读文件] 当前版本拿不到 File 组件，跳过")
            return

        message = getattr(getattr(event, "message_obj", None), "message", None) or []
        targets: list[tuple[str, str]] = []
        for comp in message:
            if isinstance(comp, File):
                targets.append((comp, getattr(comp, "name", "") or ""))
            elif isinstance(comp, Reply) and getattr(comp, "chain", None):
                for inner in comp.chain:
                    if isinstance(inner, File):
                        targets.append((inner, getattr(inner, "name", "") or ""))

        if not targets:
            return

        injected: list[str] = []
        notes: list[str] = []
        for comp, name in targets:
            try:
                path = await comp.get_file()
            except Exception:
                logger.warning("[读文件] 下载失败：%s", name, exc_info=True)
                notes.append(f"「{name}」下载失败。")
                continue
            if not path:
                notes.append(f"「{name}」拿不到本地路径。")
                continue
            text, status = self._read_one(str(path), name)
            if text:
                injected.append(text)
            notes.append(status)

        if not injected:
            if notes:
                logger.info("[读文件] %s", "；".join(notes))
            return

        # 同一条消息可能触发多次 LLM 请求（工具调用循环），文件内容只注入一次。
        # 用 event 的 id 做唯一标记：既不重复注入，也不会挡住后面新发来的文件。
        tag = f"[[filereader:{id(event)}]]"
        if getattr(event, "_filereader_injected", False):
            return
        try:
            for ctx in (getattr(req, "contexts", None) or []):
                if isinstance(ctx, dict) and tag in str(ctx.get("content", "")):
                    return
        except Exception:
            pass

        # 注入到上下文，AI 就能看到文件内容
        try:
            contexts = getattr(req, "contexts", None)
            if contexts is None:
                req.contexts = []
                contexts = req.contexts
            contexts.append(
                {
                    "role": "system",
                    "content": f"{tag}\n用户发来了文件，内容如下（已由本地插件读取）：\n\n"
                    + "\n\n---\n\n".join(injected),
                }
            )
        except Exception:
            logger.warning("[读文件] 注入上下文失败", exc_info=True)
            return

        try:
            setattr(event, "_filereader_injected", True)
        except Exception:
            pass

        if self.log_level != "silent":
            logger.info("[读文件] %s", "；".join(notes))

    # ---------- 命令 ----------

    @filter.command("读文件")
    async def help_cmd(self, event: AstrMessageEvent):
        """说明怎么用。"""
        yield event.plain_result(
            "把 txt / md / csv / json / 代码文件直接发给机器人，"
            "我读完之后你正常提问就行。\n\n"
            "支持：文本、代码、配置、日志等纯文本格式\n"
            "不支持：pdf / docx / xlsx / 图片（需要额外解析库）\n\n"
            "上限：" + f"{self.max_bytes // 1024}KB / 文件，"
            + f"最多读 {self.max_chars} 字"
        )

    async def terminate(self) -> None:
        logger.info("[读文件] 插件已卸载")
