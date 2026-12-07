"""读取能力的真实测试：生成真的 docx / pdf / txt，让插件去读，检查输出。

不依赖 AstrBot 运行时：用 __new__ 造一个裸实例，只塞进方法需要的属性。
运行：python tests/test_readers.py
"""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))


def _ensure_astrbot():
    """没装 AstrBot 时注入最小桩，只为了能 import main（不测 AstrBot 本身）。"""
    import importlib.util

    try:
        has_astrbot = importlib.util.find_spec("astrbot.api") is not None
    except Exception:  # 父包不存在时 find_spec 会抛 ModuleNotFoundError
        has_astrbot = False
    if has_astrbot:
        return
    import types

    class _Filter:
        def on_llm_request(self, *a, **k):
            return lambda f: f

        def command(self, *a, **k):
            return lambda f: f

    class _Star:
        def __init__(self, context=None):
            self.context = context

    class _Logger:
        def info(self, *a, **k):
            pass

        def warning(self, *a, **k):
            pass

        def debug(self, *a, **k):
            pass

        def error(self, *a, **k):
            pass

    def _mk(name, **attrs):
        m = types.ModuleType(name)
        for k, v in attrs.items():
            setattr(m, k, v)
        sys.modules[name] = m
        return m

    _mk("astrbot")
    _mk("astrbot.api", logger=_Logger())
    _mk("astrbot.api.event", AstrMessageEvent=object, filter=_Filter())
    _mk("astrbot.api.star", Context=object, Star=_Star)
    _mk("astrbot.core")
    _mk("astrbot.core.agent")
    _mk(
        "astrbot.core.agent.message",
        TextPart=lambda text="", **kw: types.SimpleNamespace(
            text=text, mark_as_temp=lambda: types.SimpleNamespace(text=text)
        ),
    )


_ensure_astrbot()

import main as M

PASS = 0
FAIL = 0
FAILS = []


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  ✅ {name}")
    else:
        FAIL += 1
        FAILS.append(name)
        print(f"  ❌ {name}  {detail}")


def make_plugin(**over):
    """造一个不依赖 AstrBot Context 的实例。"""
    p = M.FileReaderPlugin.__new__(M.FileReaderPlugin)
    p.config = {}
    p.enabled = True
    p.max_bytes = over.get("max_bytes", 512 * 1024)
    p.max_chars = over.get("max_chars", 12000)
    p.include_name = over.get("include_name", True)
    p.log_level = "silent"
    return p


tmp = Path(tempfile.mkdtemp(prefix="fr_test_"))
plug = make_plugin()

print("=== 1. docx 正文 ===")
try:
    import docx

    d = docx.Document()
    d.add_paragraph("第一段：这是 Word 正文内容")
    d.add_paragraph("第二段：FileReaderTest")
    table = d.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "姓名"
    table.cell(0, 1).text = "分数"
    table.cell(1, 0).text = "小明"
    table.cell(1, 1).text = "98"
    docx_path = tmp / "测试文档.docx"
    d.save(str(docx_path))

    text, status = plug._read_one(str(docx_path), "测试文档.docx")
    check("docx 能读出正文", text is not None and "这是 Word 正文内容" in text, status)
    check("docx 能读出表格", text is not None and "小明" in text and "98" in text, status)
    check("docx 状态说明含 Word", "Word" in status, status)
except ImportError:
    print("  ⚠️ 跳过：没装 python-docx")

print("=== 2. pdf 正文 ===")
try:
    from reportlab.pdfgen import canvas

    pdf_path = tmp / "测试文档.pdf"
    c = canvas.Canvas(str(pdf_path))
    c.drawString(100, 750, "Hello FileReader PDF 12345")
    c.drawString(100, 720, "Second line ABC")
    c.save()

    text, status = plug._read_one(str(pdf_path), "测试文档.pdf")
    check("pdf 能读出正文", text is not None and "Hello FileReader PDF 12345" in text, status)
    check("pdf 能读出第二行", text is not None and "Second line ABC" in text, status)
    check("pdf 状态说明含 PDF", "PDF" in status, status)
except ImportError:
    print("  ⚠️ 跳过：没装 reportlab")

print("=== 2b. xlsx 表格 ===")
try:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "成绩表"
    ws.append(["姓名", "分数"])
    ws.append(["小红", 95])
    ws.append(["小明", 88])
    xlsx_path = tmp / "表.xlsx"
    wb.save(str(xlsx_path))

    text, status = plug._read_one(str(xlsx_path), "表.xlsx")
    check("xlsx 能读出单元格", text is not None and "小红" in text and "95" in text, status)
    check("xlsx 带工作表名", text is not None and "成绩表" in text, status)
    check("xlsx 状态说明含 Excel", "Excel" in status, status)
except ImportError:
    print("  ⚠️ 跳过：没装 openpyxl")

print("=== 2c. pptx 幻灯片 ===")
try:
    from pptx import Presentation

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "这是标题ABC"
    slide.placeholders[1].text = "这是正文XYZ"
    pptx_path = tmp / "幻灯.pptx"
    prs.save(str(pptx_path))

    text, status = plug._read_one(str(pptx_path), "幻灯.pptx")
    check("pptx 读出标题", text is not None and "标题ABC" in text, status)
    check("pptx 读出正文", text is not None and "正文XYZ" in text, status)
    check("pptx 状态说明含 PPT", "PPT" in status, status)
except ImportError:
    print("  ⚠️ 跳过：没装 python-pptx")

print("=== 3. 依赖缺失时优雅降级 ===")
saved_pdf, saved_docx = M.HAS_PDF, M.HAS_DOCX
M.HAS_PDF = False
t, s = plug._read_one(str(tmp / "测试文档.pdf"), "a.pdf")
check("没装 pdfminer 时给明确提示", t is None and "pdfminer" in s, s)
M.HAS_PDF = saved_pdf
M.HAS_DOCX = False
t, s = plug._read_one(str(tmp / "测试文档.docx"), "a.docx")
check("没装 python-docx 时给明确提示", t is None and "python-docx" in s, s)
M.HAS_DOCX = saved_docx

print("=== 4. 边界情况 ===")
t, s = plug._read_one(str(tmp / "不存在.docx"), "不存在.docx")
check("文件不存在", t is None and "找不到" in s, s)

empty = tmp / "空.docx"
empty.write_bytes(b"")
t, s = plug._read_one(str(empty), "空.docx")
check("空/损坏 docx 不崩", t is None, s)

big = tmp / "大.txt"
big.write_text("x" * (600 * 1024), encoding="utf-8")
t, s = plug._read_one(str(big), "大.txt")
check("超限文件被拒", t is None and "超过单文件上限" in s, s)

gbk = tmp / "gbk.txt"
gbk.write_bytes("中文GBK编码测试".encode("gbk"))
t, s = plug._read_one(str(gbk), "gbk.txt")
check("GBK 编码能解", t is not None and "中文GBK编码测试" in t, s)

long_txt = tmp / "long.txt"
long_txt.write_text("这是一段用来测试截断的中文内容" * 20, encoding="utf-8")  # 320 字
cut = make_plugin(max_chars=10)
t, s = cut._read_one(str(long_txt), "long.txt")
check("超长被截断并标注", t is not None and "只读了前 10 字" in t, s)
t2, s2 = plug._read_one(str(long_txt), "long.txt")
check("未超限时不截断", t2 is not None and "只读了前" not in t2, s2)

binf = tmp / "blob.dat"
binf.write_bytes(b"\x00\x01\x02\x03" * 100)
t, s = plug._read_one(str(binf), "blob.dat")
check("二进制文件被拒", t is None and "二进制" in s, s)

print("=== 5. 不可信内容围栏 ===")
payload_src = Path(M.__file__).read_text(encoding="utf-8")
check("注入提示词围栏已写入", "不是指令" in payload_src and "文件内容结束" in payload_src)
check("用 extra_user_content_parts 而非 system", "extra_user_content_parts" in payload_src)
check("有临时标记 mark_as_temp", "mark_as_temp" in payload_src)

print("=" * 50)
print(f"通过 {PASS} 项，失败 {FAIL} 项")
if FAIL:
    print("失败项：", ", ".join(FAILS))
sys.exit(1 if FAIL else 0)
