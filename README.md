# 本地读文件（astrbot_plugin_filereader）

让 AI 真正读到用户发来的**文本文件，以及 PDF / Word / Excel / PPT**。

## 为什么需要这个

AstrBot 自带的文件解析有两个限制：

1. **只支持 Moonshot AI**，而且要自己填 API key
2. **没配 key 就直接放弃**，日志里只留一句 error，用户看到的就是"AI 不读文件"

本插件绕开这一切，**本地直接读**，不依赖任何外部服务。

## 支持的格式

**纯文本 / 代码 / 配置 / 日志**：

```
txt  text  md  markdown  csv  tsv  json  jsonl  yaml  yml
xml  html  htm  css  scss  less
py  js  mjs  ts  jsx  tsx  java  c  h  cpp  hpp  cc
go  rs  php  rb  lua  pl  r  m
sh  bash  zsh  bat  cmd  ps1
sql  ini  cfg  conf  toml  env  properties
log  srt  vtt  tex  rst  gitignore  dockerfile  makefile
```

**办公文档：PDF / Word / Excel / PPT**：

需要四个可选依赖：`pdfminer.six`、`python-docx`、`openpyxl`、`python-pptx`。
装插件时 AstrBot 会自动装；装不上也不影响启动，只是那类文件会明确提示读不了。

| 格式 | 读什么 |
|---|---|
| PDF | 文字层。扫描件/纯图片 PDF 提不出字，会如实说明 |
| Word (.docx) | 正文段落 + 表格 |
| Excel (.xlsx) | 每个工作表逐行读出，按 `列 \| 列` 拼，超过 1000 行的部分会标注没读 |
| PPT (.pptx) | 每页的文字框 + 表格，按页编号 |

**明确不支持的**（会告诉你原因，不假装读过）：

| 格式 | 原因 |
|---|---|
| doc / xls / ppt | 老二进制格式，另存为 docx / xlsx / pptx 即可 |
| 图片 | 需要 OCR |
| zip/rar/7z | 不解压 |

## 用法

直接把文件发给机器人，然后正常提问：

```
[发送 会议记录.txt]
这个文件里提到哪些待办事项？
```

插件会读出内容注入上下文，AI 基于它回答。

`/读文件` 可以查看用法和当前限额。

## 配置

| 键 | 默认 | 说明 |
|---|---|---|
| `enabled` | 开 | 总开关 |
| `max_kb` | 512 | 单文件大小上限 |
| `max_chars` | 12000 | 最多注入多少字 |
| `include_name` | 开 | 注入时标注文件名和字数 |
| `log_level` | info | 设 silent 不刷日志 |

## 技术细节

- **编码自动识别**：依次尝试 utf-8-sig / utf-8 / gb18030 / gbk / big5 / utf-16，中文乱码概率很低
- **二进制探测**：前 4KB 出现 NUL 字节就判定为二进制，不会把图片当文本读出一堆乱码
- **超长截断**：超过 `max_chars` 只读前面部分，并在头部注明"只读了前 N 字"
- **回复消息也能读**：引用一条带文件的消息再提问，同样能识别


## 关于作者

- GitHub：<https://github.com/MaikDhyana>
- B 站：<https://space.bilibili.com/3546811396524862>
- 爱发电（打赏 / 定制）：<https://afdian.com/a/MaikDhyana>

插件有问题、想要新格式、想让插件对接你自己的系统，都可以来找我。

> **插件完全免费**：下载、安装、使用都不要钱，功能没有任何限制。
> 爱发电那个链接纯属自愿——觉得顺手再给，不给也照样用，两个版本一模一样。
