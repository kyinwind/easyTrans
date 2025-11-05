import os
import subprocess
import sys
import time
import traceback
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
import subprocess
# 选择文件对话框
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox
except Exception:
    tk = None

# 进度条
try:
    from tqdm import tqdm
except Exception:
    tqdm = None

# 配置
SUFFIX = " 白话文"
OLLAMA_CMD = "ollama"  # 本机 ollama CLI
MODEL = "deepseek-r1"
INSTRUCTION = "请帮我把文言文翻译成为白话文，以达到通俗易懂。"

# helper: 解析段落样式名得到 heading level
def heading_level(paragraph):
    style = paragraph.style
    if style is None:
        return None
    name = getattr(style, "name", "")
    if not isinstance(name, str):
        return None
    name = name.lower()
    if "heading" in name:
        for i in range(1, 10):
            if f"heading {i}" in name or f"heading{i}" in name:
                return i
    return None


def call_ollama_stream(prompt):
    full_prompt = f"{INSTRUCTION}\n\n原文：\n{prompt}"

    proc = subprocess.Popen(
        [OLLAMA_CMD, "run", MODEL],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        bufsize=1,
    )

    proc.stdin.write(full_prompt)
    proc.stdin.close()

    # 边运行边打印（不会触发 timeout）
    for line in proc.stdout:
        print(line, end="")  # 或累积到结果里

    proc.wait()

def call_ollama(prompt, timeout=600):
    full_prompt = f"{INSTRUCTION}\n\n原文：\n{prompt}"
    try:
        proc = subprocess.run(
            [OLLAMA_CMD, "run", MODEL],
            input=full_prompt,        # ✅ 改这里
            capture_output=True,
            text=True,
            timeout=timeout,
        )
    except FileNotFoundError:
        raise RuntimeError("未找到 ollama 可执行程序，请确保已安装并在 PATH 中。")
    except subprocess.TimeoutExpired:
        raise RuntimeError("调用 ollama 超时。")

    if proc.returncode != 0:
        raise RuntimeError(f"调用 ollama 失败: {proc.stderr.strip()}")
    return proc.stdout.strip()


def translate_paragraphs(paragraph_texts, pause=0.5):
    results = []
    for txt in paragraph_texts:
        if not txt.strip():
            results.append("")
            continue
        print("\n开始翻译段落：", txt)
        out = call_ollama_stream(txt)
        results.append(out)
        time.sleep(pause)
    return results

# 解析输入文档：收集文档开头（在第一个 h4 之前）和所有 h4 章节
def parse_input_h4_sections(input_path):
    doc = Document(input_path)
    paragraphs = doc.paragraphs
    prelude = []  # 段落文本，在第一个 h4 之前，直接复制（不翻译）
    sections = []  # 每个 section: {'heading': text, 'paras':[...]}
    i = 0
    # collect prelude until first h4
    while i < len(paragraphs):
        p = paragraphs[i]
        lvl = heading_level(p)
        if lvl == 4:
            break
        prelude.append({'type': 'para', 'text': p.text or ''} if lvl is None else {'type': 'heading', 'level': lvl, 'text': p.text or ''})
        i += 1

    # collect sections starting at each h4
    while i < len(paragraphs):
        p = paragraphs[i]
        lvl = heading_level(p)
        if lvl == 3:
            heading_text = p.text or ""
            i += 1
            paras = []
            # collect non-heading paragraphs until next h4
            while i < len(paragraphs):
                q = paragraphs[i]
                qlvl = heading_level(q)
                if qlvl == 3:
                    break
                paras.append(q.text or "")
                i += 1
            sections.append({'heading': heading_text, 'paras': paras})
        else:
            # skip other non-h4 content between h4 blocks (treat them as prelude if before any h4)
            # but to keep simple, attach them to prelude if before any h4 (already done), otherwise ignore here
            i += 1
    return prelude, sections

# 判断输出文档中某个 h4 章节是否已被翻译（判断方法：找到同名 h4，且之后有非空段落）
def is_section_done_in_output(output_path, section_heading):
    if not os.path.isfile(output_path):
        return False
    try:
        outdoc = Document(output_path)
    except Exception:
        return False
    paras = outdoc.paragraphs
    i = 0
    while i < len(paras):
        p = paras[i]
        if heading_level(p) == 3 and (p.text or "").strip() == (section_heading or "").strip():
            # look ahead for next non-heading paragraph
            j = i + 1
            while j < len(paras):
                if heading_level(paras[j]) is not None:
                    break
                if (paras[j].text or "").strip():
                    return True
                j += 1
            return False
        i += 1
    return False

# 写入 prelude（仅在没有输出文档时写入）
def write_prelude_to_out(out_doc, prelude):
    for item in prelude:
        if item.get('type') == 'heading':
            lvl = item.get('level') or 1
            out_doc.add_heading(item.get('text') or "", level=min(max(int(lvl), 1), 9))
        else:
            out_doc.add_paragraph(item.get('text') or "")

def pick_input_file():
    if tk is None:
        print("tkinter 不可用，请在命令行中直接指定文件路径。")
        return None
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(title="选择要处理的 Word 文档", filetypes=[("Word 文档", "*.docx")])
    root.update()
    root.destroy()
    return path

def main():
    # 选择输入文档
    input_path = pick_input_file()
    if not input_path:
        print("未选择文件，退出。")
        return

    base, ext = os.path.splitext(input_path)
    output_path = f"{base}{SUFFIX}{ext}"

    try:
        prelude, sections = parse_input_h4_sections(input_path)
    except Exception as e:
        print("解析输入文档失败:", str(e))
        traceback.print_exc()
        sys.exit(1)

    # 计算哪些章节已完成
    done_flags = []
    for s in sections:
        done = is_section_done_in_output(output_path, s['heading'])
        done_flags.append(done)

    # remaining count
    remaining = sum(1 for d in done_flags if not d)
    if remaining == 0:
        print("没有未完成的三级章节要翻译。输出文档:", output_path)
        return

    print(f"输入: {input_path}")
    print(f"输出: {output_path}")
    print(f"总章节数: {len(sections)}, 未完成: {remaining}")

    # 加载（或新建）输出文档
    if os.path.isfile(output_path):
        out_doc = Document(output_path)
        print("检测到已有输出文档，将在现有文档末尾追加未完成章节。")
    else:
        out_doc = Document()
        # write prelude (only when creating new output)
        write_prelude_to_out(out_doc, prelude)
        out_doc.save(output_path)
        print("创建新输出文档并写入开头内容。")

    # progress bar
    if tqdm:
        pbar = tqdm(total=remaining, desc="翻译章节")
    else:
        pbar = None
        print("开始翻译（Ctrl+C 可中断）...")

    try:
        for idx, section in enumerate(sections):
            if done_flags[idx]:
                # 已完成，跳过
                continue
            # 在输出中添加此章节标题（避免重复：如果输出中已存在同名 h4 且无内容，仍添加一个新的标题以写入翻译）
            out_doc.add_heading(section['heading'] or "", level=3)
            # 翻译段落（逐段）
            try:
                translated = translate_paragraphs(section['paras'])
            except KeyboardInterrupt:
                print("\n用户中断（在调用模型时）。保存已完成部分并退出。")
                out_doc.save(output_path)
                if pbar:
                    pbar.close()
                return
            except Exception as e:
                print("翻译章节失败:", str(e))
                # 写入原始段落以占位，或选择继续（这里写入空段以便标记）
                for _ in section['paras']:
                    out_doc.add_paragraph("")  # 占位空段
                out_doc.save(output_path)
                if pbar:
                    pbar.update(1)
                continue

            # 写入翻译后的段落，完成后保存
            for t in translated:
                out_doc.add_paragraph(t)
            out_doc.save(output_path)

            if pbar:
                pbar.update(1)
            else:
                done_so_far = sum(1 for d in done_flags[:idx+1] if d) + 1  # approximate
                print(f"已完成 {done_so_far}/{remaining}")

    except KeyboardInterrupt:
        print("\n用户中断（Ctrl+C）。已保存当前进度:", output_path)
    finally:
        if pbar:
            pbar.close()
        print("已保存:", output_path)

if __name__ == "__main__":
    main()