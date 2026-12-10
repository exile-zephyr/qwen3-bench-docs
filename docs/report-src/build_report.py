"""Build the final course report (docx).

Sections follow the assignment: 背景, 方法, 数据, 结果, 分析.
Run with the bundled python that has python-docx installed.
"""

import os
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = os.path.dirname(os.path.abspath(__file__))
RESULTS = os.path.join(ROOT, "..", "core", "bench-qwen3", "results")
SHOTS = os.path.join(ROOT, "shots")
OUT = os.path.join(ROOT, "项目报告-Qwen3-0.6B-端侧推理优化.docx")

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
sec.left_margin = sec.right_margin = Cm(2.5)
sec.top_margin = sec.bottom_margin = Cm(2.5)

normal = doc.styles["Normal"]
normal.font.name = "宋体"
normal.font.size = Pt(10.5)
normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
normal.paragraph_format.line_spacing = 1.32
normal.paragraph_format.space_after = Pt(3)


def h(text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        run.font.name = "黑体"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        run.font.color.rgb = RGBColor(0, 0, 0)
    return p


def para(text, bold=False, indent=True):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.74)
    run = p.add_run(text)
    run.bold = bold
    return p


def bullet(text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.line_spacing = 1.35
    p.add_run(text)


def table(headers, rows, widths=None, caption=None):
    if caption:
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = cap.add_run(caption)
        r.bold = True
        r.font.size = Pt(9)
        cap.paragraph_format.keep_with_next = True
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, x in enumerate(headers):
        cell = t.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(str(x))
        run.bold = True
        run.font.size = Pt(9)
    for row in rows:
        cells = t.add_row().cells
        for i, x in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(str(x))
            run.font.size = Pt(9)
    if widths:
        for i, w in enumerate(widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)
    for row in t.rows[:-1]:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.keep_with_next = True
    doc.add_paragraph()



def trimmed(src, name):
    """Crop near-black borders of a console screenshot."""
    from PIL import Image
    im = Image.open(src).convert("L")
    w, h = im.size
    px = im.load()
    rows = [y for y in range(h) if any(px[x, y] > 40 for x in range(0, w, 2))]
    cols = [x for x in range(w) if any(px[x, y] > 40 for y in range(0, h, 2))]
    if not rows or not cols:
        return src
    top, bottom = max(rows[0] - 8, 0), min(rows[-1] + 12, h)
    left, right = max(cols[0] - 8, 0), min(cols[-1] + 12, w)
    out = os.path.join(SHOTS, name)
    Image.open(src).crop((left, top, right, bottom)).save(out)
    return out


def image(path, width_cm, caption):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(path, width=Cm(width_cm))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = cap.add_run(caption)
    r.font.size = Pt(9)


# title
t = doc.add_paragraph()
t.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = t.add_run("Qwen3-0.6B 端侧推理优化")
r.bold = True
r.font.size = Pt(20)
r.font.name = "黑体"
r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
s = doc.add_paragraph()
s.alignment = WD_ALIGN_PARAGRAPH.CENTER
s.add_run("计算机组成与体系结构 期末项目报告").font.size = Pt(12)

# 一、背景
h("一、背景", 1)
para("大语言模型正在从云端下沉到个人设备。端侧部署的约束不是算力峰值，而是内存容量、内存带宽和功耗："
     "模型权重必须完整放进内存，每生成一个 token 都要把权重读一遍，因此解码阶段的吞吐几乎由内存带宽决定。"
     "Qwen3-0.6B 属于这一场景的典型小模型（5.96 亿参数，FP16 约 1.2 GB），适合在普通笔记本上验证量化、"
     "线程调度与缓存策略的影响。")
para("本项目要回答的问题是：在同一台机器上，模型量化档位、线程数、KV cache 类型、上下文长度、"
     "批大小与编译选项，分别把吞吐、延迟和内存推到什么程度，哪些组合是真正划算的。"
     "所有结论来自本机实测，不引用外部跑分。")

# 二、方法
h("二、方法", 1)
h("2.1 实验环境", 2)
table(["项目", "配置"], [
    ["CPU", "Intel Core i7-14700HX，8 个 P 核（每核 2 线程）+ 12 个 E 核，共 28 逻辑核"],
    ["内存", "15.8 GiB"],
    ["操作系统", "Windows 10.0.26300"],
    ["编译器", "MSVC 19.41.34123（Visual Studio 2022 17.11）"],
    ["构建", "CMake 3.29.5，Release，GGML_NATIVE=ON，OpenMP 开启"],
    ["推理引擎", "llama.cpp（master 快照，llama-bench/llama-server 实测版本 1.1.0-dev）"],
    ["模型", "Qwen3-0.6B GGUF（Q2_K 至 Q8_0 六档，ModelScope 下载，SHA256 校验）"],
], widths=[3.5, 12.0], caption="表 1 实验环境")

h("2.2 测量方法", 2)
para("吞吐用 llama.cpp 自带的 llama-bench 测量：prefill 固定 512 token 提示，decode 固定生成 128 token，"
     "每项重复 5 次（线程扫描为 3 次），取均值与标准差，输出 CSV 原样归档。指标口径如下：")
bullet("tg128：decode 阶段每秒生成 token 数，反映内存带宽利用；")
bullet("pp512：prefill 阶段每秒处理 token 数，反映计算吞吐；")
bullet("有效带宽 = tg128 × 模型字节数，再除以 STREAM 实测峰值带宽得到占比；")
bullet("峰值内存：llama-cli 以 --load-mode none 加载（禁用 mmap），20 ms 采样进程工作集取最大值；")
bullet("质量：llama-perplexity 在固定语料上测 PPL，语料由仓库文档拼接（20 万字符，SHA256 记录）。")
para("STREAM 基准（OpenMP，三个 256 MiB 数组）测得本机 copy 峰值 33.34 GB/s、triad 峰值 34.06 GB/s，"
     "作为带宽占比的分母。")
para("正确性用贪心一致性检查：同一提示、temperature 0、top_k 1，在 1/8/28 线程与不同批大小下比较输出文本，"
     "必须逐字相同，以排除“快是因为算错了”。")

h("2.3 实验设计", 2)
bullet("量化：Q2_K、Q3_K_M、Q4_K_M、Q5_K_M、Q6_K、Q8_0 六档，28 线程，比较吞吐、内存与 PPL；")
bullet("线程：1 至 28 线程扫描，并用 --cpu-mask 区分 P 核（0-15）与 E 核（16-27）；")
bullet("KV cache：f16 与 q8_0 两种类型，上下文深度 0/2048/8192；")
bullet("批大小：-b 512/2048/4096 与 -ub 128/512/1024；")
bullet("编译变体：GGML_NATIVE 开/关、OpenMP 开/关；")
bullet("并发：llama-server 单机压测，并发 1/2/4/8，每请求 64 token。")

h("2.4 可复现性", 2)
para("全部实验放在 llama.cpp fork 的 bench-qwen3 目录：scripts 下是构建、下载、跑分、内存、perplexity、"
     "一致性校验与分析脚本，results 下是原始 CSV、JSON、表格与图。run_all.ps1 一条命令即可重跑全流程"
     "（约 40 分钟），-Quick 模式约 30 秒完成自检。模型文件按 SHA256 校验，语料按固定规则生成，"
     "参数与测量口径写在 README 中。")
image(trimmed(os.path.join(SHOTS, "1-env-build.png"), "1-env-trim.png"), 15.5,
      "图 1 实验环境与构建版本（CPU、MSVC、CMake、llama-bench 与模型文件）")

# 三、数据
h("三、数据", 1)
h("3.1 量化档位", 2)
table(["量化", "模型 MiB", "pp512 t/s", "tg128 t/s", "tg GB/s", "占峰值", "峰值内存 MiB", "PPL"], [
    ["Q2_K", "276.8", "784.1", "75.5", "21.92", "64.4%", "596.4", "33.61"],
    ["Q3_K_M", "325.4", "856.4", "66.2", "22.58", "66.3%", "644.5", "21.83"],
    ["Q4_K_M", "372.7", "935.7", "65.1", "25.45", "74.7%", "692.5", "20.23"],
    ["Q5_K_M", "418.2", "797.9", "55.7", "24.42", "71.7%", "738.7", "19.61"],
    ["Q6_K", "466.5", "772.8", "52.8", "25.84", "75.9%", "786.2", "19.47"],
    ["Q8_0", "604.1", "456.2", "44.8", "28.35", "83.2%", "913.0", "19.12"],
], widths=[1.8, 2.0, 2.2, 2.2, 1.9, 1.6, 2.4, 1.6],
   caption="表 2 六档量化的吞吐、内存与质量（28 线程，同一次会话）")
image(os.path.join(RESULTS, "fig-d2.png"), 15.5, "图 2 吞吐与质量随模型大小的变化")

h("3.2 线程扩展与 P/E 核", 2)
table(["线程", "1", "2", "4", "6", "8", "10", "12", "14", "16", "20", "24", "28"], [
    ["tg128", "36.0", "57.4", "71.8", "75.1", "73.0", "71.8", "71.7", "71.7", "71.7", "69.9", "68.3", "61.1"],
    ["pp512", "149.7", "280.6", "504.5", "629.9", "744.0", "729.5", "800.7", "841.3", "940.0", "901.9", "897.5", "891.1"],
], widths=[2.0] + [1.15] * 12, caption="表 3 线程数与吞吐（Q4_K_M，单位 t/s）")
table(["亲和性配置", "tg128 t/s", "pp512 t/s"], [
    ["P 核 8 线程（0x5555）", "62.0", "726.8"],
    ["P 核 8 线程 + strict", "67.0", "787.5"],
    ["P 核 16 线程（0xFFFF）", "72.5", "931.7"],
    ["E 核 12 线程", "48.6", "421.6"],
    ["E 核 8 线程", "50.3", "331.7"],
], widths=[6.0, 3.5, 3.5], caption="表 4 P/E 核亲和性（Q4_K_M）")
image(os.path.join(RESULTS, "fig-d3.png"), 15.5, "图 3 线程扩展曲线与 P/E 核对比")

h("3.3 KV cache、上下文与批大小", 2)
table(["KV 类型", "深度 0", "深度 2048", "深度 8192"], [
    ["f16 tg128", "71.9", "35.2", "11.0"],
    ["f16 pp512", "701.4", "369.6", "141.9"],
    ["q8_0 tg128", "73.0", "34.5", "14.4"],
    ["q8_0 pp512", "405.8", "92.5", "23.9"],
], widths=[4.5, 3.5, 3.5, 3.5], caption="表 5 KV 类型与上下文深度（Q4_K_M，8 线程，单位 t/s）")
table(["KV 类型", "512", "2048", "8192"], [
    ["f16 峰值内存 MiB", "516.3", "683.7", "1355.8"],
    ["q8_0 峰值内存 MiB", "492.8", "582.5", "939.5"],
], widths=[5.5, 3.5, 3.5, 3.5], caption="表 6 上下文长度与峰值内存（Q4_K_M）")
image(os.path.join(RESULTS, "fig-d4.png"), 15.5, "图 4 上下文深度对 decode/prefill 的影响与内存曲线")

h("3.4 批大小、编译变体与并发", 2)
table(["-b / -ub", "512/512", "2048/128", "2048/512", "4096/1024"],
      [["pp512 t/s", "698.8", "722.1", "723.4", "766.3"]],
      widths=[3.0] * 5, caption="表 7 批大小对 prefill 的影响（Q4_K_M，8 线程）")
table(["构建", "pp512 t/s", "tg128 t/s"], [
    ["native + OpenMP", "760.3", "61.6"],
    ["generic + OpenMP", "672.4", "62.8"],
    ["native，无 OpenMP", "621.4", "54.9"],
], widths=[6.0, 3.5, 3.5], caption="表 8 编译变体对比（Q4_K_M，8 线程）")
table(["并发数", "1", "2", "4", "8"], [
    ["聚合吞吐 t/s", "49.6", "99.0", "156.4", "190.3"],
    ["单请求延迟 s", "1.29", "1.28", "1.63", "2.08"],
], widths=[4.0] + [3.0] * 4, caption="表 9 llama-server 并发压测（每请求 64 token）")
image(os.path.join(RESULTS, "fig-d5.png"), 15.5, "图 5 编译变体与并发吞吐")
image(trimmed(os.path.join(SHOTS, "2-bench-raw.png"), "2-bench-raw-trim.png"), 15.0, "图 6 llama-bench 原始运行输出（8 线程，Q4_K_M）")

# 四、结果
h("四、结果", 1)
para("把测量结果按五个维度归纳：")
para("（1）量化档位。tg128 从 Q2_K 的 75.5 t/s 单调降到 Q8_0 的 44.8 t/s，与模型大小近似成反比；"
     "有效带宽从 21.92 GB/s 升到 28.35 GB/s，占 STREAM 峰值的 64.4% 到 83.2%。"
     "prefill 在 Q4_K_M 达到最高的 935.7 t/s，Q8_0 降到 456.2 t/s。PPL 从 33.61 降到 19.12，"
     "但 Q4_K_M 之后收益迅速收窄。")
para("（2）线程扩展。decode 在 6 线程达到峰值 75.1 t/s（有效带宽 29.35 GB/s，占峰值 86.2%），"
     "2 到 16 线程维持在 71 至 72 t/s 的平台，28 线程反而降到 61.1 t/s（70.1%）。"
     "prefill 则持续上升到 16 线程的 940.0 t/s，28 线程回落到 891.1 t/s。")
para("（3）P/E 核。P 核 16 线程 72.5 t/s，E 核 12 线程只有 48.6 t/s；显式把 8 个线程绑定到 P 核得到 62.0 t/s，"
     "反而低于不绑定的 73.0 t/s，加 strict 后为 67.0 t/s。")
para("（4）KV cache。f16 每 token 占 0.109 MiB，q8_0 占 0.058 MiB；8k 上下文内存从 1355.8 MiB 降到 "
     "939.5 MiB（-31%）。同一深度下 q8_0 的 decode 略快（8k 时 14.4 对 11.0 t/s），但 prefill 明显变慢"
     "（8k 时 23.9 对 141.9 t/s）。")
para("（5）编译与并发。GGML_NATIVE 让 prefill 提升 13%（760.3 对 672.4），decode 基本不变；"
     "关闭 OpenMP 使 prefill 降 18%、decode 降 11%。llama-server 在 8 并发时聚合吞吐 190.3 t/s，"
     "为单请求的 3.8 倍，延迟从 1.29 s 升到 2.08 s。")
image(trimmed(os.path.join(SHOTS, "3-verify.png"), "3-verify-trim.png"), 13.5, "图 7 贪心输出一致性检查（五种配置逐字相同）")

# 五、分析
h("五、分析", 1)
h("5.1 decode 是带宽受限，prefill 是计算受限", 2)
para("把 tg128 乘以模型字节数得到有效带宽，六档量化落在 21.9 至 28.4 GB/s，对应 STREAM 峰值的 64% 至 83%。"
     "这说明 decode 的每步开销主要是把权重从内存搬到计算单元，而不是乘加运算本身：模型越大，"
     "每 token 搬运的字节越多，tokens/s 越低。Q2_K 的有效带宽只有 64.4%，低于 Q4_K_M 的 74.7%，"
     "原因是低位 K-quant 的反量化指令更多，单位字节的有效吞吐被计算开销吃掉；Q8_0 反量化最轻，达到 83.2%。")
para("prefill 的行为完全不同：它一次处理整段提示，算术强度高，随线程数持续扩展（16 线程 6.28 倍），"
     "且对指令集敏感（GGML_NATIVE 提升 13%）。两类负载的瓶颈不同，最优线程数也不同。")

h("5.2 线程超过带宽上限只增加开销", 2)
para("decode 在 6 线程就到顶，之后平台化，28 线程下降 15%。原因是 28 个逻辑核里有 12 个 E 核，"
     "E 核单核吞吐约为 P 核的三分之二（P16 72.5 对 E12 48.6 t/s）；当线程数超过带宽能支撑的并发度，"
     "多出的线程只会带来调度、同步和缓存争用。E 核 8 线程（50.3）不低于 12 线程（48.6），"
     "也说明 E 核侧同样先撞带宽墙。")
para("显式绑核比不绑更慢，是因为 Windows 调度器在不受限时可以把线程在 28 个逻辑核间迁移，"
     "并利用 SMT 兄弟线程与频率调节；硬绑 8 个逻辑核反而限制了这种调度空间。"
     "因此实践建议是不绑核，直接把 -t 设为 6 至 8。")

h("5.3 KV cache 用内存换 prefill", 2)
para("KV 的理论大小可以直接算出来：28 层、8 个 KV 头、head_dim 128，f16 每 token 为 "
     "2 x 28 x 8 x 128 x 2 B = 114,688 B，约 0.109 MiB；实测 (1355.8 - 516.3) / 7680 = 0.1093 MiB/token，"
     "与理论吻合。q8_0 每 32 个值用 34 B（32 个 int8 加 fp16 scale），理论 0.0581 MiB/token，实测 0.0582。")
para("q8_0 的代价集中在 prefill：它必须开启 flash attention，而本机 CPU 后端的 FA 预填充路径效率明显低于"
     "默认路径，8k 深度下 prefill 只剩 f16 的 17%。decode 反而略快，因为注意力每次少读一半 KV。"
     "结论是短上下文、prefill 为主的场景不要开 KV 量化；长上下文且内存紧张时才划算。")

h("5.4 批处理把空闲带宽换成吞吐", 2)
para("单请求时 decode 只用到约 28 GB/s 带宽中的一部分；llama-server 把 8 条序列拼成一个 batch，"
     "每步只读一次权重却服务 8 条序列，聚合吞吐升到 190.3 t/s，延迟只增加 61%。"
     "这说明端侧设备在多人共享一个模型时仍有明显的吞吐余量，代价是尾部延迟。")
para("批大小对 prefill 影响有限（4096/1024 比默认高 6%），说明默认的 2048/512 已经接近这台机器的计算与"
     "缓存平衡点。")

h("5.5 数据可信度与局限", 2)
para("所有数值来自本机实测，原始 CSV 与日志随仓库提交；同一配置在不同会话间存在约 10% 至 15% 的漂移"
     "（例如 Q4_K_M 的 tg128 在四次会话中为 73.6、65.1、73.0、61.6 t/s），与笔记本热状态和功耗策略有关，"
     "因此文中只做同会话内的相对比较。PPL 使用仓库文档拼接的固定语料，适合比较档位之间的相对质量，"
     "不等同于公开基准分数。")

h("5.6 结论", 2)
para("在这台 28 线程的笔记本 CPU 上跑 Qwen3-0.6B，最划算的端侧配置是：Q4_K_M 量化、8 线程、不绑核、"
     "f16 KV、短上下文；此时 decode 约 73 t/s、prefill 约 744 t/s、内存约 690 MiB、PPL 20.23。"
     "需要多用户并发时改用 llama-server，8 并发可把聚合吞吐推到 190 t/s。"
     "数据同时说明：decode 的优化空间受内存带宽硬约束，单纯堆线程没有意义；"
     "真正的收益来自选对量化档位、把线程数放在平台区、以及用批处理摊薄权重读取。")

doc.save(OUT)
print("saved", OUT)
