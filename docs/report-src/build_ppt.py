"""Build the defense slide deck (16:9) for the course project."""

import os
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Cm, Pt

ROOT = os.path.dirname(os.path.abspath(__file__))
RESULTS = os.path.join(ROOT, "..", "core", "bench-qwen3", "results")
OUT = os.path.join(ROOT, "答辩-Qwen3-0.6B-端侧推理优化.pptx")

prs = Presentation()
prs.slide_width, prs.slide_height = Cm(33.867), Cm(19.05)
BLANK = prs.slide_layouts[6]
DARK = RGBColor(0x22, 0x22, 0x22)
ACCENT = RGBColor(0x1F, 0x6F, 0xB2)


def slide(title, subtitle=None):
    s = prs.slides.add_slide(BLANK)
    bar = s.shapes.add_shape(1, Cm(0), Cm(0), prs.slide_width, Cm(0.55))
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT
    bar.line.fill.background()
    tb = s.shapes.add_textbox(Cm(1.6), Cm(1.0), Cm(30.5), Cm(1.8))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.size = Pt(30)
    r.font.bold = True
    r.font.color.rgb = DARK
    if subtitle:
        p2 = tb.text_frame.add_paragraph()
        r2 = p2.add_run()
        r2.text = subtitle
        r2.font.size = Pt(14)
        r2.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
    return s


def body(s, lines, size=16, top=3.4, left=1.8, width=30.0):
    tb = s.shapes.add_textbox(Cm(left), Cm(top), Cm(width), Cm(14.0))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(8)
        r = p.add_run()
        r.text = line
        r.font.size = Pt(size)
        r.font.color.rgb = DARK


def picture(s, path, left, top, height):
    s.shapes.add_picture(path, Cm(left), Cm(top), height=Cm(height))


def picture_w(s, path, left, top, width):
    s.shapes.add_picture(path, Cm(left), Cm(top), width=Cm(width))


# 1 title
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(1, Cm(0), Cm(0), prs.slide_width, prs.slide_height)
bg.fill.solid()
bg.fill.fore_color.rgb = RGBColor(0x11, 0x11, 0x11)
tb = s.shapes.add_textbox(Cm(2.4), Cm(6.4), Cm(29), Cm(3))
p = tb.text_frame.paragraphs[0]
r = p.add_run()
r.text = "Qwen3-0.6B 端侧推理优化"
r.font.size = Pt(44)
r.font.bold = True
r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
p2 = tb.text_frame.add_paragraph()
r2 = p2.add_run()
r2.text = "量化 · 线程调度 · KV cache · 并发吞吐"
r2.font.size = Pt(20)
r2.font.color.rgb = RGBColor(0xBB, 0xBB, 0xBB)
p3 = tb.text_frame.add_paragraph()
r3 = p3.add_run()
r3.text = "张云智  2024141530127"
r3.font.size = Pt(18)
r3.font.color.rgb = RGBColor(0xEE, 0xEE, 0xEE)
p3.space_before = Pt(18)
p4 = tb.text_frame.add_paragraph()
r4 = p4.add_run()
r4.text = "计算机组成与体系结构 期末项目 · llama.cpp + Qwen3-0.6B（CPU 单机）"
r4.font.size = Pt(14)
r4.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

# 2 背景
s = slide("一、背景：端侧推理的瓶颈不是算力", "5.96 亿参数、1.2 GB 权重，普通笔记本即可运行")
body(s, [
    "端侧部署的硬约束：内存容量、内存带宽、功耗。",
    "decode 每生成一个 token，都要把全部权重从内存读一遍 → 吞吐由带宽决定。",
    "prefill 一次处理整段提示，算术强度高 → 吞吐由算力决定。",
    "要回答：量化档位、线程数、KV 类型、上下文、批大小、编译选项，各把性能推到什么程度？",
], size=17)

# 3 方法
s = slide("二、方法：统一测法，全部实测", "llama-bench / llama-perplexity / STREAM / 贪心一致性校验")
body(s, [
    "平台：i7-14700HX（8 P 核 + 12 E 核，28 线程）、15.8 GiB、Windows、MSVC 19.41 + CMake 3.29",
    "吞吐：llama-bench，pp512（prefill）与 tg128（decode），每项重复 5 次取均值±标准差",
    "内存：llama-cli --load-mode none + 20 ms 采样峰值 RSS（排除页缓存干扰）",
    "质量：llama-perplexity，固定语料（仓库文档拼接，20 万字符，SHA256 记录）",
    "带宽：STREAM（OpenMP，3×256 MiB）实测 copy 33.34 / triad 34.06 GB/s",
    "正确性：同一提示贪心解码，不同 -t/-b 输出必须逐字一致",
], size=15)

# 4 量化
s = slide("三、量化：Q4_K_M 是甜点", "Q2_K → Q8_0（28 线程，同会话）")
picture_w(s, os.path.join(RESULTS, "fig-d2.png"), 1.0, 6.2, 19.0)
body(s, [
    "tg128：75.5 → 44.8 t/s，与模型大小成反比",
    "有效带宽：21.9 → 28.4 GB/s（峰值 64%–83%）",
    "PPL：33.61 → 19.12，Q4 之后收益迅速收窄",
], size=15, top=5.2, left=21.6, width=11.0)

# 5 线程
s = slide("四、线程：decode 6 线程到顶，prefill 还能涨", "28 线程反而比 6 线程慢 19%")
picture_w(s, os.path.join(RESULTS, "fig-d3.png"), 1.0, 6.4, 18.6)
body(s, [
    "decode 6 线程 75.1 t/s（带宽 86%）",
    "28 线程 61.1 t/s（70%）：多出的线程只增加开销",
    "prefill 16 线程 940 t/s 最高",
    "P 核约为 E 核单核吞吐的 1.5 倍",
    "绑核更慢（62.0 对 73.0）→ 不要绑",
], size=14, top=4.4, left=21.6, width=11.2)

# 6 KV
s = slide("五、KV cache：省内存，但拖慢 prefill", "f16 0.109 MiB/token，q8_0 0.058 MiB/token（实测=理论）")
body(s, [
    "8k 上下文内存：1355.8 MiB → 939.5 MiB（-31%）",
    "q8_0 必须开 flash attention，CPU 后端 FA prefill 慢 2–6 倍",
    "decode 在深上下文略快（少读一半 KV）",
    "结论：短上下文/prefill 为主不要开；长上下文且内存紧张才用",
], size=16)
picture(s, os.path.join(RESULTS, "fig-d4.png"), 1.6, 9.6, 8.6)

# 7 构建与并发
s = slide("六、编译选项与并发批处理", "GGML_NATIVE 利好 prefill；批处理把空闲带宽换成吞吐")
picture_w(s, os.path.join(RESULTS, "fig-d5.png"), 1.0, 6.4, 18.6)
body(s, [
    "native vs generic：prefill +13%，decode 持平",
    "关 OpenMP：prefill -18%，decode -11%",
    "llama-server 8 并发：49.6 → 190.3 t/s（3.8×）",
    "延迟 1.29 → 2.08 s（+61%）",
], size=14, top=5.2, left=21.0, width=11.8)

# 8 分析
s = slide("七、分析：两类负载，两套瓶颈", "decode 撞带宽墙，prefill 吃算力")
body(s, [
    "decode：有效带宽 21.9–28.4 GB/s，达 STREAM 峰值 64%–83%，与模型字节数成反比",
    "低位 K-quant 反量化开销大（Q2_K 仅 64%），Q8_0 最轻（83%）",
    "线程超过带宽上限 → 调度/同步/缓存争用，吞吐反降",
    "KV 内存公式：28 层 × 8 KV 头 × 128 维 × 2 B × 2（K/V）= 0.109 MiB/token，实测吻合",
    "批处理：8 条序列共享一次权重读取，聚合吞吐 3.8×，代价是尾部延迟",
], size=16)

# 9 结论
s = slide("八、结论：端侧最优配置", "同一台机器上的可复现结论")
body(s, [
    "推荐：Q4_K_M + 8 线程 + 不绑核 + f16 KV + 短上下文",
    "指标：decode ≈73 t/s、prefill ≈744 t/s、内存 ≈690 MiB、PPL 20.23",
    "多用户场景：llama-server 4–8 并发，聚合 156–190 t/s",
    "decode 的优化空间受内存带宽硬约束，堆线程无意义；收益来自选档位、放对线程数、摊薄权重读取",
], size=17)

# 10 复现
s = slide("九、可复现", "两个 GitHub 仓库 + 一键脚本")
body(s, [
    "核心仓库：github.com/exile-zephyr/llama.cpp（分支 course/qwen3-bench，bench-qwen3/）",
    "资料仓库：github.com/exile-zephyr/qwen3-bench-docs",
    "一键复现：run_all.ps1（全量约 40 分钟，-Quick 约 30 秒自检）",
    "原始数据：results/raw（CSV/JSON），表与图由 analyze*.py 从原始数据生成",
    "模型按 SHA256 校验，语料固定生成，测试参数写入 README",
], size=16)

prs.save(OUT)
print("saved", OUT)
