# -*- coding: utf-8 -*-
"""
example_build.py — 完整可运行的高中物理讲义模板（教师版，两个专题）。
无需任何源文件即可运行（缺图自动占位），可作冒烟测试：

    python references/example_build.py

实际任务流程：① 跑 scripts/extract_docx.py 抽取原卷/解析版；② 阅读 extracted/text.txt
做考点分析；③ 仿照本脚本写内容脚本，把真题题干/解析粘贴进来，image_dir 指向 extracted/img。
"""
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "scripts"))
from handout_builder import Handout  # noqa: E402

h = Handout(
    title="高二物理热学专题复习讲义",
    edition="教师版·含解析",
    subtitle="人教版 · 选择性必修第三册",
    topics=["专题一　分子动理论", "专题二　气体实验定律与状态方程"],
    image_dir="extracted_a/img",  # 缺图则占位
)
h.cover()

# ---------------- 专题一 分子动理论 ----------------
h.h1("专题一　分子动理论")

h.h2("一、核心知识梳理")
h.h3("1. 物体由大量分子组成")
h.text("分子直径数量级约为 10⁻¹⁰ m；阿伏伽德罗常数联系宏观量与微观量。")
h.formula_box(r"N_{A}=6.02×10^{23}\ mol^{-1}")
h.text("油膜法估测分子直径（单层、紧密、球形模型）：")
h.formula(r"d=\dfrac{V}{S}\qquad d=\sqrt[3]{\dfrac{6V_{0}}{π}}")
h.callout("【高频考点】", "油膜法 d=V/S 是热学高频实验题。", kind="hot")
h.callout("【易错警示】", "r₀ 处合力为零，但引力、斥力都不为零；分子势能最小处是 r=r₀。", kind="warn")

h.h2("二、典型例题（含解析）")
h.example(1, "分子力的表现、浸润现象、布朗运动辨析")
h.problem([
    ("t", "（露珠题）露珠凝结于荷叶上，下列说法正确的是（　　）"),
    ("img", "image1.jpeg", 5.0),
    ("t", "A．露水浸润荷叶　B．露珠表面分子力表现为引力"),
    ("t", "C．水分子做布朗运动　D．水分子按规则排列"),
])
h.solution("B", [
    ("t", "A．荷叶蜡质层使水不浸润，A错；B．表面分子间距大，表现为引力，B对；"),
    ("t", "C．布朗运动是固体微粒的运动，C错；D．液体分子排列无规则，D错。故选B。"),
])

h.h2("三、方法归纳")
h.bullet("抓三特征点 r₀(F=0,Eₚ最小)、r<r₀(斥力)、r>r₀(引力)。", lead="图像分析：")
h.bullet("分子力做功 → 势能变化 → 动能变化。", lead="能量联动：")

h.h2("四、随堂练习（附答案）")
h.text("1．一滴溶液含纯油酸 V=2.0×10⁻¹¹ m³，油膜面积 S=0.20 m²，求分子直径。", bold_lead="")
h.solution("d=1.0×10⁻¹⁰ m", [
    ("f", r"d=\dfrac{V}{S}=\dfrac{2.0×10^{-11}}{0.20}=1.0×10^{-10}\ m"),
])

h.page_break()

# ---------------- 专题二 气体实验定律 ----------------
h.h1("专题二　气体实验定律与理想气体状态方程")
h.h2("一、核心知识梳理")
h.table(
    ["定律", "条件", "关系式"],
    [["玻意耳(等温)", "T 不变", "p₁V₁=p₂V₂"],
     ["查理(等容)", "V 不变", "p₁/T₁=p₂/T₂"],
     ["盖-吕萨克(等压)", "p 不变", "V₁/T₁=V₂/T₂"]],
    widths=[5.0, 4.0, 7.6],
)
h.formula_box(r"\dfrac{p_{1}V_{1}}{T_{1}}=\dfrac{p_{2}V_{2}}{T_{2}}\quad 即\quad \dfrac{pV}{T}=C")
h.callout("【高频考点】", "活塞类题：受力分析定压强 → 选定律列方程 → 求解。", kind="hot")

h.h2("二、典型例题（含解析）")
h.example(1, "V-T 图（等压）+ 理想气体状态方程")
h.problem([
    ("t", "（V-T 图题）理想气体 A→B，V-T 图过原点。"
          "pₐ=4×10⁴Pa，Vₐ=2×10⁻³m³，Tₐ=200K，T_B=400K。求 V_B。"),
])
h.solution("4×10⁻³ m³", [
    ("b", "由 V-T 过原点知等压： ", "代入盖-吕萨克定律"),
    ("f", r"\dfrac{V_{A}}{T_{A}}=\dfrac{V_{B}}{T_{B}}\quad⇒\quad V_{B}=4×10^{-3}\ m^{3}"),
])

out = os.path.join(os.path.dirname(__file__), "..", "assets", "sample_teacher_edition.docx")
h.save(out)
print("SAVED:", os.path.abspath(out))
