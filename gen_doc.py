# -*- coding: utf-8 -*-
"""生成《暗潮·DarkTide》作品说明文档（DOCX）"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# ===== 全局基础样式 =====
normal = doc.styles['Normal']
normal.font.name = 'Microsoft YaHei'
normal.font.size = Pt(11)
normal._element.rPr.rFonts.set(__import__('docx').oxml.ns.qn('w:eastAsia'), 'Microsoft YaHei')

def heading(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = 'Microsoft YaHei'
        run._element.rPr.rFonts.set(__import__('docx').oxml.ns.qn('w:eastAsia'), 'Microsoft YaHei')
    return h

def para(text, bold=False, italic=False, size=11, color=None, align=None, space_after=6):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor(*color)
    r.font.name = 'Microsoft YaHei'
    r._element.rPr.rFonts.set(__import__('docx').oxml.ns.qn('w:eastAsia'), 'Microsoft YaHei')
    if align:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    return p

def bullet(text, bold_prefix=None):
    p = doc.add_paragraph(style='List Bullet')
    if bold_prefix:
        r = p.add_run(bold_prefix)
        r.bold = True
        r.font.name = 'Microsoft YaHei'
        r._element.rPr.rFonts.set(__import__('docx').oxml.ns.qn('w:eastAsia'), 'Microsoft YaHei')
    r2 = p.add_run(text)
    r2.font.name = 'Microsoft YaHei'
    r2._element.rPr.rFonts.set(__import__('docx').oxml.ns.qn('w:eastAsia'), 'Microsoft YaHei')
    return p

# ===== 封面标题 =====
t = doc.add_heading('《暗潮 · DarkTide》作品说明文档', level=0)
for run in t.runs:
    run.font.name = 'Microsoft YaHei'
    run._element.rPr.rFonts.set(__import__('docx').oxml.ns.qn('w:eastAsia'), 'Microsoft YaHei')

para('2026 上海交通大学李政道科学与艺术作品大奖赛 · 数字交互类参赛作品',
     italic=True, size=11, color=(0x55, 0x5b, 0x66),
     align=WD_ALIGN_PARAGRAPH.CENTER, space_after=14)

# ===== 一、作品基本信息 =====
heading('一、作品基本信息', 1)
bullet('（请在此填写个人姓名）', bold_prefix='作者姓名：')
bullet('（请在此填写单位 / 学校）', bold_prefix='作者单位：')
bullet('（请在此填写参赛邮箱与电话）', bold_prefix='联系方式：')
bullet('暗潮 · DarkTide', bold_prefix='作品中文名称：')
bullet('Dark Tide — Interactive Visualization of Dark Matter & Dark Energy', bold_prefix='作品英文名称：')
bullet('数字交互类 — 数字媒体艺术 / 新媒体艺术', bold_prefix='作品类别：')
bullet('2026 年 7 月', bold_prefix='创作时间：')
bullet('单个 HTML 文件，约 33 KB', bold_prefix='作品体量：')
bullet('HTML5 + JavaScript（Canvas 2D 实时渲染），纯前端、无需服务器', bold_prefix='技术载体：')

# ===== 二、创作说明 =====
heading('二、创作说明', 1)

heading('2.1 创作理念', 2)
para('本作品的核心理念源于一个诗性的类比：暗物质如同文学中的"潜台词"，不显于表面却支撑着整个叙事的立体结构与张力；暗能量则如同绘画中的"留白"，以"无"胜"有"，为宇宙提供延伸与膨胀的可能。作品试图将这两种占据宇宙 95% 以上质能却始终不可见的"隐性力量"转化为可感知、可交互的视觉体验——不是用图表去"解释"物理概念，而是让观者通过亲手搅拌粒子场、锚定膨胀浪潮的过程，建立对暗物质（引力凝聚）与暗能量（斥力膨胀）的直觉性认知。', space_after=8)
para('技术层面采用纯前端实时渲染，无需任何后端支持，强调"打开即体验"的即时性与沉浸感。', space_after=8)

heading('2.2 科学主题关联说明', 2)
para('本作品紧扣"暗物质与暗能量"主题，将两种"黑暗成分"的核心物理特性转化为交互视觉语言：', space_after=6)
bullet('模拟其不发光、不吸收电磁辐射但通过引力维系星系与大尺度结构的特性，以多引力势阱 + 鼠标漩涡吸引的 10000 粒子系统呈现"引力织网"过程，蓝色粒子在交互作用下凝聚成旋转星系结构。', bold_prefix='（1）暗物质部分：')
bullet('模拟其均匀弥漫于空间、产生负压斥力推动宇宙加速膨胀的特性，以哈勃流（退行速度 ∝ 距离）驱动的四层粒子系统呈现"膨胀浪潮"，并引入宇宙学红移（距离越远 → 颜色由蓝转红）、尺度因子 a(t)、哈勃参数 H 等宇宙学量作为实时读数。', bold_prefix='（2）暗能量部分：')
para('两部分形成"凝聚 vs 膨胀"的对话关系，呼应暗物质与暗能量在宇宙演化中的对立统一。', space_after=8)

# ===== 三、技术架构 =====
heading('三、技术架构', 1)
bullet('HTML5 + JavaScript（Canvas 2D），单文件交付，无外部依赖、无后端。', bold_prefix='技术栈：')
bullet('基于 requestAnimationFrame 的实时粒子系统，每帧重绘全部粒子与轨迹；采用半透明叠加拖影营造动态残影与发光感。', bold_prefix='渲染方式：')
para('双模式粒子系统设计：', bold=True, space_after=4)
bullet('10,000 个蓝色粒子，受多个引力势阱吸引并响应鼠标漩涡交互，模拟暗物质"引力织网"凝聚成星系结构。', bold_prefix='暗物质模式：')
bullet('由四层粒子系统协同运作，始终不留白：背景星尘层（2,200 粒子，填充整个画面）、膨胀流线层（1,400 粒子，哈勃流主体 + 拖尾）、中心喷发层（350 粒子，持续从奇点涌出）、前景辉光层（180 粒子，大而亮的脉动点缀）；叠加 5 圈向外扩散的膨胀涟漪波、弥漫性径向光晕与宇宙学红移色彩渐变（蓝→青→白→黄→橙→红）。', bold_prefix='暗能量模式：')
bullet('窗口尺寸变化时自动重算画布分辨率与粒子分布，桌面端与移动端均可全屏自适应。', bold_prefix='响应式适配：')

# ===== 四、操作手册 =====
heading('四、操作手册', 1)
bullet('在任意现代浏览器（Chrome / Edge / Safari / Firefox 最新版）中打开「暗潮_DarkTide.html」文件，点击"进入作品"即可开始。', bold_prefix='启动：')
bullet('进入后默认呈现暗物质模式（蓝色粒子场）。', bold_prefix='默认视图：')
bullet('单击画面（或点击模式徽标），在「暗物质 / 暗能量」两种模式间切换。', bold_prefix='切换模式：')
bullet('在暗物质模式下，移动鼠标 / 手指即可产生漩涡吸引，搅拌粒子凝聚成星系形态。', bold_prefix='鼠标交互：')
bullet('在暗能量模式下，滚动滚轮可实时调节宇宙膨胀速率，增加可玩性与观赏深度。', bold_prefix='滚轮调节：')
bullet('无需任何键盘操作，全程指针 / 触屏即可完整体验。', bold_prefix='退出：')

# ===== 五、尺寸信息与展示要求 =====
heading('五、尺寸信息与展示要求', 1)
bullet('1920 × 1080 像素为基准，运行时自适应全屏（响应式缩放），兼容桌面显示器、平板与投影大屏。', bold_prefix='作品尺寸：')
bullet('数字影像 / 交互式网页程序（HTML5 + JavaScript Canvas 2D）。', bold_prefix='媒介 / 材质：')
bullet('屏幕播放（笔记本电脑 / 平板 / 触摸屏均可；支持投影大屏展示）。', bold_prefix='展示方式：')
bullet('需电源（供显示设备）；需显示屏或投影设备一台（分辨率建议 1920×1080 及以上）；无需特殊灯光（作品自身具备深色背景 + 自发光粒子效果，暗环境展示效果更佳）；无需网络（纯本地运行，离线可完整体验）；建议展示区域光线可控可调暗。', bold_prefix='布展要求：')

# ===== 六、安装与运行方式 =====
heading('六、安装与运行方式', 1)
bullet('本作品为轻量级数字文件（单个 HTML 文件，约 33 KB），无需实体运输。', bold_prefix='安装方式：')
bullet('将文件拷贝至任意现代浏览器中打开即可运行；支持桌面端鼠标操作与移动端触屏操作。', bold_prefix='运行环境：')
bullet('建议使用 Chrome 或 Edge 浏览器以获得最佳性能表现；如需现场展示，请提前准备显示设备并预装浏览器。', bold_prefix='推荐环境：')
bullet('本说明文档随作品一并提交，与可运行程序、3 张效果截图共同构成完整申报材料。', bold_prefix='交付清单：')

# ===== 七、AI 辅助创作说明 =====
heading('七、AI 辅助创作说明', 1)
para('本作品在创意构思阶段借助 AI 工具进行了方案讨论与技术路径咨询，包括交互逻辑设计参考、粒子系统性能优化策略探讨以及部分文案润色。核心代码编写、视觉设计、物理模型构建、交互逻辑实现均由作者独立完成。所使用的 AI 工具主要用于辅助构思与文本优化，未替代作者的原创判断与核心创作决策。具体涉及范围：(1) 作品名称与理念表述的推敲；(2) 暗能量多层渲染方案的可行性分析；(3) 报名表及说明文档文案的组织与优化。', space_after=8)

# ===== 八、原创声明 =====
heading('八、原创声明', 1)
para('本作品为作者原创，无抄袭仿冒，此前未以任何形式发表，且不属于公开作品；所使用的素材与代码均合法合规。作者承诺对作品的真实性、合法性负责，并同意主办方在展览展示、宣传推广、编辑出版等范围内的合理使用。', space_after=8)

out = r'C:\Users\lenovo\Desktop\暗潮_DarkTide_作品说明文档.docx'
doc.save(out)
print('已生成：', out)
