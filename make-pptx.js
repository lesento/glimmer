const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "微光集团队";
pres.title = "微光集 — 产品设计展示";

// ============ Color Palette ============
const C = {
  amber:    "C4956A",
  amberLt:  "D4B896",
  gold:     "B8860B",
  goldLt:   "D4A017",
  brown:    "5C3A21",
  brownDk:  "3C2415",
  cream:    "FFF8F0",
  creamDk:  "F5E6D3",
  white:    "FFFCF8",
  textLt:   "9B8575",
  softBg:   "FDF6ED",
};

// ============ Helpers ============
const mkShadow = () => ({ type: "outer", blur: 6, offset: 2, angle: 135, color: "000000", opacity: 0.12 });

function addFooter(slide, pageNum) {
  slide.addText(`微光集 · Glimmer Collection`, {
    x: 0.5, y: 5.1, w: 4, h: 0.35, fontSize: 9, color: C.textLt, fontFace: "Calibri"
  });
  slide.addText(`${pageNum}`, {
    x: 8.5, y: 5.1, w: 1, h: 0.35, fontSize: 9, color: C.textLt, fontFace: "Calibri", align: "right"
  });
}

function addIconCircle(slide, x, y, size, icon, bgColor) {
  slide.addShape(pres.shapes.OVAL, {
    x, y, w: size, h: size, fill: { color: bgColor },
    shadow: mkShadow()
  });
  slide.addText(icon, {
    x, y, w: size, h: size, fontSize: size * 12, fontFace: "Calibri",
    align: "center", valign: "middle", color: C.white, margin: 0
  });
}

// ============ Slide 1: Title ============
{
  const s = pres.addSlide();
  s.background = { color: C.brownDk };

  // Large decorative ring
  s.addShape(pres.shapes.OVAL, {
    x: 7.5, y: -1.5, w: 4.5, h: 4.5,
    fill: { color: C.amber, transparency: 88 }
  });
  s.addShape(pres.shapes.OVAL, {
    x: -1.0, y: 3.5, w: 3.0, h: 3.0,
    fill: { color: C.gold, transparency: 90 }
  });

  s.addText("✦", { x: 4.2, y: 0.4, w: 1.6, h: 0.8, fontSize: 36, color: C.gold, align: "center", fontFace: "Georgia" });

  s.addText("微 光 集", {
    x: 1.5, y: 1.2, w: 7, h: 1.2, fontSize: 52, fontFace: "Georgia",
    color: C.white, align: "center", bold: true, charSpacing: 8, margin: 0
  });
  s.addText("Glimmer Collection", {
    x: 1.5, y: 2.35, w: 7, h: 0.55, fontSize: 16, fontFace: "Calibri",
    color: C.amberLt, align: "center", charSpacing: 6, margin: 0
  });

  // Divider
  s.addShape(pres.shapes.LINE, {
    x: 3.5, y: 3.1, w: 3, h: 0, line: { color: C.amber, width: 1, dashType: "solid" }
  });

  s.addText("为每一个平凡生命，留下永恒的微光", {
    x: 1.5, y: 3.35, w: 7, h: 0.6, fontSize: 15, fontFace: "Calibri",
    color: C.amberLt, align: "center", margin: 0
  });

  s.addText([
    { text: "产品设计展示", options: { italic: true } }
  ], { x: 1.5, y: 4.0, w: 7, h: 0.5, fontSize: 12, color: C.textLt, align: "center", fontFace: "Calibri" });

  s.addText("1", {
    x: 8.5, y: 5.1, w: 1, h: 0.35, fontSize: 9, color: C.textLt, fontFace: "Calibri", align: "right"
  });
}

// ============ Slide 2: The Problem & Vision ============
{
  const s = pres.addSlide();
  s.background = { color: C.cream };

  // Left column - Problem
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 0.4, w: 4.2, h: 4.6,
    fill: { color: C.white },
    shadow: mkShadow()
  });

  s.addText("青史几行名姓\n北邙无数荒丘", {
    x: 0.8, y: 0.6, w: 3.6, h: 1.0, fontSize: 22, fontFace: "Georgia",
    color: C.brownDk, align: "center", margin: 0
  });
  s.addShape(pres.shapes.LINE, {
    x: 1.8, y: 1.7, w: 1.8, h: 0, line: { color: C.amber, width: 1 }
  });

  s.addText([
    { text: "历史的宏大叙事只记录 \"英雄\"，", options: { breakLine: true } },
    { text: "而忽略了沉默的大多数。", options: { breakLine: true } },
    { text: "", options: { breakLine: true } },
    { text: "但正是这些默默无闻的人，构成了", options: { breakLine: true } },
    { text: "人类文明最坚实的地基。", options: { breakLine: true } },
    { text: "", options: { breakLine: true } },
    { text: "每一个平凡的生命，都有家人、朋友", options: { breakLine: true } },
    { text: "希望在久远的将来仍能回忆起他们的", options: { breakLine: true } },
    { text: "音容笑貌。", options: {} },
  ], {
    x: 0.8, y: 1.95, w: 3.6, h: 2.9, fontSize: 12, fontFace: "Calibri",
    color: C.textLt, lineSpacingMultiple: 1.6, margin: 0
  });

  // Right column - Vision
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.3, y: 0.4, w: 4.2, h: 4.6,
    fill: { color: C.brownDk }
  });

  s.addText("✦", { x: 6.4, y: 0.6, w: 2, h: 0.7, fontSize: 28, color: C.gold, align: "center", fontFace: "Georgia" });
  s.addText("微光集的使命", {
    x: 5.6, y: 1.3, w: 3.6, h: 0.6, fontSize: 20, fontFace: "Georgia",
    color: C.white, align: "center", margin: 0
  });
  s.addShape(pres.shapes.LINE, {
    x: 6.9, y: 2.0, w: 1.0, h: 0, line: { color: C.amber, width: 1 }
  });

  s.addText([
    { text: "为必将离去的普通人", options: { breakLine: true } },
    { text: "留下并记录他们生命中的点滴", options: { breakLine: true } },
    { text: "", options: { breakLine: true } },
    { text: "让后人在未来某一天", options: { breakLine: true } },
    { text: "有一个可以回忆的机会", options: { breakLine: true } },
  ], {
    x: 5.6, y: 2.3, w: 3.6, h: 2.0, fontSize: 13, fontFace: "Calibri",
    color: C.amberLt, align: "center", lineSpacingMultiple: 1.8, margin: 0
  });

  // "记得，就是永生"
  s.addText("记得，就是永生", {
    x: 5.6, y: 4.3, w: 3.6, h: 0.5, fontSize: 11, fontFace: "Georgia",
    color: C.amber, align: "center", italic: true
  });

  addFooter(s, 2);
}

// ============ Slide 3: Four Dimensions Overview ============
{
  const s = pres.addSlide();
  s.background = { color: C.cream };

  s.addText("四个维度 · 完整记录一个生命", {
    x: 0.5, y: 0.2, w: 9, h: 0.65, fontSize: 26, fontFace: "Georgia",
    color: C.brownDk, align: "center", bold: true, margin: 0
  });
  s.addText("时间 · 地点 · 关系 · 贡献 — 交织成一张有温度的生命之网", {
    x: 0.5, y: 0.85, w: 9, h: 0.4, fontSize: 11, fontFace: "Calibri",
    color: C.textLt, align: "center", margin: 0
  });

  const dims = [
    { icon: "⏳", title: "成长时间轴", sub: "生命的纵向叙事线", desc: "从出生到离世的关键节点\n时代背景与个人命运交织", color: C.amber },
    { icon: "🗺", title: "地点地图", sub: "生命的空间网络", desc: "足迹标记与迁徙轨迹\n在同一片土地上对话", color: C.gold },
    { icon: "💫", title: "社会关系图谱", sub: "生命的情感联结", desc: "星云式四层关系辐射\n爱与被爱的完整记录", color: C.amber },
    { icon: "🏆", title: "职业贡献墙", sub: "生命的价值印记", desc: "作品集式成果展示\n涟漪效应可视化", color: C.gold },
  ];

  dims.forEach((d, i) => {
    const x = 0.5 + i * 2.25;
    const y = 1.5;

    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 2.05, h: 3.5,
      fill: { color: C.white },
      shadow: mkShadow()
    });

    s.addText(d.icon, {
      x, y: y + 0.15, w: 2.05, h: 0.6, fontSize: 30, align: "center", fontFace: "Calibri", margin: 0
    });

    s.addText(d.title, {
      x: x + 0.15, y: y + 0.85, w: 1.75, h: 0.4, fontSize: 14, fontFace: "Georgia",
      color: C.brownDk, align: "center", bold: true, margin: 0
    });
    s.addText(d.sub, {
      x: x + 0.15, y: y + 1.25, w: 1.75, h: 0.35, fontSize: 10, fontFace: "Calibri",
      color: d.color, align: "center", margin: 0
    });
    s.addShape(pres.shapes.LINE, {
      x: x + 0.5, y: y + 1.7, w: 1.05, h: 0, line: { color: d.color, width: 0.8 }
    });
    s.addText(d.desc, {
      x: x + 0.15, y: y + 1.9, w: 1.75, h: 0.9, fontSize: 10, fontFace: "Calibri",
      color: C.textLt, align: "center", lineSpacingMultiple: 1.5, margin: 0
    });
  });

  addFooter(s, 3);
}

// ============ Slide 4: Meet Chen Zhiyuan ============
{
  const s = pres.addSlide();
  s.background = { color: C.brownDk };

  // Left: large avatar circle
  s.addShape(pres.shapes.OVAL, {
    x: 1.0, y: 1.0, w: 3.0, h: 3.0,
    fill: { color: C.amber, transparency: 70 },
    shadow: { type: "outer", blur: 20, offset: 4, angle: 135, color: "000000", opacity: 0.3 }
  });
  s.addText("👤", {
    x: 1.0, y: 1.3, w: 3.0, h: 2.4, fontSize: 64, align: "center", fontFace: "Calibri", margin: 0
  });

  // Right: info
  s.addText("遇见 · 陈志远", {
    x: 4.5, y: 0.8, w: 5, h: 0.7, fontSize: 32, fontFace: "Georgia",
    color: C.white, margin: 0
  });
  s.addText("1942.03 — 2021.09 · 享年 79 岁", {
    x: 4.5, y: 1.5, w: 5, h: 0.4, fontSize: 13, fontFace: "Calibri",
    color: C.amber, margin: 0
  });

  s.addShape(pres.shapes.LINE, {
    x: 4.5, y: 2.1, w: 1.8, h: 0, line: { color: C.amber, width: 1 }
  });

  s.addText("陕西蓝田人，毕生从事乡村教育。\n从黄土高原的窑洞教室走到县城中学讲台，\n四十载春秋，桃李满天下。\n\n他的故事，是千万乡村教师默默耕耘的缩影。", {
    x: 4.5, y: 2.3, w: 5, h: 2.0, fontSize: 13, fontFace: "Calibri",
    color: C.amberLt, lineSpacingMultiple: 1.7, margin: 0
  });

  // Stats at bottom
  const stats = [
    { num: "79", label: "岁月" },
    { num: "40", label: "教龄（年）" },
    { num: "23", label: "资助学生" },
    { num: "6", label: "城市足迹" },
  ];
  stats.forEach((st, i) => {
    const sx = 4.5 + i * 1.3;
    s.addText(st.num, {
      x: sx, y: 4.3, w: 1.1, h: 0.5, fontSize: 28, fontFace: "Georgia",
      color: C.gold, align: "center", bold: true, margin: 0
    });
    s.addText(st.label, {
      x: sx, y: 4.75, w: 1.1, h: 0.3, fontSize: 10, fontFace: "Calibri",
      color: C.amberLt, align: "center", margin: 0
    });
  });

  s.addText("4", {
    x: 8.5, y: 5.1, w: 1, h: 0.35, fontSize: 9, color: C.textLt, fontFace: "Calibri", align: "right"
  });
}

// ============ Slide 5: Timeline View ============
{
  const s = pres.addSlide();
  s.background = { color: C.cream };

  s.addText("⏳", { x: 0.5, y: 0.1, w: 0.6, h: 0.6, fontSize: 24, fontFace: "Calibri", margin: 0 });
  s.addText("成长时间轴 — 生命叙事线", {
    x: 1.1, y: 0.15, w: 6, h: 0.5, fontSize: 22, fontFace: "Georgia",
    color: C.brownDk, bold: true, margin: 0
  });

  // Era context banner
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 0.8, w: 9, h: 0.45,
    fill: { color: C.softBg }
  });
  s.addText("💡 时代背景：抗战出生 → 建国初期 → 文革动荡 → 改革开放 → 新世纪崛起", {
    x: 0.7, y: 0.8, w: 8.6, h: 0.45, fontSize: 10, fontFace: "Calibri",
    color: C.textLt, valign: "middle", margin: 0
  });

  // Timeline - 6 key events
  const events = [
    { year: "1942", title: "出生", detail: "陕西蓝田 · 陈家沟" },
    { year: "1958", title: "求学", detail: "考入西安师范学校" },
    { year: "1966", title: "动荡", detail: "文革冲击，下放劳动" },
    { year: "1978", title: "新生", detail: "重返讲台，教学黄金时代" },
    { year: "2002", title: "退休", detail: "桃李满天下，光荣退休" },
    { year: "2021", title: "微光", detail: "安详离世，精神永存" },
  ];

  // Vertical line
  s.addShape(pres.shapes.LINE, {
    x: 2.1, y: 1.5, w: 0, h: 3.5, line: { color: C.amberLt, width: 1.5 }
  });

  events.forEach((evt, i) => {
    const y = 1.55 + i * 0.62;

    // Dot
    const isKey = ["1958", "1966", "1978", "2021"].includes(evt.year);
    const dotSize = isKey ? 0.16 : 0.12;
    s.addShape(pres.shapes.OVAL, {
      x: 2.02, y: y + 0.06, w: dotSize, h: dotSize,
      fill: { color: isKey ? C.gold : C.amber }
    });

    // Year
    s.addText(evt.year, {
      x: 0.5, y, w: 1.35, h: 0.3, fontSize: 11, fontFace: "Georgia",
      color: C.amber, align: "right", bold: isKey, margin: 0
    });

    // Title + detail
    s.addText(evt.title, {
      x: 2.45, y, w: 1.5, h: 0.28, fontSize: 12, fontFace: "Calibri",
      color: C.brownDk, bold: true, margin: 0
    });
    s.addText(evt.detail, {
      x: 2.45, y: y + 0.25, w: 2.5, h: 0.25, fontSize: 9, fontFace: "Calibri",
      color: C.textLt, margin: 0
    });
  });

  // Mock screenshot area (right side)
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.8, y: 1.5, w: 3.7, h: 3.5,
    fill: { color: C.white },
    shadow: mkShadow()
  });
  s.addText("📱 时间轴交互预览", {
    x: 5.8, y: 1.6, w: 3.7, h: 0.4, fontSize: 10, fontFace: "Calibri",
    color: C.textLt, align: "center", margin: 0
  });

  // Simulated timeline cards inside the mockup
  ["展开 / 收起卡片动画", "图片 / 音频 / 视频嵌入", "关键节点金色高亮", "时代背景层叠加", "跳跃式浏览（童年↔晚年）"].forEach((item, i) => {
    s.addText(item, {
      x: 6.0, y: 2.15 + i * 0.55, w: 3.3, h: 0.45, fontSize: 10, fontFace: "Calibri",
      color: C.brown, margin: 0
    });
    s.addShape(pres.shapes.LINE, {
      x: 6.0, y: 2.55 + i * 0.55, w: 3.3, h: 0, line: { color: C.creamDk, width: 0.5 }
    });
  });

  addFooter(s, 5);
}

// ============ Slide 6: Map View ============
{
  const s = pres.addSlide();
  s.background = { color: C.cream };

  s.addText("🗺️", { x: 0.5, y: 0.1, w: 0.6, h: 0.6, fontSize: 24, fontFace: "Calibri", margin: 0 });
  s.addText("地点地图 — 生命空间网络", {
    x: 1.1, y: 0.15, w: 6, h: 0.5, fontSize: 22, fontFace: "Georgia",
    color: C.brownDk, bold: true, margin: 0
  });

  // Left: feature list
  const features = [
    { icon: "📍", title: "热力地图标记", desc: "常住地光点大而暖\n短暂停留小而微光" },
    { icon: "🔗", title: "轨迹连线", desc: "按时间顺序串联地点\n形成\"生命迁徙线\"" },
    { icon: "📸", title: "地点记忆卡片", desc: "照片 + 日记 + 口述音频\n街景今昔对比" },
    { icon: "🧬", title: "世代空间对话", desc: "后人在同一地图上\n添加自己的足迹" },
  ];

  features.forEach((f, i) => {
    const y = 1.0 + i * 0.95;
    s.addShape(pres.shapes.RECTANGLE, {
      x: 0.5, y, w: 4.5, h: 0.8,
      fill: { color: C.white },
      shadow: mkShadow()
    });

    s.addText(f.icon, {
      x: 0.6, y, w: 0.55, h: 0.8, fontSize: 20, align: "center", valign: "middle", fontFace: "Calibri", margin: 0
    });

    s.addShape(pres.shapes.RECTANGLE, {
      x: 1.2, y: y + 0.15, w: 0.05, h: 0.5,
      fill: { color: C.amber }
    });

    s.addText(f.title, {
      x: 1.45, y: y + 0.05, w: 3.3, h: 0.3, fontSize: 13, fontFace: "Calibri",
      color: C.brownDk, bold: true, margin: 0
    });
    s.addText(f.desc, {
      x: 1.45, y: y + 0.35, w: 3.3, h: 0.4, fontSize: 9, fontFace: "Calibri",
      color: C.textLt, margin: 0, lineSpacingMultiple: 1.4
    });
  });

  // Right: simplified map concept
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.4, y: 1.0, w: 4.1, h: 3.9,
    fill: { color: C.white },
    shadow: mkShadow()
  });

  // Simulated map points
  const mapPts = [
    { x: 594, y: 2.4, label: "蓝田·出生", big: false },
    { x: 6.5, y: 2.0, label: "西安·求学", big: false },
    { x: 5.9, y: 2.7, label: "咸阳·劳动", big: false },
    { x: 7.2, y: 1.5, label: "北京·进修", big: false },
    { x: 6.8, y: 3.0, label: "商洛·执教", big: true },
  ];
  mapPts.forEach(pt => {
    const r = pt.big ? 0.15 : 0.1;
    s.addShape(pres.shapes.OVAL, {
      x: pt.x, y: pt.y, w: r, h: r,
      fill: { color: pt.big ? C.gold : C.amber }
    });
    s.addText(pt.label, {
      x: pt.x - 0.8, y: pt.y + r + 0.02, w: 1.7, h: 0.2,
      fontSize: 7, fontFace: "Calibri", color: C.brown, align: "center", margin: 0
    });
  });

  // Dashed line connecting points
  s.addShape(pres.shapes.LINE, {
    x: 5.94, y: 2.45, w: 0.56, h: -0.4, line: { color: C.amberLt, width: 0.8, dashType: "dash" }
  });
  s.addShape(pres.shapes.LINE, {
    x: 5.95, y: 2.75, w: -0.04, h: -0.31, line: { color: C.amberLt, width: 0.8, dashType: "dash" }
  });
  s.addShape(pres.shapes.LINE, {
    x: 6.55, y: 2.05, w: 0.65, h: -0.55, line: { color: C.amberLt, width: 0.8, dashType: "dash" }
  });
  s.addShape(pres.shapes.LINE, {
    x: 7.27, y: 1.55, w: -0.42, h: 1.5, line: { color: C.amberLt, width: 0.8, dashType: "dash" }
  });

  s.addText("📱 交互式地图预览", {
    x: 5.4, y: 1.1, w: 4.1, h: 0.35, fontSize: 9, fontFace: "Calibri",
    color: C.textLt, align: "center", margin: 0
  });

  addFooter(s, 6);
}

// ============ Slide 7: Relationship Graph ============
{
  const s = pres.addSlide();
  s.background = { color: C.cream };

  s.addText("💫", { x: 0.5, y: 0.1, w: 0.6, h: 0.6, fontSize: 24, fontFace: "Calibri", margin: 0 });
  s.addText("社会关系图谱 — 情感联结", {
    x: 1.1, y: 0.15, w: 6, h: 0.5, fontSize: 22, fontFace: "Georgia",
    color: C.brownDk, bold: true, margin: 0
  });

  // Left: Concept diagram
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.0, w: 4.6, h: 3.9,
    fill: { color: C.white },
    shadow: mkShadow()
  });

  // Concentric rings
  [0.6, 1.2, 1.8, 2.3].forEach((r, i) => {
    s.addShape(pres.shapes.OVAL, {
      x: 2.8 - r, y: 2.95 - r, w: r * 2, h: r * 2,
      fill: { color: C.cream, transparency: 40 },
      line: { color: C.amberLt, width: 0.6, dashType: i === 3 ? "dash" : "solid" }
    });
  });

  // Center node
  s.addShape(pres.shapes.OVAL, {
    x: 2.65, y: 2.8, w: 0.3, h: 0.3,
    fill: { color: C.gold }
  });
  s.addText("陈志远", {
    x: 2.2, y: 3.15, w: 1.2, h: 0.2, fontSize: 7, fontFace: "Calibri",
    color: C.brownDk, align: "center", margin: 0
  });

  // Ring labels
  const rings = [
    { r: 0.65, label: "核心圈：家人" },
    { r: 1.25, label: "亲密圈：挚友" },
    { r: 1.85, label: "社交圈：同事" },
    { r: 2.35, label: "影响圈：学生" },
  ];
  rings.forEach(rl => {
    s.addText(rl.label, {
      x: 2.8 + rl.r - 0.35, y: 2.95 - rl.r - 0.12, w: 0.85, h: 0.2,
      fontSize: 7.5, fontFace: "Calibri", color: C.textLt, align: "center", margin: 0
    });
  });

  // Small dots as people nodes
  const nodes = [
    { angle: 0, r: 0.4, label: "妻子" },
    { angle: 120, r: 0.4, label: "父母" },
    { angle: 30, r: 1.0, label: "子女" },
    { angle: 160, r: 1.0, label: "挚友" },
    { angle: 60, r: 1.6, label: "同事" },
    { angle: 200, r: 1.6, label: "学生" },
  ];
  nodes.forEach(n => {
    const rad = n.angle * Math.PI / 180;
    const cx = 2.8 + n.r * Math.cos(rad);
    const cy = 2.95 + n.r * Math.sin(rad);
    s.addShape(pres.shapes.OVAL, {
      x: cx - 0.04, y: cy - 0.04, w: 0.08, h: 0.08,
      fill: { color: C.amber }
    });
    s.addText(n.label, {
      x: cx - 0.3, y: cy + 0.06, w: 0.6, h: 0.15, fontSize: 7, fontFace: "Calibri",
      color: C.brown, align: "center", margin: 0
    });
  });

  // Right: Feature highlights
  s.addText("核心设计", {
    x: 5.5, y: 1.0, w: 4, h: 0.4, fontSize: 14, fontFace: "Georgia", color: C.brownDk, bold: true, margin: 0
  });

  const relFeatures = [
    { title: "四层星云结构", desc: "核心→亲密→社交→影响\n距离=亲密度，粗细=互动频率" },
    { title: "多维回忆展示", desc: "合影照片 + 日记片段\n对方口述 + 时间跨度" },
    { title: "多人协作补充", desc: "家人朋友各自上传记忆\n共同丰富关系图谱" },
    { title: "世代关系路径", desc: "\"你与他的关系路径：\n他→祖父→父亲→你\"" },
  ];

  relFeatures.forEach((rf, i) => {
    const y = 1.5 + i * 0.85;
    s.addShape(pres.shapes.RECTANGLE, {
      x: 5.5, y, w: 4, h: 0.7,
      fill: { color: C.white },
      shadow: mkShadow()
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x: 5.5, y, w: 0.05, h: 0.7,
      fill: { color: C.gold }
    });
    s.addText(rf.title, {
      x: 5.75, y: y + 0.04, w: 3.5, h: 0.25, fontSize: 11, fontFace: "Calibri",
      color: C.brownDk, bold: true, margin: 0
    });
    s.addText(rf.desc, {
      x: 5.75, y: y + 0.3, w: 3.5, h: 0.35, fontSize: 9, fontFace: "Calibri",
      color: C.textLt, lineSpacingMultiple: 1.3, margin: 0
    });
  });

  addFooter(s, 7);
}

// ============ Slide 8: Contribution Wall ============
{
  const s = pres.addSlide();
  s.background = { color: C.cream };

  s.addText("🏆", { x: 0.5, y: 0.1, w: 0.6, h: 0.6, fontSize: 24, fontFace: "Calibri", margin: 0 });
  s.addText("职业贡献墙 — 价值印记", {
    x: 1.1, y: 0.15, w: 6, h: 0.5, fontSize: 22, fontFace: "Georgia",
    color: C.brownDk, bold: true, margin: 0
  });

  // 6 contribution cards in 2x3 grid
  const cards = [
    { icon: "📖", title: "自编教材", ripple: "12所中学" },
    { icon: "🎓", title: "资助学生", ripple: "23名学生" },
    { icon: "📘", title: "县志编纂", ripple: "12万字" },
    { icon: "🌳", title: "植树造林", ripple: "20余亩" },
    { icon: "✍️", title: "日记书信", ripple: "120万字" },
    { icon: "🏫", title: "助学金", ripple: "15名学生" },
  ];

  cards.forEach((c, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const x = 0.5 + col * 3.1;
    const y = 1.1 + row * 1.9;

    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 2.8, h: 1.7,
      fill: { color: C.white },
      shadow: mkShadow()
    });

    s.addText(c.icon, {
      x, y: y + 0.1, w: 2.8, h: 0.5, fontSize: 25, align: "center", fontFace: "Calibri", margin: 0
    });
    s.addText(c.title, {
      x: x + 0.2, y: y + 0.65, w: 2.4, h: 0.35, fontSize: 14, fontFace: "Georgia",
      color: C.brownDk, align: "center", bold: true, margin: 0
    });

    // Ripple effect bar
    s.addShape(pres.shapes.RECTANGLE, {
      x: x + 0.4, y: y + 1.2, w: 2.0, h: 0.03,
      fill: { color: C.amberLt }
    });
    s.addText("🌊 " + c.ripple, {
      x: x + 0.2, y: y + 1.3, w: 2.4, h: 0.3, fontSize: 9, fontFace: "Calibri",
      color: C.amber, align: "center", margin: 0
    });
  });

  // Feature note
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 4.9, w: 9, h: 0.4,
    fill: { color: C.softBg }
  });
  s.addText("💡 点击卡片 3D 翻转 · 涟漪效应可视化 · 家庭贡献（如全职母亲）同样值得大书特书", {
    x: 0.7, y: 4.9, w: 8.6, h: 0.4, fontSize: 9, fontFace: "Calibri",
    color: C.textLt, valign: "middle", margin: 0
  });

  addFooter(s, 8);
}

// ============ Slide 9: Design System ============
{
  const s = pres.addSlide();
  s.background = { color: C.white };

  s.addText("设计语言", {
    x: 0.5, y: 0.15, w: 9, h: 0.6, fontSize: 26, fontFace: "Georgia",
    color: C.brownDk, bold: true, margin: 0
  });
  s.addText("Design System · 温暖、沉静、有呼吸感", {
    x: 0.5, y: 0.7, w: 9, h: 0.4, fontSize: 11, fontFace: "Calibri",
    color: C.textLt, margin: 0
  });

  // Color palette
  s.addText("色彩体系", {
    x: 0.5, y: 1.2, w: 3, h: 0.35, fontSize: 14, fontFace: "Georgia", color: C.brownDk, bold: true, margin: 0
  });

  const colors = [
    { hex: C.amber, name: "暖琥珀", code: "#C4956A" },
    { hex: C.gold, name: "金棕", code: "#B8860B" },
    { hex: C.brownDk, name: "深棕", code: "#3C2415" },
    { hex: C.cream, name: "米白", code: "#FFF8F0" },
    { hex: C.white, name: "暖白", code: "#FFFCF8" },
  ];
  colors.forEach((c, i) => {
    const x = 0.5 + i * 1.9;
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.65, w: 1.6, h: 1.1,
      fill: { color: c.hex },
      shadow: mkShadow()
    });
    s.addText(c.name + "\n" + c.code, {
      x, y: 2.85, w: 1.6, h: 0.5, fontSize: 8, fontFace: "Calibri",
      color: C.textLt, align: "center", margin: 0
    });
  });

  // Typography
  s.addText("字体", {
    x: 0.5, y: 3.5, w: 3, h: 0.35, fontSize: 14, fontFace: "Georgia", color: C.brownDk, bold: true, margin: 0
  });
  s.addText([
    { text: "标题：思源宋体 / Georgia — 有温度的衬线", options: { breakLine: true } },
    { text: "正文：PingFang SC / Calibri — 清晰易读", options: {} },
  ], {
    x: 0.5, y: 3.85, w: 4, h: 0.6, fontSize: 10, fontFace: "Calibri", color: C.textLt, lineSpacingMultiple: 1.5, margin: 0
  });

  // Design principles
  s.addText("设计原则", {
    x: 5.5, y: 1.2, w: 4, h: 0.35, fontSize: 14, fontFace: "Georgia", color: C.brownDk, bold: true, margin: 0
  });

  const principles = [
    { emoji: "🌅", title: "温暖质感", desc: "圆角、柔阴影、毛玻璃\n避免冰冷的档案感" },
    { emoji: "🫧", title: "留白呼吸", desc: "给浏览者停顿和沉思空间\n就像翻看旧相册" },
    { emoji: "🎞️", title: "时间肌理", desc: "保留照片泛黄、视频噪点\n不完美才是真实的痕迹" },
    { emoji: "🕯️", title: "仪式感", desc: "追思模式、纪念日回顾\n被允许的怀念场合" },
  ];

  principles.forEach((p, i) => {
    const y = 1.65 + i * 0.88;
    s.addShape(pres.shapes.RECTANGLE, {
      x: 5.5, y, w: 4, h: 0.75,
      fill: { color: C.cream },
      shadow: mkShadow()
    });
    s.addText(p.emoji, {
      x: 5.6, y, w: 0.5, h: 0.75, fontSize: 16, align: "center", valign: "middle", fontFace: "Calibri", margin: 0
    });
    s.addText(p.title, {
      x: 6.1, y: y + 0.04, w: 3.2, h: 0.28, fontSize: 11, fontFace: "Calibri",
      color: C.brownDk, bold: true, margin: 0
    });
    s.addText(p.desc, {
      x: 6.1, y: y + 0.32, w: 3.2, h: 0.38, fontSize: 9, fontFace: "Calibri",
      color: C.textLt, lineSpacingMultiple: 1.3, margin: 0
    });
  });

  addFooter(s, 9);
}

// ============ Slide 10: Multimeda & Interaction ============
{
  const s = pres.addSlide();
  s.background = { color: C.cream };

  s.addText("多媒体融合与交互体验", {
    x: 0.5, y: 0.15, w: 9, h: 0.55, fontSize: 24, fontFace: "Georgia",
    color: C.brownDk, bold: true, align: "center", margin: 0
  });

  // 4 media type cards
  const mediaTypes = [
    { icon: "✍️", type: "文字", items: "日记 · 信件 · 自述\n手写体风格呈现\n模拟翻阅旧信质感" },
    { icon: "🖼️", type: "图片", items: "老照片按时间归位\n前后对比模式\n街景今昔对照" },
    { icon: "🎵", type: "音频", items: "口述历史片段\n声音是最有温度的媒介\n笑声、停顿都能复活灵魂" },
    { icon: "🎬", type: "视频", items: "生日 · 婚礼 · 聚会\n精选片段 + 完整存档\nAI 自动生成回顾短片" },
  ];

  mediaTypes.forEach((m, i) => {
    const x = 0.5 + i * 2.35;
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 0.95, w: 2.15, h: 2.5,
      fill: { color: C.white },
      shadow: mkShadow()
    });
    s.addText(m.icon, {
      x, y: 1.05, w: 2.15, h: 0.45, fontSize: 24, align: "center", fontFace: "Calibri", margin: 0
    });
    s.addText(m.type, {
      x: x + 0.15, y: 1.55, w: 1.85, h: 0.35, fontSize: 16, fontFace: "Georgia",
      color: C.brownDk, align: "center", bold: true, margin: 0
    });
    s.addShape(pres.shapes.LINE, {
      x: x + 0.6, y: 1.95, w: 0.95, h: 0, line: { color: C.amber, width: 0.8 }
    });
    s.addText(m.items, {
      x: x + 0.15, y: 2.1, w: 1.85, h: 1.1, fontSize: 9, fontFace: "Calibri",
      color: C.textLt, align: "center", lineSpacingMultiple: 1.6, margin: 0
    });
  });

  // Interaction features
  s.addText("交互方式", {
    x: 0.5, y: 3.65, w: 9, h: 0.35, fontSize: 16, fontFace: "Georgia",
    color: C.brownDk, bold: true, align: "center", margin: 0
  });

  const interactions = [
    { title: "四视图无缝切换", desc: "时间轴 · 地图 · 关系网 · 贡献墙\n一次点击，切换视角" },
    { title: "卡片展开与翻转", desc: "时间轴展开/收起\n贡献卡 3D 翻转查看细节" },
    { title: "地图标记交互", desc: "点击标记 → 弹出记忆卡片\n拖拽平移地图浏览" },
    { title: "AI 智能发现", desc: "跨维度自动串联\n生成 2-3 分钟生命故事短片" },
  ];

  interactions.forEach((ia, i) => {
    const x = 0.5 + i * 2.35;
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 4.1, w: 2.15, h: 1.0,
      fill: { color: C.white },
      shadow: mkShadow()
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 4.1, w: 2.15, h: 0.04,
      fill: { color: C.gold }
    });
    s.addText(ia.title, {
      x: x + 0.1, y: 4.22, w: 1.95, h: 0.25, fontSize: 10, fontFace: "Calibri",
      color: C.brownDk, bold: true, align: "center", margin: 0
    });
    s.addText(ia.desc, {
      x: x + 0.1, y: 4.5, w: 1.95, h: 0.5, fontSize: 8, fontFace: "Calibri",
      color: C.textLt, align: "center", lineSpacingMultiple: 1.4, margin: 0
    });
  });

  addFooter(s, 10);
}

// ============ Slide 11: Tech Architecture ============
{
  const s = pres.addSlide();
  s.background = { color: C.brownDk };

  s.addText("技术架构概览", {
    x: 0.5, y: 0.3, w: 9, h: 0.6, fontSize: 26, fontFace: "Georgia",
    color: C.white, align: "center", margin: 0
  });

  // Three layer architecture
  const layers = [
    { name: "前端展示层", tech: "HTML5 · CSS3 · JavaScript\n交互式 SVG 地图 · Canvas 关系图\n响应式设计 · 渐进式 Web 应用", y: 1.3 },
    { name: "数据存储层", tech: "多媒体文件存储 · 结构化元数据\n关系型数据库 · 全文检索引擎\n版本控制（日记修订历史）", y: 2.7 },
    { name: "AI 服务层", tech: "跨维度智能串联 · 自动摘要生成\n老照片修复与上色 · 口述语音转文字\n生命周期短片自动剪辑", y: 4.1 },
  ];

  layers.forEach((l, i) => {
    const accent = i === 0 ? C.amber : i === 1 ? C.gold : C.amberLt;
    s.addShape(pres.shapes.RECTANGLE, {
      x: 1.5, y: l.y, w: 7, h: 1.15,
      fill: { color: C.brownDk },
      line: { color: accent, width: 1 }
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x: 1.5, y: l.y, w: 7, h: 0.04,
      fill: { color: accent }
    });

    s.addText(l.name, {
      x: 1.8, y: l.y + 0.1, w: 2.5, h: 0.3, fontSize: 13, fontFace: "Georgia",
      color: accent, bold: true, margin: 0
    });
    s.addText(l.tech, {
      x: 1.8, y: l.y + 0.45, w: 6.4, h: 0.6, fontSize: 10, fontFace: "Calibri",
      color: C.amberLt, lineSpacingMultiple: 1.5, margin: 0
    });
  });

  s.addText("11", {
    x: 8.5, y: 5.1, w: 1, h: 0.35, fontSize: 9, color: C.textLt, fontFace: "Calibri", align: "right"
  });
}

// ============ Slide 12: Closing ============
{
  const s = pres.addSlide();
  s.background = { color: C.brownDk };

  // Large decorative ring
  s.addShape(pres.shapes.OVAL, {
    x: -1.0, y: -1.5, w: 5, h: 5,
    fill: { color: C.amber, transparency: 88 }
  });
  s.addShape(pres.shapes.OVAL, {
    x: 7.0, y: 2.5, w: 4, h: 4,
    fill: { color: C.gold, transparency: 90 }
  });

  s.addText("聚微光，成星河", {
    x: 1, y: 1.0, w: 8, h: 1.0, fontSize: 40, fontFace: "Georgia",
    color: C.white, align: "center", bold: true, charSpacing: 6, margin: 0
  });
  s.addText("Glimmer Collection", {
    x: 1, y: 2.0, w: 8, h: 0.5, fontSize: 15, fontFace: "Calibri",
    color: C.amberLt, align: "center", charSpacing: 5, margin: 0
  });

  s.addShape(pres.shapes.LINE, {
    x: 3.5, y: 2.8, w: 3, h: 0, line: { color: C.amber, width: 1 }
  });

  // Tagline
  s.addText([
    { text: "\"真正的死亡，是世界上再没有人记得你。\"", options: { italic: true } },
  ], {
    x: 1, y: 3.1, w: 8, h: 0.6, fontSize: 14, fontFace: "Georgia",
    color: C.amberLt, align: "center", margin: 0
  });

  s.addText([
    { text: "微光集 — 让每一个平凡的生命，都值得被温暖地记住。", options: {} },
  ], {
    x: 1, y: 3.8, w: 8, h: 0.5, fontSize: 12, fontFace: "Calibri",
    color: C.textLt, align: "center", margin: 0
  });

  s.addText("✦", { x: 4.5, y: 4.4, w: 1, h: 0.5, fontSize: 26, color: C.gold, align: "center", fontFace: "Georgia" });

  s.addText("12", {
    x: 8.5, y: 5.1, w: 1, h: 0.35, fontSize: 9, color: C.textLt, fontFace: "Calibri", align: "right"
  });
}

// ============ Write ============
pres.writeFile({ fileName: "微光集-产品设计展示.pptx" })
  .then(() => console.log("✅ Generated: 微光集-产品设计展示.pptx"))
  .catch(err => console.error("❌ Error:", err));
