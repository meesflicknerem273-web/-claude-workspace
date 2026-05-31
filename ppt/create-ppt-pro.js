const pptxgen = require("@bapunhansdah/pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const path = require("path");
const fs = require("fs");

// ============================================================
// 图标工具
// ============================================================
function renderIconSvg(IconComponent, color, size = 256) {
  return ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color, size: String(size) })
  );
}

async function iconToBase64Png(IconComponent, color, size = 256) {
  const svg = renderIconSvg(IconComponent, color, size);
  const pngBuffer = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + pngBuffer.toString("base64");
}

// 读取预生成的渐变背景为base64
function bgAsset(name) {
  const p = path.join(__dirname, "assets", name + ".png");
  const buf = fs.readFileSync(p);
  return "image/png;base64," + buf.toString("base64");
}

// ============================================================
// 颜色方案
// ============================================================
const C = {
  darkBlue: "1B3A5C",
  sandGold: "C4A35A",
  white: "FFFFFF",
  cream: "F2EFE9",
  textDark: "1E2D3D",
  textMuted: "5D6D7E",
  lightBlue: "E8EDF2",
  darkGold: "A8893E",
  deepNavy: "0F2440",
};

// 动画工厂
const anim = (type, opts = {}) => ({
  type, duration: opts.duration || 600,
  delay: opts.delay || 0,
  trigger: opts.trigger || "onClick",
  ...(opts.direction ? { direction: opts.direction } : {}),
});

const afterPrev = (type, delay = 0) => ({
  type, duration: 500, delay, trigger: "afterPrevious",
});

// ============================================================
// 主函数
// ============================================================
async function main() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = "张颢怀";
  pres.title = "老人与海 - 读书分享";

  // ---- 加载图标 ----
  const { FaPencilAlt, FaGlobeAmericas, FaAnchor, FaUser, FaFish, FaShip, FaQuoteRight, FaBookOpen } = require("react-icons/fa");

  const icoWrite = await iconToBase64Png(FaPencilAlt, "#" + C.darkBlue, 256);
  const icoGlobe = await iconToBase64Png(FaGlobeAmericas, "#" + C.darkBlue, 256);
  const icoAnchor = await iconToBase64Png(FaAnchor, "#" + C.white, 256);
  const icoUser = await iconToBase64Png(FaUser, "#" + C.white, 256);
  const icoFish = await iconToBase64Png(FaFish, "#" + C.white, 256);
  const icoShip = await iconToBase64Png(FaShip, "#" + C.white, 256);
  const icoQuote = await iconToBase64Png(FaQuoteRight, "#" + C.sandGold, 256);
  const icoBook = await iconToBase64Png(FaBookOpen, "#" + C.white, 256);

  // ---- 预加载背景 ----
  const BG_DARK = bgAsset("bg-dark");
  const BG_OCEAN = bgAsset("bg-ocean");
  const BG_GOLD_DARK = bgAsset("bg-gold-dark");
  const BG_CREAM = bgAsset("bg-cream");
  const BG_TEX = bgAsset("texture-dots");

  // ---- 辅助函数 ----
  // 渐变背景 + 可选纹理
  function setBg(slide, bgDataUrl) {
    slide.background = { data: bgDataUrl };
  }

  // 内容页标题（左侧金色竖条 + 标题文字）
  function addTitle(slide, text) {
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.6, y: 0.55, w: 0.06, h: 0.46,
      fill: { color: C.sandGold },
      animation: afterPrev("fadein"),
    });
    slide.addText(text, {
      x: 0.85, y: 0.45, w: 6, h: 0.65,
      fontSize: 28, fontFace: "Georgia", color: C.darkBlue,
      bold: true, align: "left", valign: "middle", margin: 0,
      animation: afterPrev("fadein", 100),
    });
  }

  // ============================================================
  // 第1页：封面 — 渐变 + 纹理 + 动画入场
  // ============================================================
  {
    const slide = pres.addSlide();
    setBg(slide, BG_OCEAN);

    // 金色顶线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 2.5, y: 1.1, w: 5.0, h: 0.012,
      fill: { color: C.sandGold },
      animation: anim("fadein", { duration: 800 }),
    });

    // 主标题（逐个字飞入效果拆分不了，用淡入）
    slide.addText("老人与海", {
      x: 0.8, y: 1.35, w: 8.4, h: 1.3,
      fontSize: 54, fontFace: "Georgia", color: C.white,
      bold: true, align: "center", valign: "middle",
      charSpacing: 10,
      animation: anim("zoom", { duration: 900, delay: 200 }),
    });

    // 下方装饰线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 3.2, y: 2.85, w: 3.6, h: 0.012,
      fill: { color: C.sandGold },
      animation: anim("fadein", { duration: 600, delay: 400 }),
    });

    // 作者
    slide.addText("欧内斯特·海明威", {
      x: 1.0, y: 3.1, w: 8.0, h: 0.55,
      fontSize: 20, fontFace: "Georgia", color: C.sandGold,
      align: "center", valign: "middle",
      charSpacing: 4,
      animation: anim("fadein", { duration: 600, delay: 600 }),
    });

    // 副标题
    slide.addText("THE OLD MAN AND THE SEA", {
      x: 1.0, y: 3.65, w: 8.0, h: 0.4,
      fontSize: 11, fontFace: "Georgia", color: C.white,
      align: "center", valign: "middle",
      charSpacing: 5,
      animation: anim("fadein", { duration: 500, delay: 800 }),
    });

    // 底部金色区块
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0, y: 4.95, w: 10, h: 0.675,
      fill: { color: C.sandGold, transparency: 85 },
      animation: anim("fadein", { duration: 500, delay: 1000 }),
    });
    slide.addText("读 书 分 享", {
      x: 0, y: 4.95, w: 10, h: 0.675,
      fontSize: 13, fontFace: "Calibri", color: C.white,
      align: "center", valign: "middle",
      charSpacing: 8,
      animation: anim("fadein", { duration: 500, delay: 1100 }),
    });
  }

  // ============================================================
  // 第2页：作者简介 — 奶油渐变 + 两栏不对称
  // ============================================================
  {
    const slide = pres.addSlide();
    setBg(slide, BG_CREAM);
    addTitle(slide, "作者简介");

    // 左侧内容
    slide.addText([
      { text: "欧内斯特·海明威", options: { bold: true, fontSize: 20, color: C.darkBlue, breakLine: true } },
      { text: "Ernest Hemingway  /  1899 — 1961", options: { fontSize: 11, color: C.textMuted, breakLine: true, breakLine: true } },
      { text: "美国作家、记者，20世纪最负盛名的小说家之一。", options: { fontSize: 13, color: C.textDark, breakLine: true, breakLine: true } },
      { text: "1954年，因\"精通现代叙事艺术\"获诺贝尔文学奖。", options: { fontSize: 13, color: C.textDark, breakLine: true, breakLine: true } },
      { text: "\"迷惘的一代\"核心人物，历经两次世界大战，", options: { fontSize: 13, color: C.textDark, breakLine: true } },
      { text: "作品以硬汉形象和极简文风影响世界文学。", options: { fontSize: 13, color: C.textDark, breakLine: true, breakLine: true } },
      { text: "代表作：《老人与海》《永别了，武器》", options: { fontSize: 13, color: C.textDark, breakLine: true } },
      { text: "《太阳照常升起》《丧钟为谁而鸣》", options: { fontSize: 13, color: C.textDark } },
    ], {
      x: 0.85, y: 1.5, w: 5.2, h: 3.6,
      fontFace: "Calibri", align: "left", valign: "top",
      paraSpaceAfter: 5, lineSpacingMultiple: 1.35,
      animation: afterPrev("fadein", 200),
    });

    // 右侧大圆形装饰
    slide.addShape(pres.shapes.OVAL, {
      x: 7.0, y: 1.6, w: 2.4, h: 2.4,
      fill: { color: C.darkBlue },
      animation: anim("zoom", { duration: 700, delay: 300 }),
    });
    slide.addImage({
      data: icoWrite, x: 7.6, y: 2.2, w: 1.2, h: 1.2,
    });

    // 右下统计数字
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 7.0, y: 4.3, w: 2.4, h: 0.9,
      fill: { color: C.sandGold, transparency: 20 },
      animation: afterPrev("fadein", 500),
    });
    slide.addText([
      { text: "1954", options: { bold: true, fontSize: 28, color: C.darkBlue, breakLine: true, fontFace: "Georgia" } },
      { text: "诺贝尔文学奖", options: { fontSize: 11, color: C.darkBlue } },
    ], {
      x: 7.0, y: 4.3, w: 2.4, h: 0.9,
      align: "center", valign: "middle",
      animation: afterPrev("fadein", 500),
    });
  }

  // ============================================================
  // 第3页：创作背景 — 白色 + 双卡片
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addTitle(slide, "创作背景");

    const cy = 1.5, cw = 4.1, ch = 3.35;

    // 卡片1
    const c1x = 0.75;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: c1x, y: cy, w: cw, h: ch,
      fill: { color: C.cream },
      shadow: { type: "outer", color: "000000", blur: 8, offset: 3, angle: 135, opacity: 0.10 },
      animation: anim("flyin", { direction: "left", duration: 600 }),
    });
    // 顶条
    slide.addShape(pres.shapes.RECTANGLE, {
      x: c1x, y: cy, w: cw, h: 0.05,
      fill: { color: C.sandGold },
    });
    slide.addImage({ data: icoGlobe, x: c1x + 0.25, y: cy + 0.25, w: 0.4, h: 0.4 });
    slide.addText("出版信息", {
      x: c1x + 0.8, y: cy + 0.18, w: 3, h: 0.5,
      fontSize: 17, fontFace: "Georgia", color: C.darkBlue, bold: true,
      align: "left", valign: "middle", margin: 0,
    });
    slide.addText([
      { text: "1952年首次出版", options: { fontSize: 13, color: C.textDark, bullet: true, breakLine: true } },
      { text: "创作于古巴哈瓦那", options: { fontSize: 13, color: C.textDark, bullet: true, breakLine: true } },
      { text: "发表于《生活》杂志", options: { fontSize: 13, color: C.textDark, bullet: true, breakLine: true } },
      { text: "48小时售出530万册", options: { fontSize: 13, color: C.textDark, bullet: true } },
    ], {
      x: c1x + 0.25, y: cy + 0.85, w: 3.5, h: 2.3,
      fontFace: "Calibri", align: "left", valign: "top", paraSpaceAfter: 10,
      animation: afterPrev("fadein", 300),
    });

    // 卡片2
    const c2x = 5.15;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: c2x, y: cy, w: cw, h: ch,
      fill: { color: C.cream },
      shadow: { type: "outer", color: "000000", blur: 8, offset: 3, angle: 135, opacity: 0.10 },
      animation: anim("flyin", { direction: "right", duration: 600, delay: 150 }),
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x: c2x, y: cy, w: cw, h: 0.05,
      fill: { color: C.sandGold },
    });
    slide.addImage({ data: icoBook, x: c2x + 0.25, y: cy + 0.25, w: 0.4, h: 0.4 });
    slide.addText("历史地位", {
      x: c2x + 0.8, y: cy + 0.18, w: 3, h: 0.5,
      fontSize: 17, fontFace: "Georgia", color: C.darkBlue, bold: true,
      align: "left", valign: "middle", margin: 0,
    });
    slide.addText([
      { text: "1953年获普利策小说奖", options: { fontSize: 13, color: C.textDark, bullet: true, breakLine: true } },
      { text: "1954年助海明威获诺贝尔奖", options: { fontSize: 13, color: C.textDark, bullet: true, breakLine: true } },
      { text: "海明威晚年巅峰之作", options: { fontSize: 13, color: C.textDark, bullet: true, breakLine: true } },
      { text: "20世纪最具影响力的中篇", options: { fontSize: 13, color: C.textDark, bullet: true } },
    ], {
      x: c2x + 0.25, y: cy + 0.85, w: 3.5, h: 2.3,
      fontFace: "Calibri", align: "left", valign: "top", paraSpaceAfter: 10,
      animation: afterPrev("fadein", 450),
    });
  }

  // ============================================================
  // 第4页：主要人物 — 三列卡片
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addTitle(slide, "主要人物");

    const chars = [
      { icon: icoAnchor, name: "圣地亚哥", role: "老渔夫", desc: "84天未捕到鱼的老渔夫，独自在湾流中与大鱼搏斗，象征不屈的硬汉精神" },
      { icon: icoUser, name: "马诺林", role: "小男孩", desc: "圣地亚哥的徒弟与忘年交，代表着希望、传承与纯真的关怀" },
      { icon: icoFish, name: "大海与大鱼", role: "自然的化身", desc: "大海是生计与对手；大马林鱼象征自然的伟力与高贵的尊严" },
    ];

    const sx = 0.75, gap = 0.3, cw = 2.63;

    for (let i = 0; i < chars.length; i++) {
      const cx = sx + i * (cw + gap);
      const c = chars[i];

      // 卡片
      slide.addShape(pres.shapes.RECTANGLE, {
        x: cx, y: 1.55, w: cw, h: 3.3,
        fill: { color: C.cream },
        animation: anim("fadein", { duration: 500, delay: i * 150 }),
      });

      // 图标圆
      slide.addShape(pres.shapes.OVAL, {
        x: cx + (cw - 0.85) / 2, y: 1.8, w: 0.85, h: 0.85,
        fill: { color: C.darkGold },
      });
      slide.addImage({ data: c.icon, x: cx + (cw - 0.48) / 2, y: 1.98, w: 0.48, h: 0.48 });

      // 名字
      slide.addText(c.name, {
        x: cx + 0.1, y: 2.85, w: cw - 0.2, h: 0.38,
        fontSize: 18, fontFace: "Georgia", color: C.darkBlue,
        bold: true, align: "center", valign: "middle",
      });

      // 角色标签
      slide.addText(c.role, {
        x: cx + 0.3, y: 3.22, w: cw - 0.6, h: 0.28,
        fontSize: 10, fontFace: "Calibri", color: C.darkGold,
        align: "center", valign: "middle",
      });

      // 描述
      slide.addText(c.desc, {
        x: cx + 0.2, y: 3.5, w: cw - 0.4, h: 1.15,
        fontSize: 11, fontFace: "Calibri", color: C.textDark,
        align: "center", valign: "top", lineSpacingMultiple: 1.4,
      });
    }
  }

  // ============================================================
  // 第5页：情节概要·上 — 左深蓝面板 + 右步骤
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addTitle(slide, "情节概要");

    // 左侧深蓝面板
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.75, y: 1.5, w: 3.0, h: 3.7,
      fill: { color: C.darkBlue },
      animation: anim("fadein", { duration: 500 }),
    });
    slide.addImage({ data: icoShip, x: 1.55, y: 2.2, w: 1.4, h: 1.4 });
    slide.addText("出  海", {
      x: 1.0, y: 3.8, w: 2.5, h: 0.5,
      fontSize: 22, fontFace: "Georgia", color: C.sandGold,
      bold: true, align: "center", valign: "middle",
      charSpacing: 6,
    });

    // 右侧步骤
    const steps = [
      { num: "01", title: "八十四天未捕到鱼", desc: "老渔夫圣地亚哥被同行嘲笑，只有男孩马诺林相信他、每天帮他收渔具" },
      { num: "02", title: "第八十五天独自出海", desc: "老人驾小船驶向墨西哥湾流深处，决心打破连续84天空手而归的厄运" },
      { num: "03", title: "巨大的马林鱼上钩", desc: "一条比船还长的大马林鱼咬钩，老人凭经验判断这是大鱼，展开耐心较量" },
    ];

    const sy0 = 1.5, sh = 1.15, sg = 0.12;

    for (let i = 0; i < steps.length; i++) {
      const sy = sy0 + i * (sh + sg);
      const s = steps[i];

      // 数字
      slide.addText(s.num, {
        x: 4.1, y: sy, w: 0.65, h: sh,
        fontSize: 26, fontFace: "Georgia", color: C.darkBlue,
        bold: true, align: "center", valign: "middle", margin: 0,
        animation: afterPrev("fadein", i * 150),
      });

      // 分隔线
      slide.addShape(pres.shapes.RECTANGLE, {
        x: 4.85, y: sy + 0.18, w: 0.035, h: sh - 0.36,
        fill: { color: C.sandGold },
      });

      // 标题+描述
      slide.addText([
        { text: s.title, options: { bold: true, fontSize: 14, color: C.darkBlue, breakLine: true } },
        { text: s.desc, options: { fontSize: 11, color: C.textDark } },
      ], {
        x: 5.1, y: sy, w: 4.5, h: sh,
        fontFace: "Calibri", align: "left", valign: "middle",
        lineSpacingMultiple: 1.35,
        animation: afterPrev("fadein", i * 150 + 50),
      });
    }

    // 页码标注
    slide.addText("上", {
      x: 9.0, y: 4.8, w: 0.6, h: 0.4,
      fontSize: 28, fontFace: "Georgia", color: C.sandGold,
      bold: true, align: "center", valign: "middle",
    });
  }

  // ============================================================
  // 第6页：情节概要·下 — 延续风格
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addTitle(slide, "情节概要");

    const steps2 = [
      { num: "04", title: "两天两夜生死搏斗", desc: "老人与大鱼周旋，手被钓索割得血肉模糊、脊背剧痛，最终用鱼叉杀死大鱼" },
      { num: "05", title: "鲨鱼轮番来袭", desc: "血腥引来鲨鱼群，老人用鱼叉、刀、桨、短棍力战，保卫绑在船边的战利品" },
      { num: "06", title: "空骨架回到港口", desc: "大鱼被啃得只剩头尾和脊骨。老人精疲力竭回到小屋，倒头沉沉睡去" },
      { num: "07", title: "男孩泪流满面", desc: "马诺林看到老人伤痕累累的双手后哭了，决定以后永远跟老人一起出海" },
    ];

    const s2y = 1.4, s2h = 0.88, s2g = 0.1;

    for (let i = 0; i < steps2.length; i++) {
      const sy = s2y + i * (s2h + s2g);
      const s = steps2[i];

      // 编号圆
      slide.addShape(pres.shapes.OVAL, {
        x: 0.75, y: sy + 0.14, w: 0.52, h: 0.52,
        fill: { color: C.darkGold },
        animation: afterPrev("fadein", i * 120),
      });
      slide.addText(s.num, {
        x: 0.75, y: sy + 0.14, w: 0.52, h: 0.52,
        fontSize: 15, fontFace: "Georgia", color: C.white,
        bold: true, align: "center", valign: "middle", margin: 0,
      });

      // 标题
      slide.addText(s.title, {
        x: 1.55, y: sy, w: 3.2, h: 0.36,
        fontSize: 15, fontFace: "Georgia", color: C.darkBlue,
        bold: true, align: "left", valign: "middle", margin: 0,
        animation: afterPrev("fadein", i * 120 + 30),
      });

      // 描述
      slide.addText(s.desc, {
        x: 1.55, y: sy + 0.34, w: 7.3, h: 0.52,
        fontSize: 11, fontFace: "Calibri", color: C.textDark,
        align: "left", valign: "top", lineSpacingMultiple: 1.35,
        animation: afterPrev("fadein", i * 120 + 50),
      });
    }

    slide.addText("下", {
      x: 9.0, y: 4.8, w: 0.6, h: 0.4,
      fontSize: 28, fontFace: "Georgia", color: C.sandGold,
      bold: true, align: "center", valign: "middle",
    });
  }

  // ============================================================
  // 第7页：主题思想 — 分割式布局
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };

    // 左深蓝半屏
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0, y: 0, w: 4.6, h: 5.625,
      fill: { color: C.deepNavy },
      animation: anim("fadein", { duration: 600 }),
    });

    // 大引号
    slide.addImage({
      data: icoQuote, x: 0.9, y: 0.8, w: 0.75, h: 0.75,
    });

    // 核心名言
    slide.addText([
      { text: "人可以被毁灭，", options: { fontSize: 27, color: C.white, breakLine: true, fontFace: "Georgia", bold: true } },
      { text: "但不能被打败。", options: { fontSize: 27, color: C.sandGold, fontFace: "Georgia", bold: true } },
    ], {
      x: 0.5, y: 1.7, w: 3.6, h: 1.4,
      align: "left", valign: "middle", lineSpacingMultiple: 1.45,
      animation: anim("fadein", { duration: 700, delay: 300 }),
    });

    slide.addText("—— 圣地亚哥", {
      x: 0.5, y: 3.15, w: 3.6, h: 0.38,
      fontSize: 13, fontFace: "Calibri", color: C.sandGold,
      align: "right", italic: true,
      animation: afterPrev("fadein", 200),
    });

    slide.addShape(pres.shapes.RECTANGLE, {
      x: 1.3, y: 3.75, w: 2.0, h: 0.012,
      fill: { color: C.sandGold },
      animation: afterPrev("fadein", 300),
    });

    // 右半：主题分析
    slide.addText("核心主题", {
      x: 5.15, y: 0.5, w: 4.0, h: 0.6,
      fontSize: 24, fontFace: "Georgia", color: C.darkBlue,
      bold: true, align: "left", valign: "middle", margin: 0,
      animation: afterPrev("fadein", 100),
    });

    const themes = [
      ["硬汉精神", "面对无法对抗的力量，保持尊严与勇气，在失败中坚持到底"],
      ["人与自然", "老人视大鱼为兄弟而非敌人——敬畏与征服的永恒矛盾"],
      ["孤独与尊严", "独自在海上与孤独共处，在极限中捍卫人的尊严"],
      ["失败与胜利", "表面只剩骨架是失败，精神不屈却是最高的胜利"],
    ];

    themes.forEach((t, i) => {
      slide.addText([
        { text: t[0], options: { bold: true, fontSize: 14, color: C.darkBlue, breakLine: true } },
        { text: t[1], options: { fontSize: 11, color: C.textDark } },
      ], {
        x: 5.15, y: 1.3 + i * 0.92, w: 4.3, h: 0.85,
        fontFace: "Calibri", align: "left", valign: "top",
        lineSpacingMultiple: 1.3,
        animation: afterPrev("fadein", i * 150 + 100),
      });
    });
  }

  // ============================================================
  // 第8页：经典语录 — 奶油渐变 + 大引号
  // ============================================================
  {
    const slide = pres.addSlide();
    setBg(slide, BG_CREAM);
    addTitle(slide, "经典语录");

    const quotes = [
      { text: "人可以被毁灭，但不能被打败。", note: "—— 全书最核心的精神宣言" },
      { text: "每一天都是一个新的日子。走运当然是好的，不过我情愿做到分毫不差。", note: "—— 圣地亚哥的人生信条" },
      { text: "一个人并不是生来要给打败的，你尽可以把他消灭掉，可就是打不败他。", note: "—— 海明威对硬汉精神的终极注解" },
    ];

    for (let i = 0; i < quotes.length; i++) {
      const qy = 1.6 + i * 1.22;
      const q = quotes[i];

      // 金色竖条
      slide.addShape(pres.shapes.RECTANGLE, {
        x: 0.75, y: qy, w: 0.06, h: 0.95,
        fill: { color: C.sandGold },
        animation: afterPrev("fadein", i * 150),
      });

      // 小引号
      slide.addImage({ data: icoQuote, x: 1.05, y: qy + 0.06, w: 0.25, h: 0.25 });

      // 语录
      slide.addText(q.text, {
        x: 1.5, y: qy, w: 7.3, h: 0.65,
        fontSize: 16, fontFace: "Georgia", color: C.darkBlue,
        align: "left", valign: "middle", italic: true,
        lineSpacingMultiple: 1.35,
        animation: afterPrev("fadein", i * 150 + 80),
      });

      // 出处
      slide.addText(q.note, {
        x: 1.5, y: qy + 0.65, w: 7.3, h: 0.28,
        fontSize: 10, fontFace: "Calibri", color: C.textMuted,
        align: "left", valign: "middle",
        animation: afterPrev("fadein", i * 150 + 120),
      });
    }
  }

  // ============================================================
  // 第9页：艺术特色 — 图标行
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addTitle(slide, "艺术特色");

    const feats = [
      { icon: icoFish, title: "冰山理论", desc: "只写水面上的八分之一，剩下八分之七留给读者想象——语言极简，意蕴极深" },
      { icon: icoBook, title: "电报式语言", desc: "摒弃形容词和复杂句式，用最简单的词汇组合传达最深刻的情感与思想" },
      { icon: icoAnchor, title: "丰富的象征", desc: "大海=人生，大鱼=理想与尊严，鲨鱼=破坏力量，老人=人类不屈的坚韧" },
    ];

    for (let i = 0; i < feats.length; i++) {
      const fy = 1.6 + i * 1.18;
      const f = feats[i];

      // 图标圆
      slide.addShape(pres.shapes.OVAL, {
        x: 0.8, y: fy + 0.08, w: 0.7, h: 0.7,
        fill: { color: C.darkGold },
        animation: afterPrev("fadein", i * 150),
      });
      slide.addImage({ data: f.icon, x: 0.97, y: fy + 0.25, w: 0.36, h: 0.36 });

      // 标题
      slide.addText(f.title, {
        x: 1.8, y: fy, w: 3.0, h: 0.38,
        fontSize: 16, fontFace: "Georgia", color: C.darkBlue,
        bold: true, align: "left", valign: "middle", margin: 0,
        animation: afterPrev("fadein", i * 150 + 80),
      });

      // 描述
      slide.addText(f.desc, {
        x: 1.8, y: fy + 0.38, w: 7.0, h: 0.6,
        fontSize: 11, fontFace: "Calibri", color: C.textDark,
        align: "left", valign: "top", lineSpacingMultiple: 1.4,
        animation: afterPrev("fadein", i * 150 + 120),
      });
    }

    // 底部装饰线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.8, y: 5.1, w: 8.0, h: 0.012,
      fill: { color: C.sandGold },
      animation: afterPrev("fadein", 500),
    });
  }

  // ============================================================
  // 第10页：结束页 — 深色渐变 + 优雅收尾
  // ============================================================
  {
    const slide = pres.addSlide();
    setBg(slide, BG_GOLD_DARK);

    // 顶线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 3.5, y: 1.3, w: 3.0, h: 0.012,
      fill: { color: C.sandGold },
      animation: anim("fadein", { duration: 600 }),
    });

    // 感谢
    slide.addText("谢谢聆听", {
      x: 1.0, y: 1.55, w: 8.0, h: 1.15,
      fontSize: 46, fontFace: "Georgia", color: C.white,
      bold: true, align: "center", valign: "middle",
      charSpacing: 8,
      animation: anim("zoom", { duration: 800, delay: 300 }),
    });

    // 底线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 3.5, y: 2.95, w: 3.0, h: 0.012,
      fill: { color: C.sandGold },
      animation: anim("fadein", { duration: 500, delay: 600 }),
    });

    // 互动
    slide.addText("欢迎交流讨论", {
      x: 1.0, y: 3.2, w: 8.0, h: 0.55,
      fontSize: 16, fontFace: "Calibri", color: C.sandGold,
      align: "center", valign: "middle",
      animation: anim("fadein", { duration: 500, delay: 800 }),
    });

    // 书名
    slide.addText("《老人与海》· 欧内斯特·海明威", {
      x: 2.0, y: 4.5, w: 6.0, h: 0.35,
      fontSize: 11, fontFace: "Calibri", color: C.white,
      align: "center", valign: "middle",
      charSpacing: 3,
      animation: anim("fadein", { duration: 500, delay: 1000 }),
    });
  }

  // ============================================================
  // 保存
  // ============================================================
  const outPath = path.join(__dirname, "老人与海-读书分享-专业版.pptx");
  await pres.writeFile({ fileName: outPath });
  console.log("专业版PPT已生成: " + outPath);
  console.log("特性: 渐变背景 | 动画入场 | SVG图标 | 纹理叠加");
}

main().catch((err) => {
  console.error("生成失败:", err.message);
  console.error(err.stack);
  process.exit(1);
});
