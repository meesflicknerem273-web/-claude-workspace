const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");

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

// ============================================================
// 颜色方案（已优化对比度）
// ============================================================
const C = {
  darkBlue: "1B3A5C",
  sandGold: "C4A35A",        // 仅用于大面积装饰色块
  white: "FFFFFF",
  cream: "F7F3EC",
  textDark: "1E2D3D",
  textMuted: "5D6D7E",       // 加深以提高白色/奶油色背景上的对比度(≥4.5:1)
  lightBlue: "E8EDF2",
  darkGold: "A8893E",        // 深金色，在小尺寸元素上替代浅金色
};

// 工厂函数
const makeShadow = () => ({
  type: "outer", color: "000000", blur: 6, offset: 2, angle: 135, opacity: 0.12,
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

  const iconAuthor = await iconToBase64Png(FaPencilAlt, "#" + C.darkBlue, 256);
  const iconGlobe = await iconToBase64Png(FaGlobeAmericas, "#" + C.darkBlue, 256);
  const iconAnchor = await iconToBase64Png(FaAnchor, "#" + C.white, 256);
  const iconUser = await iconToBase64Png(FaUser, "#" + C.white, 256);
  const iconFish = await iconToBase64Png(FaFish, "#" + C.white, 256);
  const iconShip = await iconToBase64Png(FaShip, "#" + C.white, 256);
  const iconQuote = await iconToBase64Png(FaQuoteRight, "#" + C.sandGold, 256);
  const iconBook = await iconToBase64Png(FaBookOpen, "#" + C.white, 256);

  // ---- 辅助函数：内容页标题 ----
  // 标题底部在 y=1.15，后续内容统一从 y=1.5 开始
  function addPageTitle(slide, title) {
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.5, y: 0.55, w: 0.07, h: 0.5,
      fill: { color: C.sandGold },
    });
    slide.addText(title, {
      x: 0.75, y: 0.45, w: 5, h: 0.7,
      fontSize: 30, fontFace: "Georgia", color: C.darkBlue,
      bold: true, align: "left", valign: "middle", margin: 0,
    });
  }

  // ============================================================
  // 第1页：封面
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.darkBlue };

    // 顶部装饰线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 3.0, y: 1.3, w: 4.0, h: 0.015,
      fill: { color: C.sandGold },
    });

    // 主标题
    slide.addText("老人与海", {
      x: 1.0, y: 1.55, w: 8.0, h: 1.3,
      fontSize: 52, fontFace: "Georgia", color: C.white,
      bold: true, align: "center", valign: "middle",
      charSpacing: 8,
    });

    // 下方金色装饰线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 3.5, y: 3.05, w: 3.0, h: 0.015,
      fill: { color: C.sandGold },
    });

    // 作者名
    slide.addText("欧内斯特·海明威 著", {
      x: 1.0, y: 3.25, w: 8.0, h: 0.55,
      fontSize: 18, fontFace: "Georgia", color: C.sandGold,
      align: "center", valign: "middle", charSpacing: 3,
    });

    // 副标题
    slide.addText("读书分享会", {
      x: 1.0, y: 3.85, w: 8.0, h: 0.45,
      fontSize: 14, fontFace: "Calibri", color: C.white,
      align: "center", valign: "middle",
      transparency: 40,
    });

    // 底部波浪（修正溢出：全部保持在5.625以内）
    slide.addShape(pres.shapes.OVAL, {
      x: 2.0, y: 4.85, w: 1.5, h: 0.55,
      fill: { color: C.white, transparency: 93 },
    });
    slide.addShape(pres.shapes.OVAL, {
      x: 3.5, y: 4.75, w: 2.0, h: 0.65,
      fill: { color: C.white, transparency: 93 },
    });
    slide.addShape(pres.shapes.OVAL, {
      x: 5.5, y: 4.8, w: 1.8, h: 0.55,
      fill: { color: C.white, transparency: 93 },
    });
    slide.addShape(pres.shapes.OVAL, {
      x: 7.3, y: 4.85, w: 1.3, h: 0.5,
      fill: { color: C.white, transparency: 93 },
    });
  }

  // ============================================================
  // 第2页：作者简介
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addPageTitle(slide, "作者简介");

    // 左侧文字区域
    slide.addText([
      { text: "欧内斯特·海明威", options: { bold: true, fontSize: 18, color: C.darkBlue, breakLine: true } },
      { text: "Ernest Hemingway，1899—1961", options: { fontSize: 12, color: C.textMuted, breakLine: true, breakLine: true } },
      { text: "美国作家、记者，20世纪最著名的小说家之一。", options: { fontSize: 14, color: C.textDark, breakLine: true, breakLine: true } },
      { text: "1954年获诺贝尔文学奖，", options: { fontSize: 14, color: C.textDark, breakLine: true } },
      { text: "颁奖词称其\"精通现代叙事艺术\"。", options: { fontSize: 14, color: C.textDark, breakLine: true, breakLine: true } },
      { text: "\"迷惘的一代\"代表作家，", options: { fontSize: 14, color: C.textDark, breakLine: true } },
      { text: "经历过两次世界大战，", options: { fontSize: 14, color: C.textDark, breakLine: true } },
      { text: "作品以硬汉形象和简洁文风著称。", options: { fontSize: 14, color: C.textDark } },
    ], {
      x: 0.75, y: 1.5, w: 5.5, h: 3.6,
      fontFace: "Calibri", align: "left", valign: "top",
      paraSpaceAfter: 6, lineSpacingMultiple: 1.3,
    });

    // 右侧图标圆形背景
    slide.addShape(pres.shapes.OVAL, {
      x: 7.2, y: 1.8, w: 2.0, h: 2.0,
      fill: { color: C.lightBlue },
    });
    slide.addImage({
      data: iconAuthor,
      x: 7.65, y: 2.25, w: 1.1, h: 1.1,
    });

    // 右下角装饰色块（内移避免贴边）
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 8.3, y: 4.3, w: 1.5, h: 1.125,
      fill: { color: C.darkBlue },
    });
  }

  // ============================================================
  // 第3页：创作背景
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.cream };
    addPageTitle(slide, "创作背景");

    const cardY = 1.5;
    const cardW = 4.1;
    const cardH = 3.3;
    const cardGap = 0.3;  // x间距

    // 左侧卡片：出版信息
    const card1X = 0.75;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: card1X, y: cardY, w: cardW, h: cardH,
      fill: { color: C.white }, shadow: makeShadow(),
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x: card1X, y: cardY, w: cardW, h: 0.06,
      fill: { color: C.sandGold },
    });
    slide.addImage({
      data: iconGlobe,
      x: card1X + 0.2, y: cardY + 0.25, w: 0.45, h: 0.45,
    });
    slide.addText("出版信息", {
      x: card1X + 0.8, y: cardY + 0.2, w: 3.0, h: 0.5,
      fontSize: 18, fontFace: "Georgia", color: C.darkBlue,
      bold: true, align: "left", valign: "middle", margin: 0,
    });
    slide.addText([
      { text: "1952年首次出版", options: { fontSize: 14, color: C.textDark, bullet: true, breakLine: true } },
      { text: "创作于古巴哈瓦那", options: { fontSize: 14, color: C.textDark, bullet: true, breakLine: true } },
      { text: "发表于《生活》杂志", options: { fontSize: 14, color: C.textDark, bullet: true, breakLine: true } },
      { text: "48小时内售出530万册", options: { fontSize: 14, color: C.textDark, bullet: true } },
    ], {
      x: card1X + 0.2, y: cardY + 0.9, w: 3.6, h: 2.2,
      fontFace: "Calibri", align: "left", valign: "top",
      paraSpaceAfter: 10,
    });

    // 右侧卡片：历史地位
    const card2X = card1X + cardW + cardGap;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: card2X, y: cardY, w: cardW, h: cardH,
      fill: { color: C.white }, shadow: makeShadow(),
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      x: card2X, y: cardY, w: cardW, h: 0.06,
      fill: { color: C.sandGold },
    });
    slide.addImage({
      data: iconBook,
      x: card2X + 0.2, y: cardY + 0.25, w: 0.45, h: 0.45,
    });
    slide.addText("历史地位", {
      x: card2X + 0.8, y: cardY + 0.2, w: 3.0, h: 0.5,
      fontSize: 18, fontFace: "Georgia", color: C.darkBlue,
      bold: true, align: "left", valign: "middle", margin: 0,
    });
    slide.addText([
      { text: "1953年获普利策小说奖", options: { fontSize: 14, color: C.textDark, bullet: true, breakLine: true } },
      { text: "1954年助海明威获诺贝尔文学奖", options: { fontSize: 14, color: C.textDark, bullet: true, breakLine: true } },
      { text: "海明威晚年代表作", options: { fontSize: 14, color: C.textDark, bullet: true, breakLine: true } },
      { text: "20世纪最具影响力的中篇小说之一", options: { fontSize: 14, color: C.textDark, bullet: true } },
    ], {
      x: card2X + 0.2, y: cardY + 0.9, w: 3.6, h: 2.2,
      fontFace: "Calibri", align: "left", valign: "top",
      paraSpaceAfter: 10,
    });
  }

  // ============================================================
  // 第4页：主要人物（修正间距和边距）
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addPageTitle(slide, "主要人物");

    const chars = [
      { icon: iconAnchor, name: "圣地亚哥", desc: "老渔夫，84天未捕到鱼，独自在湾流中与大鱼搏斗，象征不屈的硬汉精神" },
      { icon: iconUser, name: "马诺林", desc: "小男孩，圣地亚哥的徒弟与忘年交，代表希望与传承，始终关心老人" },
      { icon: iconFish, name: "大海与大鱼", desc: "大海既是生计来源也是对手；大马林鱼象征自然的力量与尊严" },
    ];

    const startX = 0.75;
    const gap = 0.3;          // 增大间距（原来0.15 → 0.3）
    const totalW = 10 - 0.75 * 2; // 8.5"有效宽度，左右均等边距
    const colW = (totalW - 2 * gap) / 3; // ≈ 2.633"

    for (let i = 0; i < chars.length; i++) {
      const cx = startX + i * (colW + gap);
      const c = chars[i];

      // 卡片背景
      slide.addShape(pres.shapes.RECTANGLE, {
        x: cx, y: 1.5, w: colW, h: 3.4,
        fill: { color: C.cream },
      });

      // 深金色圆形背景（替代浅金#C4A35A，增强与白色图标的对比度）
      slide.addShape(pres.shapes.OVAL, {
        x: cx + (colW - 0.9) / 2, y: 1.75, w: 0.9, h: 0.9,
        fill: { color: C.darkGold },
      });
      slide.addImage({
        data: c.icon,
        x: cx + (colW - 0.5) / 2, y: 1.95, w: 0.5, h: 0.5,
      });

      // 人物名
      slide.addText(c.name, {
        x: cx + 0.15, y: 2.85, w: colW - 0.3, h: 0.45,
        fontSize: 18, fontFace: "Georgia", color: C.darkBlue,
        bold: true, align: "center", valign: "middle",
      });

      // 描述
      slide.addText(c.desc, {
        x: cx + 0.2, y: 3.3, w: colW - 0.4, h: 1.4,
        fontSize: 12, fontFace: "Calibri", color: C.textDark,
        align: "center", valign: "top", lineSpacingMultiple: 1.4,
      });
    }
  }

  // ============================================================
  // 第5页：情节概要·上（修正对比度和文字空间）
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addPageTitle(slide, "情节概要（上）");

    // 左侧深蓝面板
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.75, y: 1.5, w: 3.0, h: 3.6,
      fill: { color: C.darkBlue },
    });
    slide.addImage({
      data: iconShip,
      x: 1.55, y: 2.3, w: 1.4, h: 1.4,
    });
    slide.addText("出海", {
      x: 1.0, y: 3.85, w: 2.5, h: 0.5,
      fontSize: 20, fontFace: "Georgia", color: C.sandGold,
      bold: true, align: "center", valign: "middle",
    });

    // 右侧步骤（增大间距和文字区域）
    const steps = [
      { num: "01", title: "八十四天", desc: "老渔夫圣地亚哥已经连续84天没有捕到一条鱼，被其他渔夫嘲笑，只有男孩马诺林相信他" },
      { num: "02", title: "第八十五天", desc: "老人独自驾小船驶向远海，深入墨西哥湾流，决心打破霉运" },
      { num: "03", title: "巨大的马林鱼", desc: "一条比小船还长的大马林鱼咬钩，老人凭经验判断这是条大鱼，开始拉线较量" },
    ];

    const stepStartY = 1.5;
    const stepH = 1.15;
    const stepGap = 0.1;

    for (let i = 0; i < steps.length; i++) {
      const sy = stepStartY + i * (stepH + stepGap);
      const s = steps[i];

      // 数字用深蓝色（替换原来的金色，解决对比度问题）
      slide.addText(s.num, {
        x: 4.1, y: sy, w: 0.7, h: stepH,
        fontSize: 28, fontFace: "Georgia", color: C.darkBlue,
        bold: true, align: "center", valign: "middle", margin: 0,
      });

      // 分隔线加粗、加深
      slide.addShape(pres.shapes.RECTANGLE, {
        x: 4.85, y: sy + 0.15, w: 0.04, h: stepH - 0.3,
        fill: { color: C.sandGold },
      });

      // 标题+描述（增大文字框）
      slide.addText([
        { text: s.title, options: { bold: true, fontSize: 15, color: C.darkBlue, breakLine: true } },
        { text: s.desc, options: { fontSize: 12, color: C.textDark } },
      ], {
        x: 5.1, y: sy, w: 4.5, h: stepH,
        fontFace: "Calibri", align: "left", valign: "middle",
        lineSpacingMultiple: 1.3,
      });
    }
  }

  // ============================================================
  // 第6页：情节概要·下（修正对比度、间距、文字空间）
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addPageTitle(slide, "情节概要（下）");

    const steps2 = [
      { num: "04", title: "两天两夜的搏斗", desc: "老人与大鱼周旋两天两夜，手被钓索割破、背脊酸痛，但他始终不放弃，最终用鱼叉杀死大鱼" },
      { num: "05", title: "鲨鱼轮番来袭", desc: "血腥味引来鲨鱼群，老人用鱼叉、刀、短棍与鲨鱼搏斗，保卫自己的战利品" },
      { num: "06", title: "空骨架归来", desc: "回到港口时，大鱼只剩下一副骨架。老人筋疲力尽地回到小屋，沉沉睡去" },
      { num: "07", title: "孩子的守候", desc: "马诺林看到老人伤痕累累的双手哭了，决定以后永远跟老人一起出海" },
    ];

    const step2StartY = 1.4;
    const step2H = 0.92;
    const step2Gap = 0.07;

    for (let i = 0; i < steps2.length; i++) {
      const sy = step2StartY + i * (step2H + step2Gap);
      const s = steps2[i];

      // 深金色圆形 + 深蓝色数字（对比度充足）
      slide.addShape(pres.shapes.OVAL, {
        x: 0.75, y: sy + 0.15, w: 0.55, h: 0.55,
        fill: { color: C.darkGold },
      });
      slide.addText(s.num, {
        x: 0.75, y: sy + 0.15, w: 0.55, h: 0.55,
        fontSize: 16, fontFace: "Georgia", color: C.darkBlue,
        bold: true, align: "center", valign: "middle", margin: 0,
      });

      // 标题
      slide.addText(s.title, {
        x: 1.55, y: sy, w: 3.0, h: 0.38,
        fontSize: 16, fontFace: "Georgia", color: C.darkBlue,
        bold: true, align: "left", valign: "middle", margin: 0,
      });

      // 描述（增大文字框高度）
      slide.addText(s.desc, {
        x: 1.55, y: sy + 0.36, w: 7.3, h: 0.56,
        fontSize: 12, fontFace: "Calibri", color: C.textDark,
        align: "left", valign: "top", lineSpacingMultiple: 1.3,
      });
    }

    // 右侧装饰虚线
    slide.addShape(pres.shapes.LINE, {
      x: 9.3, y: 1.5, w: 0, h: 3.5,
      line: { color: C.sandGold, width: 1.5, dashType: "dash" },
    });
  }

  // ============================================================
  // 第7页：主题思想（优化左右布局平衡）
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };

    // 左半部分深蓝背景
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0, y: 0, w: 4.8, h: 5.625,
      fill: { color: C.darkBlue },
    });

    // 大引号图标
    slide.addImage({
      data: iconQuote,
      x: 1.0, y: 0.9, w: 0.8, h: 0.8,
    });

    // 核心名言
    slide.addText([
      { text: "人可以被毁灭，", options: { fontSize: 26, color: C.white, breakLine: true, fontFace: "Georgia", bold: true } },
      { text: "但不能被打败。", options: { fontSize: 26, color: C.sandGold, fontFace: "Georgia", bold: true } },
    ], {
      x: 0.5, y: 1.8, w: 3.8, h: 1.5,
      align: "left", valign: "middle", lineSpacingMultiple: 1.4,
    });

    // 出处标注
    slide.addText("—— 圣地亚哥", {
      x: 0.5, y: 3.3, w: 3.8, h: 0.4,
      fontSize: 13, fontFace: "Calibri", color: C.sandGold,
      align: "right", italic: true,
    });

    // 分割线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 1.4, y: 3.9, w: 2.0, h: 0.015,
      fill: { color: C.sandGold },
    });

    // 右半部分主题分析
    slide.addText("核心主题", {
      x: 5.3, y: 0.55, w: 4.0, h: 0.6,
      fontSize: 24, fontFace: "Georgia", color: C.darkBlue,
      bold: true, align: "left", valign: "middle", margin: 0,
    });

    slide.addText([
      { text: "硬汉精神", options: { bold: true, fontSize: 15, color: C.darkBlue, breakLine: true } },
      { text: "面对无法对抗的自然力量，保持尊严与勇气，在失败中坚持到底", options: { fontSize: 12, color: C.textDark, breakLine: true, breakLine: true } },
      { text: "人与自然", options: { bold: true, fontSize: 15, color: C.darkBlue, breakLine: true } },
      { text: "老人视大鱼为兄弟而非敌人——对自然的敬畏与征服的矛盾", options: { fontSize: 12, color: C.textDark, breakLine: true, breakLine: true } },
      { text: "孤独与尊严", options: { bold: true, fontSize: 15, color: C.darkBlue, breakLine: true } },
      { text: "独自在海上与孤独共处，在极限中坚守人的尊严", options: { fontSize: 12, color: C.textDark, breakLine: true, breakLine: true } },
      { text: "失败与胜利", options: { bold: true, fontSize: 15, color: C.darkBlue, breakLine: true } },
      { text: "表面失败了（只剩骨架），精神上却获得了最高胜利", options: { fontSize: 12, color: C.textDark } },
    ], {
      x: 5.3, y: 1.25, w: 4.2, h: 4.0,
      fontFace: "Calibri", align: "left", valign: "top",
      paraSpaceAfter: 4, lineSpacingMultiple: 1.25,
    });
  }

  // ============================================================
  // 第8页：经典语录（增大文字框防溢出）
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.cream };
    addPageTitle(slide, "经典语录");

    const quotes = [
      { text: "人可以被毁灭，但不能被打败。", note: "—— 全书核心" },
      { text: "每一天都是一个新的日子。走运当然是好的，不过我情愿做到分毫不差。", note: "—— 圣地亚哥的信念" },
      { text: "一个人并不是生来要给打败的，你尽可以把他消灭掉，可就是打不败他。", note: "—— 海明威的注解" },
    ];

    const qStartY = 1.5;
    const qGap = 1.25;

    for (let i = 0; i < quotes.length; i++) {
      const qy = qStartY + i * qGap;
      const q = quotes[i];

      // 左侧金色竖条
      slide.addShape(pres.shapes.RECTANGLE, {
        x: 0.75, y: qy, w: 0.07, h: 1.0,
        fill: { color: C.sandGold },
      });

      // 引号图标
      slide.addImage({
        data: iconQuote,
        x: 1.1, y: qy + 0.06, w: 0.28, h: 0.28,
      });

      // 语录正文（增大高度容纳两行中文）
      slide.addText(q.text, {
        x: 1.55, y: qy, w: 7.3, h: 0.72,
        fontSize: 16, fontFace: "Georgia", color: C.darkBlue,
        align: "left", valign: "middle", italic: true,
        lineSpacingMultiple: 1.3,
      });

      // 出处
      slide.addText(q.note, {
        x: 1.55, y: qy + 0.72, w: 7.3, h: 0.28,
        fontSize: 11, fontFace: "Calibri", color: C.textMuted,
        align: "left", valign: "middle",
      });
    }
  }

  // ============================================================
  // 第9页：艺术特色
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.white };
    addPageTitle(slide, "艺术特色");

    const features = [
      { icon: iconFish, title: "冰山理论", desc: "海明威只写露出水面的八分之一，水下八分之七留给读者想象。语言极简，意蕴极深。" },
      { icon: iconBook, title: "简洁文风", desc: "电报式语言，不用形容词和复杂句式，用最简单的词汇传达最深刻的情感。" },
      { icon: iconAnchor, title: "象征手法", desc: "大海象征人生，大鱼象征理想与尊严，鲨鱼象征破坏力量，老人象征人类的坚韧。" },
    ];

    const fStartY = 1.5;
    const fH = 1.15;
    const fGap = 0.12;

    for (let i = 0; i < features.length; i++) {
      const fy = fStartY + i * (fH + fGap);
      const f = features[i];

      // 图标圆形背景（深金色，图标白色）
      slide.addShape(pres.shapes.OVAL, {
        x: 0.75, y: fy + 0.1, w: 0.75, h: 0.75,
        fill: { color: C.darkGold },
      });
      slide.addImage({
        data: f.icon,
        x: 0.93, y: fy + 0.28, w: 0.4, h: 0.4,
      });

      // 标题
      slide.addText(f.title, {
        x: 1.8, y: fy, w: 3.0, h: 0.4,
        fontSize: 17, fontFace: "Georgia", color: C.darkBlue,
        bold: true, align: "left", valign: "middle", margin: 0,
      });

      // 描述
      slide.addText(f.desc, {
        x: 1.8, y: fy + 0.42, w: 7.0, h: 0.65,
        fontSize: 12, fontFace: "Calibri", color: C.textDark,
        align: "left", valign: "top", lineSpacingMultiple: 1.4,
      });
    }

    // 底部装饰条（宽度与内容一致）
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.75, y: 5.1, w: 8.05, h: 0.015,
      fill: { color: C.sandGold },
    });
  }

  // ============================================================
  // 第10页：结束页
  // ============================================================
  {
    const slide = pres.addSlide();
    slide.background = { color: C.darkBlue };

    // 顶部装饰线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 3.5, y: 1.5, w: 3.0, h: 0.015,
      fill: { color: C.sandGold },
    });

    // 谢谢
    slide.addText("谢谢聆听", {
      x: 1.0, y: 1.8, w: 8.0, h: 1.2,
      fontSize: 44, fontFace: "Georgia", color: C.white,
      bold: true, align: "center", valign: "middle",
      charSpacing: 6,
    });

    // 下方金色线
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 3.5, y: 3.2, w: 3.0, h: 0.015,
      fill: { color: C.sandGold },
    });

    // 讨论环节
    slide.addText("欢迎讨论交流", {
      x: 1.0, y: 3.45, w: 8.0, h: 0.55,
      fontSize: 16, fontFace: "Calibri", color: C.sandGold,
      align: "center", valign: "middle",
    });

    // 底部波浪
    slide.addShape(pres.shapes.OVAL, {
      x: 1.5, y: 4.85, w: 2.0, h: 0.6,
      fill: { color: C.white, transparency: 94 },
    });
    slide.addShape(pres.shapes.OVAL, {
      x: 3.5, y: 4.75, w: 2.5, h: 0.7,
      fill: { color: C.white, transparency: 94 },
    });
    slide.addShape(pres.shapes.OVAL, {
      x: 6.0, y: 4.85, w: 2.0, h: 0.55,
      fill: { color: C.white, transparency: 94 },
    });

    // 书名标注（减小透明度，提高对比度）
    slide.addText("《老人与海》· 欧内斯特·海明威", {
      x: 2.0, y: 4.5, w: 6.0, h: 0.35,
      fontSize: 11, fontFace: "Calibri", color: C.white,
      align: "center", valign: "middle",
      transparency: 30,
    });
  }

  // ============================================================
  // 保存文件
  // ============================================================
  const outPath = "D:\\Claude_Workspace\\ppt\\老人与海-读书分享.pptx";
  await pres.writeFile({ fileName: outPath });
  console.log("PPT 已生成: " + outPath);
}

main().catch(err => {
  console.error("生成失败:", err);
  process.exit(1);
});
