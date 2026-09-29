/* =========================================================================
   html2docx.js  ―  技術仕様書 HTML → Word（.docx）変換
   Microsoft Intune 技術仕様書（INT-SPEC-2026-01）用
   使い方: NODE_PATH="$(npm root -g)" node build/html2docx.js
   ========================================================================= */
'use strict';
const fs = require('fs');
const path = require('path');
const D = require('docx');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType,
  Header, Footer, PageNumber, PageBreak, TableOfContents, LevelFormat,
  VerticalAlign, TableLayoutType, convertMillimetersToTwip
} = D;

/* ---------- 基本パラメータ ---------- */
const FONT = 'Yu Gothic';          // 本文フォント
const FONT_EA = '游ゴシック';
const FONT_MONO = 'Consolas';
const SZ = 21;                     // 10.5pt（half-point）
const SZ_SMALL = 18;               // 9pt
const ACCENT = '1F4E79';
const LINE = 'D7DEE7';
const HEADSHADE = '1F4E79';
const ALTSHADE = 'F5F7FA';
const NOTESHADE = 'EEF4FB';
const WARNSHADE = 'FFF8E6';

const PAGE_W = 11906;                        // A4 幅（DXA）
const MARGIN = convertMillimetersToTwip(20); // 20mm
const CONTENT_W = PAGE_W - MARGIN * 2;       // 表の総幅

/* ---------- ユーティリティ ---------- */
const decode = (s) => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
  .replace(/&quot;/g, '"').replace(/&#39;/g, "'")
  .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&');

function readBody(file) {
  const s = fs.readFileSync(file, 'utf8');
  // 目次 div の直後から footer の手前までが本文
  const start = s.indexOf('</div>', s.indexOf('<div class="toc">')) + '</div>'.length;
  const end = s.indexOf('<footer>');
  return s.slice(start, end);
}

/* ---------- ブロック分解 ---------- */
function parseBlocks(s) {
  const blocks = [];
  let i = 0;
  const re = /<(h2|h3|h4|p|ul|ol|table|div)\b[^>]*>/g;
  while (i < s.length) {
    re.lastIndex = i;
    const r = re.exec(s);
    if (!r) break;
    const tag = r[1];
    const open = r[0];
    const close = '</' + tag + '>';
    const bodyStart = r.index + open.length;
    const end = s.indexOf(close, bodyStart);
    if (end < 0) break;
    blocks.push({ tag, open, inner: s.slice(bodyStart, end) });
    i = end + close.length;
  }
  return blocks;
}

/* ---------- インライン（TextRun 配列） ---------- */
function inline(html, base) {
  base = base || {};
  // span.tag は【 】付きの強調表記に置換してから処理する
  html = html.replace(/<span class="tag[^"]*">([\s\S]*?)<\/span>/g, '<tagm>【$1】</tagm>');
  const out = [];
  const stack = [];
  const re = /<(\/?)(strong|code|em|tagm|br)\b[^>]*>/g;
  let last = 0, m;
  const flush = (txt) => {
    if (!txt) return;
    const has = (t) => stack.some((x) => x === t);
    out.push(new TextRun(Object.assign({
      text: decode(txt),
      font: has('code') ? { name: FONT_MONO, eastAsia: FONT_MONO } : { name: FONT, eastAsia: FONT_EA },
      size: base.size || SZ,
      bold: base.bold || has('strong') || has('tagm'),
      italics: has('em'),
      color: has('tagm') ? '7A5A12' : (has('code') ? '333333' : base.color),
      shading: has('code') ? { type: ShadingType.CLEAR, fill: 'F2F4F7' } : undefined,
    }, {})));
  };
  while ((m = re.exec(html))) {
    flush(html.slice(last, m.index));
    last = re.lastIndex;
    if (m[2] === 'br') { out.push(new TextRun({ break: 1 })); continue; }
    if (m[1]) { const k = stack.lastIndexOf(m[2]); if (k >= 0) stack.splice(k, 1); }
    else stack.push(m[2]);
  }
  flush(html.slice(last));
  return out.length ? out : [new TextRun({ text: '', size: base.size || SZ })];
}

/* ---------- 段落 ---------- */
const P = (children, opt) => new Paragraph(Object.assign({ children, spacing: { after: 100, line: 300 } }, opt || {}));

function paraFromHtml(html, opt) {
  return P(inline(html, (opt && opt.base) || {}), opt);
}

/* ---------- 箇条書き ---------- */
function listItems(inner, ordered, level) {
  const items = [];
  const re = /<li[^>]*>([\s\S]*?)<\/li>/g;
  let m;
  while ((m = re.exec(inner))) {
    items.push(new Paragraph({
      children: inline(m[1]),
      numbering: { reference: ordered ? 'numlist' : 'bullist', level: level || 0 },
      spacing: { after: 60, line: 300 },
    }));
  }
  return items;
}

/* ---------- 表 ---------- */
function parseTable(inner) {
  const rows = [];
  const trRe = /<tr[^>]*>([\s\S]*?)<\/tr>/g;
  let m;
  while ((m = trRe.exec(inner))) {
    const cells = [];
    const cRe = /<(th|td)\b([^>]*)>([\s\S]*?)<\/\1>/g;
    let c;
    while ((c = cRe.exec(m[1]))) {
      const span = /colspan="(\d+)"/.exec(c[2]);
      const w = /width:\s*(\d+)px/.exec(c[2]);
      cells.push({ head: c[1] === 'th', html: c[3], span: span ? +span[1] : 1, px: w ? +w[1] : null });
    }
    if (cells.length) rows.push(cells);
  }
  return rows;
}

function buildTable(inner) {
  const rows = parseTable(inner);
  if (!rows.length) return null;
  const nCols = rows.reduce((mx, r) => Math.max(mx, r.reduce((s, c) => s + c.span, 0)), 0);

  // 列幅：HTML の width 指定を優先し、残りを均等配分
  const px = new Array(nCols).fill(null);
  const head = rows[0];
  let k = 0;
  for (const c of head) { if (c.span === 1) px[k] = c.px; k += c.span; }
  const known = px.filter((v) => v).reduce((a, b) => a + b, 0);
  const nUnknown = px.filter((v) => !v).length;
  // 未指定列に割り当てる相対幅（既知列の平均を基準）
  const avg = known && (nCols - nUnknown) ? known / (nCols - nUnknown) : 100;
  const rel = px.map((v) => v || Math.max(avg * 1.6, 120));
  const total = rel.reduce((a, b) => a + b, 0);
  const colW = rel.map((v) => Math.round(CONTENT_W * v / total));
  colW[nCols - 1] += CONTENT_W - colW.reduce((a, b) => a + b, 0);

  const border = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  const borderHead = { style: BorderStyle.SINGLE, size: 4, color: '17405F' };

  const trs = rows.map((cells, ri) => {
    const isHead = cells.every((c) => c.head);
    const isGroup = !isHead && cells.length === 1 && cells[0].span === nCols;
    let col = 0;
    const tcs = cells.map((c) => {
      const w = colW.slice(col, col + c.span).reduce((a, b) => a + b, 0);
      col += c.span;
      const fill = isHead ? HEADSHADE : (isGroup ? 'E8EEF5' : (ri % 2 === 0 ? 'FAFBFD' : 'FFFFFF'));
      return new TableCell({
        width: { size: w, type: WidthType.DXA },
        columnSpan: c.span > 1 ? c.span : undefined,
        shading: { type: ShadingType.CLEAR, fill, color: 'auto' },
        margins: { top: 40, bottom: 40, left: 80, right: 80 },
        verticalAlign: VerticalAlign.TOP,
        borders: { top: isHead ? borderHead : border, bottom: isHead ? borderHead : border, left: isHead ? borderHead : border, right: isHead ? borderHead : border },
        children: [P(inline(c.html, { size: SZ_SMALL, bold: isHead || isGroup, color: isHead ? 'FFFFFF' : (isGroup ? ACCENT : undefined) }), { spacing: { after: 0, line: 260 } })],
      });
    });
    return new TableRow({ children: tcs, tableHeader: isHead, cantSplit: true });
  });

  return new Table({
    rows: trs,
    columnWidths: colW,
    width: { size: CONTENT_W, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
  });
}

/* ---------- 注記 / 警告ボックス ---------- */
function buildBox(inner, kind) {
  const fill = kind === 'warn' ? WARNSHADE : NOTESHADE;
  const bar = kind === 'warn' ? 'E0B95C' : '2B6CB0';
  const kids = [];
  for (const b of parseBlocks(inner)) {
    if (b.tag === 'p') kids.push(paraFromHtml(b.inner, { spacing: { after: 80, line: 290 } }));
    else if (b.tag === 'ul') kids.push(...listItems(b.inner, false));
    else if (b.tag === 'ol') kids.push(...listItems(b.inner, true));
  }
  if (!kids.length) kids.push(P([new TextRun('')]));
  const none = { style: BorderStyle.NONE, size: 0, color: 'auto' };
  return new Table({
    rows: [new TableRow({
      children: [new TableCell({
        width: { size: CONTENT_W, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill, color: 'auto' },
        margins: { top: 120, bottom: 120, left: 160, right: 160 },
        borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 18, color: bar } },
        children: kids,
      })],
    })],
    columnWidths: [CONTENT_W],
    width: { size: CONTENT_W, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
  });
}

/* ---------- 本文の組み立て ---------- */
function buildBody(file) {
  const blocks = parseBlocks(readBody(file));
  const out = [];
  let firstChapter = true;
  for (const b of blocks) {
    switch (b.tag) {
      case 'h2':
        out.push(new Paragraph({
          children: inline(b.inner, { size: 28, bold: true, color: ACCENT }),
          heading: HeadingLevel.HEADING_1,
          pageBreakBefore: !firstChapter,
          keepNext: true, keepLines: true,
          spacing: { before: 0, after: 220 },
          border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 6 } },
        }));
        firstChapter = false;
        break;
      case 'h3':
        out.push(new Paragraph({
          children: inline(b.inner, { size: 23, bold: true, color: '16202C' }),
          heading: HeadingLevel.HEADING_2,
          keepNext: true, keepLines: true,
          spacing: { before: 280, after: 140 },
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE, space: 3 } },
        }));
        break;
      case 'h4':
        out.push(new Paragraph({
          children: inline(b.inner, { size: 21, bold: true, color: ACCENT }),
          heading: HeadingLevel.HEADING_3,
          keepNext: true, keepLines: true,
          spacing: { before: 200, after: 100 },
        }));
        break;
      case 'p':
        if (/class="tag"/.test(b.open)) {
          out.push(P(inline(b.inner, { size: SZ_SMALL, color: '44556A' }), {
            alignment: AlignmentType.RIGHT, spacing: { before: 120, after: 160 },
          }));
        } else {
          out.push(paraFromHtml(b.inner));
        }
        break;
      case 'ul': out.push(...listItems(b.inner, false)); break;
      case 'ol': out.push(...listItems(b.inner, true)); break;
      case 'table': { const t = buildTable(b.inner); if (t) { out.push(t); out.push(P([new TextRun('')], { spacing: { after: 120 } })); } break; }
      case 'div': {
        const kind = /class="warn"/.test(b.open) ? 'warn' : (/class="note"/.test(b.open) ? 'note' : null);
        if (kind) { out.push(buildBox(b.inner, kind)); out.push(P([new TextRun('')], { spacing: { after: 120 } })); }
        break;
      }
    }
  }
  return out;
}

/* ---------- 表紙・改訂履歴 ---------- */
const coverLine = (t, opt) => new Paragraph(Object.assign({
  children: [new TextRun({ text: t, font: { name: FONT, eastAsia: FONT_EA }, size: SZ })],
  alignment: AlignmentType.CENTER, spacing: { after: 120 },
}, opt || {}));

function metaTable(rows) {
  const w1 = 2600, w2 = CONTENT_W - 2600;
  const border = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  return new Table({
    rows: rows.map(([k, v]) => new TableRow({
      children: [
        new TableCell({
          width: { size: w1, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill: ALTSHADE, color: 'auto' },
          margins: { top: 60, bottom: 60, left: 100, right: 100 },
          borders: { top: border, bottom: border, left: border, right: border },
          children: [P([new TextRun({ text: k, font: { name: FONT, eastAsia: FONT_EA }, size: SZ_SMALL, bold: true, color: '44556A' })], { spacing: { after: 0 } })],
        }),
        new TableCell({
          width: { size: w2, type: WidthType.DXA },
          margins: { top: 60, bottom: 60, left: 100, right: 100 },
          borders: { top: border, bottom: border, left: border, right: border },
          children: [P(inline(v, { size: SZ_SMALL }), { spacing: { after: 0 } })],
        }),
      ],
    })),
    columnWidths: [w1, w2],
    width: { size: CONTENT_W, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
  });
}

function revisionTable() {
  const cols = [1300, 1700, CONTENT_W - 1300 - 1700 - 2000, 2000];
  const border = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  const head = ['版数', '改訂日', '改訂内容', '作成者'];
  const data = [['1.0', '2026-09-19', '初版作成。Microsoft Learn（参照日 2026-09-19）に基づき全 25 章を新規作成。', '導入推進担当']];
  const mk = (txt, isHead, i) => new TableCell({
    width: { size: cols[i], type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: isHead ? HEADSHADE : 'FFFFFF', color: 'auto' },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    borders: { top: border, bottom: border, left: border, right: border },
    children: [P([new TextRun({ text: txt, font: { name: FONT, eastAsia: FONT_EA }, size: SZ_SMALL, bold: isHead, color: isHead ? 'FFFFFF' : undefined })], { spacing: { after: 0 } })],
  });
  return new Table({
    rows: [
      new TableRow({ children: head.map((t, i) => mk(t, true, i)), tableHeader: true }),
      ...data.map((r) => new TableRow({ children: r.map((t, i) => mk(t, false, i)) })),
    ],
    columnWidths: cols,
    width: { size: CONTENT_W, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
  });
}

/* ---------- ドキュメント生成 ---------- */
const SRC = path.join(__dirname, '..', '01_technical_spec.html');
const OUT = path.join(__dirname, '..', 'Microsoft_Intune_技術仕様書_INT-SPEC-2026-01.docx');

const numbering = {
  config: [
    {
      reference: 'bullist',
      levels: [
        { level: 0, format: LevelFormat.BULLET, text: '●', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 400, hanging: 200 } }, run: { size: SZ } } },
        { level: 1, format: LevelFormat.BULLET, text: '○', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 800, hanging: 200 } }, run: { size: SZ } } },
      ],
    },
    {
      reference: 'numlist',
      levels: [
        { level: 0, format: LevelFormat.DECIMAL, text: '(%1)', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 460, hanging: 320 } }, run: { size: SZ } } },
        { level: 1, format: LevelFormat.DECIMAL, text: '%2)', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 900, hanging: 320 } }, run: { size: SZ } } },
      ],
    },
  ],
};

const headerBar = new Header({
  children: [new Paragraph({
    children: [
      new TextRun({ text: 'Microsoft Intune 技術仕様書', font: { name: FONT, eastAsia: FONT_EA }, size: 16, color: '44556A' }),
      new TextRun({ text: '\t\tINT-SPEC-2026-01  v1.0', font: { name: FONT, eastAsia: FONT_EA }, size: 16, color: '44556A' }),
    ],
    tabStops: [{ type: 'right', position: CONTENT_W }],
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE, space: 4 } },
    spacing: { after: 100 },
  })],
});

const footerBar = new Footer({
  children: [new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ children: ['- ', PageNumber.CURRENT, ' / ', PageNumber.TOTAL_PAGES, ' -'], font: { name: FONT, eastAsia: FONT_EA }, size: 16, color: '44556A' })],
  })],
});

const doc = new Document({
  creator: '導入推進担当',
  title: 'Microsoft Intune 技術仕様書',
  description: 'INT-SPEC-2026-01 v1.0',
  features: { updateFields: true },
  numbering,
  styles: {
    default: {
      document: { run: { font: { name: FONT, eastAsia: FONT_EA }, size: SZ, color: '16202C' }, paragraph: { spacing: { line: 300, after: 100 } } },
      heading1: { run: { font: { name: FONT, eastAsia: FONT_EA }, size: 28, bold: true, color: ACCENT } },
      heading2: { run: { font: { name: FONT, eastAsia: FONT_EA }, size: 23, bold: true, color: '16202C' } },
      heading3: { run: { font: { name: FONT, eastAsia: FONT_EA }, size: 21, bold: true, color: ACCENT } },
    },
  },
  sections: [
    /* ===== 表紙 ===== */
    {
      properties: { page: { size: { width: PAGE_W, height: 16838 }, margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN } } },
      children: [
        P([new TextRun('')], { spacing: { after: 1400 } }),
        new Paragraph({
          alignment: AlignmentType.CENTER, spacing: { after: 80 },
          children: [new TextRun({ text: 'INT-SPEC-2026-01', font: { name: FONT, eastAsia: FONT_EA }, size: 20, color: ACCENT, bold: true, characterSpacing: 40 })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER, spacing: { after: 100 },
          children: [new TextRun({ text: 'Microsoft Intune', font: { name: FONT, eastAsia: FONT_EA }, size: 44, bold: true, color: '16202C' })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER, spacing: { after: 900 },
          border: { bottom: { style: BorderStyle.SINGLE, size: 16, color: ACCENT, space: 10 } },
          children: [new TextRun({ text: '技術仕様書', font: { name: FONT, eastAsia: FONT_EA }, size: 40, bold: true, color: '16202C' })],
        }),
        metaTable([
          ['文書番号', 'INT-SPEC-2026-01'],
          ['版数', 'v1.0'],
          ['作成日', '2026-09-19'],
          ['文書種別', '技術仕様書（第I編）'],
          ['対応文書', '第II編 パラメータシート（INT-PARAM-2026-01）／別冊 出典一覧表（INT-SRC-2026-01）'],
          ['対象製品', 'Microsoft Intune（Plan 1 / Plan 2 / Intune Suite）'],
          ['対象範囲', 'Windows・iOS/iPadOS・macOS・Android・Linux・ChromeOS・tvOS・visionOS の登録と構成、コンプライアンス、アプリ管理、アプリ保護ポリシー、Windows Update、エンドポイントセキュリティ、RBAC、ネットワーク要件、Configuration Manager 共同管理'],
          ['出典方針', 'Microsoft 公式ドキュメント（Microsoft Learn）43 件のみ。参照日はすべて 2026-09-19。'],
          ['作成者', '導入推進担当'],
        ]),
        P([new TextRun('')], { spacing: { after: 700 } }),
        coverLine('本書に記載した数値は Microsoft 公式ドキュメントの記載に基づく。', { alignment: AlignmentType.LEFT }),
        coverLine('公式の記載を確認できなかった値は【未確認】、公式内で記載が一致しない値は【記載不一致】として明示している。', { alignment: AlignmentType.LEFT }),
        coverLine('数値は変更されうるため、適用前に別冊 出典一覧表の URL で最新の記載を確認すること。', { alignment: AlignmentType.LEFT }),
      ],
    },
    /* ===== 改訂履歴・目次・本文 ===== */
    {
      properties: {
        page: { size: { width: PAGE_W, height: 16838 }, margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN }, pageNumbers: { start: 1 } },
      },
      headers: { default: headerBar },
      footers: { default: footerBar },
      children: [
        new Paragraph({
          children: [new TextRun({ text: '改訂履歴', font: { name: FONT, eastAsia: FONT_EA }, size: 26, bold: true, color: ACCENT })],
          spacing: { after: 160 },
          border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 6 } },
        }),
        revisionTable(),
        P([new PageBreak()]),
        new Paragraph({
          children: [new TextRun({ text: '目次', font: { name: FONT, eastAsia: FONT_EA }, size: 26, bold: true, color: ACCENT })],
          spacing: { after: 160 },
          border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 6 } },
        }),
        P([new TextRun({ text: '※ 目次はフィールドで構成している。ページ番号を反映するには Word で本文を選択し [F9] キーで更新すること。', size: SZ_SMALL, color: '44556A', font: { name: FONT, eastAsia: FONT_EA } })], { spacing: { after: 160 } }),
        new TableOfContents('目次', { hyperlink: true, headingStyleRange: '1-2' }),
        P([new PageBreak()]),
        ...buildBody(SRC),
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(OUT, buf);
  console.log('written:', OUT, (buf.length / 1024).toFixed(0) + ' KB');
});
