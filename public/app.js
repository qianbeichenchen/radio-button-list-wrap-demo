'use strict';

const spread = new GC.Spread.Sheets.Workbook(document.getElementById('ss'), { sheetCount: 1 });
const sheet = spread.getActiveSheet();
const cellTypes = GC.Spread.Sheets.CellTypes;
const measureContext = document.createElement('canvas').getContext('2d');
const padding = 8, iconSize = 16, iconGap = 6, columnGap = 12, rowGap = 8;

function wrapText(ctx, text, width) {
  const lines = [];
  for (const paragraph of String(text).split(/\r?\n/)) {
    let line = '';
    for (const character of paragraph) {
      if (line && ctx.measureText(line + character).width > width) {
        lines.push(line);
        line = '';
      }
      line += character;
    }
    lines.push(line);
  }
  return lines;
}

class WrappedRadioList extends cellTypes.RadioButtonList {
  constructor(texts, columns) {
    super();
    this.items(texts.map((text, index) => ({ text, value: index + 1 })));
    this.direction(cellTypes.Direction.horizontal);
    this.isFlowLayout(true);
    this.maxColumnCount(columns);
    this.boxSize(iconSize);
    this.textAlign(cellTypes.TextAlign.right);
    this.itemSpacing({ horizontal: columnGap, vertical: rowGap });
  }

  // 测量、绘制与点击共用布局；坐标均相对于单元格，且不含缩放。
  layout(context) {
    const { sheet, row, col } = context;
    const width = sheet.getColumnWidth(col);
    const font = sheet.getActualStyle(row, col).font || '14px "Microsoft YaHei"';
    measureContext.font = font;
    const fontSize = Number(/([\d.]+)(px|pt)/.exec(font)?.[1] || 14);
    const lineHeight = Math.ceil(fontSize * (font.includes('pt') ? 4 / 3 : 1) * 1.4);
    const columns = Math.min(this.maxColumnCount(), this.items().length);
    const slotWidth = (width - 2 * padding - (columns - 1) * columnGap) / columns;
    const textWidth = Math.max(1, slotWidth - iconSize - iconGap);
    const rowHeights = [];
    const items = this.items().map((entry, index) => {
      const lines = wrapText(measureContext, entry.text, textWidth);
      const height = Math.max(iconSize, lines.length * lineHeight);
      const gridRow = Math.floor(index / columns);
      rowHeights[gridRow] = Math.max(rowHeights[gridRow] || 0, height);
      return { ...entry, lines, gridRow, x: padding + (index % columns) * (slotWidth + columnGap), height };
    });
    let height = padding;
    const rowTops = rowHeights.map(rowHeight => {
      const top = height;
      height += rowHeight + rowGap;
      return top;
    });
    items.forEach(item => { item.y = rowTops[item.gridRow]; });
    return { width, font, lineHeight, slotWidth, textWidth, rowHeights, items, height: height - rowGap + padding };
  }

  getAutoFitHeight(value, text, style, zoomFactor, context) {
    const layout = this.layout(context);
    this.lastMeasure = layout;
    return layout.height;
  }

  // 19.2.3 内部绘制入口；覆盖它，避免同时绘制原生不换行的选项。
  paintValue(ctx, value, x, y, width, height, style, context) {
    const layout = this.layout(context);
    const zoom = context.sheet.zoom();
    ctx.save();
    ctx.beginPath();
    ctx.rect(x, y, width, height);
    ctx.clip();
    ctx.translate(x, y);
    ctx.scale(zoom, zoom);
    ctx.font = layout.font;
    ctx.textAlign = 'left';
    ctx.textBaseline = 'top';
    ctx.fillStyle = ctx.strokeStyle = style.foreColor || '#222';
    ctx.lineWidth = 1;
    for (const item of layout.items) {
      const cx = item.x + iconSize / 2, cy = item.y + layout.lineHeight / 2;
      ctx.beginPath();
      ctx.arc(cx, cy, iconSize / 2, 0, 2 * Math.PI);
      ctx.stroke();
      if (value === item.value) {
        ctx.beginPath();
        ctx.arc(cx, cy, iconSize / 4, 0, 2 * Math.PI);
        ctx.fill();
      }
      item.lines.forEach((line, index) => {
        ctx.fillText(line, item.x + iconSize + iconGap, item.y + index * layout.lineHeight);
      });
    }
    ctx.restore();
    this.lastPaint = { width: layout.width, height: layout.height, rowHeights: layout.rowHeights };
  }

  getHitInfo(x, y, style, rect, context) {
    const layout = this.layout(context);
    const zoom = context.sheet.zoom();
    const px = (x - rect.x) / zoom, py = (y - rect.y) / zoom;
    const item = layout.items.find(item =>
      px >= item.x && px < item.x + layout.slotWidth && py >= item.y && py < item.y + item.height
    );
    return { ...context, x, y, cellRect: rect, cellStyle: style, item, isReservedLocation: !!item };
  }

  processMouseDown(hit) {
    this.pressedValue = hit?.item?.value;
    return !!hit?.item;
  }

  processMouseLeave() {
    this.pressedValue = undefined;
  }

  processMouseUp(hit) {
    const pressed = this.pressedValue;
    this.pressedValue = undefined;
    if (!hit?.item || hit.item.value !== pressed) return false;
    return hit.sheet.parent.commandManager().execute({
      cmd: 'editCell', sheetName: hit.sheet.name(), row: hit.row, col: hit.col,
      newValue: hit.item.value, autoFormat: false
    });
  }
}

const examples = [
  {
    width: 300, columns: 2, title: 'A：6 个选项 / 内部两列',
    texts: [
      '连接适当类型的电缆或导管的一组接线导管入口、预留的接线空间以及相关连接部件。',
      '是否需要预留检修空间及后续维护通道。',
      '这是一项长度中等的选项，用来验证多列中不同文字长度的排版。',
      '采用标准安装方式。',
      '根据现场条件调整安装位置，并确认与相邻设备保持必要的安全距离。',
      '其他'
    ]
  },
  {
    width: 230, columns: 1, title: 'B：4 个选项 / 内部单列',
    texts: [
      '检查设备外壳及电缆接头是否完整，确认安装位置符合现场使用要求。',
      '供电线路需要独立保护，并在调试之前完成绝缘检查和接地连续性检查。',
      '维护人员能够安全到达检查位置，且通道不会被其他设备遮挡。',
      '安装完成后记录测试结果。\n如有异常，应处理后重新验证。'
    ]
  },
  {
    width: 360, columns: 3, title: 'C：7 个选项 / 内部三列',
    texts: [
      '选择适合现场环境的防护等级，确认密封件安装到位。',
      '先检查固定支架的承载能力，再按照设计要求完成安装和紧固。',
      '布线应避开高温区域以及可能产生机械损伤的位置。',
      '保留设备铭牌及标识的可见性，便于后续巡检。',
      '对操作人员说明启动、停止以及异常处理步骤。',
      '验收时逐项核对记录。\n确认无误后交付。',
      '其他情况需要补充说明，并由现场负责人确认处理方案和后续检查安排。'
    ]
  }
];

sheet.name('A-C 长选项换行');
sheet.options.allowCellOverflow = false;
sheet.setRowHeight(0, 30);
examples.forEach((example, col) => {
  sheet.setColumnWidth(col, example.width);
  sheet.setValue(0, col, example.title);
  sheet.setValue(1, col, 1);
  sheet.getCell(1, col).font('14px "Microsoft YaHei"').wordWrap(true)
    .cellType(new WrappedRadioList(example.texts, example.columns));
});

function fitRow() {
  sheet.autoFitRow(1);
  const rowHeight = sheet.getRowHeight(1);
  console.table(examples.map((example, col) => {
    const list = sheet.getCell(1, col).cellType();
    const layout = list.lastMeasure;
    return {
      cell: String.fromCharCode(65 + col) + '2', columnWidth: layout.width,
      optionColumns: example.columns, textWidth: layout.textWidth,
      requiredHeight: layout.height, rowHeight,
      fits: rowHeight >= layout.height,
      paintMatchesMeasure: list.lastPaint?.height === layout.height,
      rowHeights: layout.rowHeights.join(', ')
    };
  }));
}
fitRow();
document.getElementById('refit').addEventListener('click', fitRow);
window.spread = spread;
window.sheet = sheet;
