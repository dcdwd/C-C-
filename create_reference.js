const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, AlignmentType,
  HeadingLevel, BorderStyle, Table, TableRow, TableCell,
  WidthType, ShadingType, VerticalAlign
} = require('docx');

const output = 'C:\\Users\\Huawei\\Documents\\Справка в свободной форме — Симаков Никита Андреевич.docx';
const border = { style: BorderStyle.SINGLE, size: 1, color: 'B7C3D0' };
const borders = { top: border, bottom: border, left: border, right: border };
const cell = (text, bold = false, fill = undefined) => new TableCell({
  borders,
  width: { size: 4680, type: WidthType.DXA },
  verticalAlign: VerticalAlign.CENTER,
  ...(fill ? { shading: { fill, type: ShadingType.CLEAR } } : {}),
  children: [new Paragraph({
    spacing: { before: 80, after: 80 },
    children: [new TextRun({ text, bold, font: 'Arial', size: 22 })]
  })]
});

const doc = new Document({
  styles: {
    default: { document: { run: { font: 'Arial', size: 24 } } },
    paragraphStyles: [
      { id: 'Title', name: 'Title', basedOn: 'Normal', run: { font: 'Arial', size: 30, bold: true, color: '1F2937' }, paragraph: { alignment: AlignmentType.CENTER, spacing: { after: 240 } } },
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: 'Arial', size: 26, bold: true, color: '1F2937' }, paragraph: { spacing: { before: 200, after: 120 }, outlineLevel: 0 } }
    ]
  },
  sections: [{
    properties: { page: { margin: { top: 1200, right: 1440, bottom: 1200, left: 1440 } } },
    children: [
      new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun('СПРАВКА')] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 280 }, children: [new TextRun({ text: 'в свободной форме', italics: true, font: 'Arial', size: 22, color: '5B6573' })] }),
      new Paragraph({ spacing: { after: 180 }, children: [new TextRun({ text: 'ИП Симаков Никита Андреевич сообщает:', font: 'Arial', size: 24 })] }),
      new Table({
        columnWidths: [4680, 4680],
        rows: [
          new TableRow({ tableHeader: true, children: [cell('Показатель', true, 'E8EEF5'), cell('Сведения', true, 'E8EEF5')] }),
          new TableRow({ children: [cell('Статус'), cell('Индивидуальный предприниматель')] }),
          new TableRow({ children: [cell('Количество работников'), cell('1 человек — сам индивидуальный предприниматель')] }),
          new TableRow({ children: [cell('Система налогообложения'), cell('Налог на профессиональный доход (НПД)')] }),
          new TableRow({ children: [cell('Производственные мощности'), cell('Имеются несколько 3D-принтеров и 3D-сканер')] }),
          new TableRow({ children: [cell('Официальный сайт'), cell('Отсутствует')] })
        ]
      }),
      new Paragraph({ spacing: { before: 280, after: 160 }, children: [new TextRun({ text: 'ИП зарегистрирован недавно. Настоящая справка выдана для предоставления по месту требования.', font: 'Arial', size: 24 })] }),
      new Paragraph({ spacing: { before: 360, after: 120 }, children: [new TextRun('Дата: «____» ____________ 20___ г.')] }),
      new Paragraph({ spacing: { before: 180, after: 80 }, children: [new TextRun('Индивидуальный предприниматель')] }),
      new Paragraph({ spacing: { before: 160, after: 80 }, children: [new TextRun('_____________________ / Симаков Н.А. /')] })
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(output, buffer);
  console.log(output);
});
