const PDFDocument = require('pdfkit');
const QRCode = require('qrcode');
const path = require('path');
const fs = require('fs');

const regularFontPath = path.join(__dirname, '..', 'fonts', 'regular.ttf');
const boldFontPath = path.join(__dirname, '..', 'fonts', 'bold.ttf');

function money(value) {
  return new Intl.NumberFormat('ru-RU', { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(value) + ' ₽';
}

function drawTableHeader(doc, y, cols) {
  const x = 40;
  const widths = [30, 250, 55, 85, 95];
  const headers = ['№', 'Наименование', 'Кол-во', 'Цена', 'Сумма'];
  doc.save().fillColor('#eeeeee').rect(x, y, widths.reduce((a, b) => a + b, 0), 25).fill().restore();
  let cx = x;
  headers.forEach((header, i) => {
    doc.font('Bold').fontSize(9).fillColor('#111111')
      .text(header, cx + 4, y + 7, { width: widths[i] - 8, align: i >= 2 ? 'right' : 'left', lineBreak: false });
    cx += widths[i];
  });
  doc.moveTo(x, y + 25).lineTo(x + widths.reduce((a, b) => a + b, 0), y + 25).strokeColor('#777777').stroke();
  return { widths, x, nextY: y + 25 };
}

async function streamOrderPdf(order, verifyUrl, res) {
  if (!fs.existsSync(regularFontPath) || !fs.existsSync(boldFontPath)) {
    throw new Error('Не найдены шрифты. Поместите кириллические TTF-файлы в fonts/regular.ttf и fonts/bold.ttf.');
  }

  const qrBuffer = await QRCode.toBuffer(verifyUrl, { width: 110, margin: 1 });
  const doc = new PDFDocument({ size: 'A4', margin: 40, bufferPages: true, autoFirstPage: true });
  doc.registerFont('Regular', regularFontPath);
  doc.registerFont('Bold', boldFontPath);
  doc.pipe(res);

  const pageWidth = doc.page.width;
  doc.font('Bold').fontSize(19).fillColor('#111111')
    .text(`Счёт ${order.number}`, 40, 42, { width: 340 });
  doc.image(qrBuffer, pageWidth - 145, 35, { width: 85, height: 85 });
  doc.font('Regular').fontSize(8).fillColor('#555555')
    .text('Проверить заказ', pageWidth - 150, 122, { width: 95, align: 'center' });

  doc.font('Regular').fontSize(10).fillColor('#222222');
  doc.text(`Дата: ${order.date}`, 40, 82);
  doc.text(`Клиент: ${order.customer.name}`, 40, 99);
  doc.text(`Email: ${order.customer.email}`, 40, 116);
  doc.text(`Статус: ${order.status}`, 40, 133);

  const widths = [30, 250, 55, 85, 95];
  const tableWidth = widths.reduce((a, b) => a + b, 0);
  let y = 165;
  let header = drawTableHeader(doc, y, widths);
  y = header.nextY;

  let total = 0;
  order.items.forEach((item, index) => {
    const lineTotal = Number(item.qty) * Number(item.price);
    total += lineTotal;
    doc.font('Regular').fontSize(9);
    const titleHeight = doc.heightOfString(String(item.title), { width: widths[1] - 10 });
    const rowHeight = Math.max(titleHeight + 10, 24);
    const bottomLimit = doc.page.height - doc.page.margins.bottom - 42;

    if (y + rowHeight > bottomLimit) {
      doc.addPage();
      y = doc.page.margins.top;
      header = drawTableHeader(doc, y, widths);
      y = header.nextY;
    }

    if (index % 2 === 1) {
      doc.save().fillColor('#f7f7f7').rect(40, y, tableWidth, rowHeight).fill().restore();
    }
    const values = [
      String(index + 1),
      String(item.title),
      String(item.qty),
      money(Number(item.price)),
      money(lineTotal)
    ];
    let x = 40;
    values.forEach((value, col) => {
      doc.font('Regular').fontSize(9).fillColor('#222222')
        .text(value, x + 4, y + 5, {
          width: widths[col] - 8,
          align: col >= 2 ? 'right' : 'left'
        });
      x += widths[col];
    });
    doc.moveTo(40, y + rowHeight).lineTo(40 + tableWidth, y + rowHeight)
      .strokeColor('#dddddd').lineWidth(0.5).stroke();
    y += rowHeight;
  });

  const totalBlockHeight = 42;
  const bottomLimit = doc.page.height - doc.page.margins.bottom - 42;
  if (y + totalBlockHeight > bottomLimit) {
    doc.addPage();
    y = doc.page.margins.top;
  }
  doc.font('Bold').fontSize(15).fillColor('#111111')
    .text(`ИТОГО: ${money(total)}`, 40, y + 14, { width: tableWidth, align: 'right' });

  const range = doc.bufferedPageRange();
  for (let i = range.start; i < range.start + range.count; i++) {
    doc.switchToPage(i);
    doc.font('Regular').fontSize(9).fillColor('#666666').text(
      `Страница ${i + 1} из ${range.count}`,
      40,
      doc.page.height - 30,
      { align: 'center', width: doc.page.width - 80, lineBreak: false }
    );
  }
  doc.end();
}

module.exports = { streamOrderPdf };
