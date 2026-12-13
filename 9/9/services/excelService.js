const ExcelJS = require('exceljs');

function orderTotal(order) {
  return order.items.reduce((sum, item) => sum + Number(item.qty) * Number(item.price), 0);
}

function autoFitColumns(sheet) {
  sheet.columns.forEach(column => {
    let maxLength = String(column.header || '').length;
    column.eachCell({ includeEmpty: false }, cell => {
      const value = cell.value;
      const text = value && typeof value === 'object' && value.formula
        ? value.formula
        : String(value ?? '');
      maxLength = Math.max(maxLength, text.length);
    });
    column.width = Math.min(Math.max(maxLength + 2, 12), 50);
  });
}

function styleSheet(sheet) {
  sheet.views = [{ state: 'frozen', ySplit: 1 }];
  sheet.autoFilter = { from: 'A1', to: `${sheet.getColumn(sheet.columnCount).letter}1` };
  const header = sheet.getRow(1);
  header.height = 24;
  header.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  header.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF263746' } };
  header.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };

  sheet.eachRow({ includeEmpty: false }, row => {
    row.eachCell({ includeEmpty: true }, cell => {
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFD0D7DE' } },
        left: { style: 'thin', color: { argb: 'FFD0D7DE' } },
        bottom: { style: 'thin', color: { argb: 'FFD0D7DE' } },
        right: { style: 'thin', color: { argb: 'FFD0D7DE' } }
      };
      if (row.number > 1) cell.alignment = { vertical: 'middle', wrapText: true };
    });
  });
}

async function streamOrdersExcel(orders, res) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Node Docs Generator';
  workbook.created = new Date();

  const summary = workbook.addWorksheet('Сводка по заказам', { views: [{ state: 'frozen', ySplit: 1 }] });
  summary.columns = [
    { header: 'Номер', key: 'number' },
    { header: 'Дата', key: 'date' },
    { header: 'Клиент', key: 'customer' },
    { header: 'Статус', key: 'status' },
    { header: 'Позиций', key: 'count' },
    { header: 'Итоговая сумма', key: 'total' }
  ];

  orders.forEach(order => {
    const row = summary.addRow({
      number: order.number,
      date: order.date,
      customer: `${order.customer.name} (${order.customer.email})`,
      status: order.status,
      count: order.items.length,
      total: { formula: `SUM('Детализация позиций'!F${2 + detailRowCount(orders.slice(0, orders.indexOf(order))) }:F${1 + detailRowCount(orders.slice(0, orders.indexOf(order) + 1))})` }
    });
    row.getCell(6).numFmt = '#,##0.00 "₽"';
  });

  const summaryTotalRow = summary.addRow({
    number: 'Итого',
    count: { formula: `COUNTA(A2:A${orders.length + 1})` },
    total: { formula: `SUM(F2:F${orders.length + 1})` }
  });
  summaryTotalRow.font = { bold: true };
  summaryTotalRow.getCell(6).numFmt = '#,##0.00 "₽"';

  const details = workbook.addWorksheet('Детализация позиций', { views: [{ state: 'frozen', ySplit: 1 }] });
  details.columns = [
    { header: '№ заказа', key: 'number' },
    { header: 'Дата', key: 'date' },
    { header: 'Клиент', key: 'customer' },
    { header: 'Наименование', key: 'title' },
    { header: 'Кол-во', key: 'qty' },
    { header: 'Цена', key: 'price' },
    { header: 'Сумма', key: 'total' }
  ];

  let rowIndex = 2;
  orders.forEach(order => {
    order.items.forEach(item => {
      const row = details.addRow({
        number: order.number,
        date: order.date,
        customer: order.customer.name,
        title: item.title,
        qty: Number(item.qty),
        price: Number(item.price),
        total: { formula: `E${rowIndex}*F${rowIndex}` }
      });
      row.getCell(6).numFmt = '#,##0.00 "₽"';
      row.getCell(7).numFmt = '#,##0.00 "₽"';
      rowIndex++;
    });
  });
  const detailTotalRow = details.addRow({
    title: 'Итого',
    total: { formula: `SUM(G2:G${rowIndex - 1})` }
  });
  detailTotalRow.font = { bold: true };
  detailTotalRow.getCell(7).numFmt = '#,##0.00 "₽"';

  summary.getColumn(6).numFmt = '#,##0.00 "₽"';
  details.getColumn(6).numFmt = '#,##0.00 "₽"';
  details.getColumn(7).numFmt = '#,##0.00 "₽"';
  styleSheet(summary);
  styleSheet(details);
  autoFitColumns(summary);
  autoFitColumns(details);

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', 'attachment; filename="orders-report.xlsx"');
  await workbook.xlsx.write(res);
  res.end();
}

function detailRowCount(orders) {
  return orders.reduce((count, order) => count + order.items.length, 0);
}

module.exports = { streamOrdersExcel, autoFitColumns };
