const ExcelJS = require('exceljs');

const STATUS_LABELS = {
  new: 'Новый',
  paid: 'Оплачен',
  cancelled: 'Отменён'
};

function styleHeaderRow(row) {
  row.height = 24;
  row.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF1F2937' }
    };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
  });
}

function applyThinBorders(sheet) {
  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    right: { style: 'thin', color: { argb: 'FFD1D5DB' } }
  };

  sheet.eachRow((row) => {
    row.eachCell({ includeEmpty: false }, (cell) => {
      cell.border = thinBorder;
    });
  });
}

function autoFitColumns(sheet, maxWidth = 50) {
  sheet.columns.forEach((column) => {
    let maxLength = column.header ? String(column.header).length : 10;

    column.eachCell({ includeEmpty: false }, (cell) => {
      // Пропускаем итоговую строку при подсчёте, если там формула без result
      const val = cell.value;
      if (val && typeof val === 'object' && val.formula) {
        maxLength = Math.max(maxLength, 16);
      } else if (val !== null && val !== undefined) {
        maxLength = Math.max(maxLength, String(val).length);
      }
    });

    column.width = Math.min(Math.max(maxLength + 4, 12), maxWidth);
  });
}

async function streamOrdersExcel(orders, res) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Node Docs Generator';
  workbook.created = new Date();

  // ================= ЛИСТ 1: Сводка по заказам =================
  const summarySheet = workbook.addWorksheet('Сводка по заказам', {
    views: [{ state: 'frozen', ySplit: 1 }]
  });

  summarySheet.columns = [
    { header: 'Номер заказа', key: 'number' },
    { header: 'Дата', key: 'date' },
    { header: 'Клиент', key: 'customer' },
    { header: 'Статус', key: 'status' },
    { header: 'Позиций', key: 'itemsCount' },
    { header: 'Итоговая сумма', key: 'totalAmount' }
  ];

  styleHeaderRow(summarySheet.getRow(1));

  orders.forEach((order) => {
    const orderTotal = order.items.reduce(
      (acc, item) => acc + Number(item.qty) * Number(item.price),
      0
    );

    summarySheet.addRow({
      number: order.number,
      date: order.date,
      customer: order.customer.name,
      status: STATUS_LABELS[order.status] || order.status,
      itemsCount: Number(order.items.length),
      totalAmount: Number(orderTotal)
    });
  });

  const lastSummaryDataRow = orders.length + 1;
  const summaryTotalRowIdx = lastSummaryDataRow + 1;

  const summaryTotalRow = summarySheet.getRow(summaryTotalRowIdx);
  summaryTotalRow.getCell(1).value = 'Итого';
  summaryTotalRow.getCell(2).value = { formula: `COUNTA(A2:A${lastSummaryDataRow})` };
  summaryTotalRow.getCell(5).value = { formula: `SUM(E2:E${lastSummaryDataRow})` };
  summaryTotalRow.getCell(6).value = { formula: `SUM(F2:F${lastSummaryDataRow})` };

  summaryTotalRow.font = { bold: true };
  summaryTotalRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFF3F4F6' }
  };

  summarySheet.getColumn('totalAmount').numFmt = '#,##0.00 "₽"';
  summarySheet.autoFilter = 'A1:F1';
  applyThinBorders(summarySheet);
  autoFitColumns(summarySheet);

  // ================= ЛИСТ 2: Детализация позиций =================
  const detailsSheet = workbook.addWorksheet('Детализация позиций', {
    views: [{ state: 'frozen', ySplit: 1 }]
  });

  detailsSheet.columns = [
    { header: 'Номер заказа', key: 'number' },
    { header: 'Клиент', key: 'customer' },
    { header: 'Наименование позиции', key: 'title' },
    { header: 'Кол-во', key: 'qty' },
    { header: 'Цена', key: 'price' },
    { header: 'Сумма', key: 'sum' }
  ];

  styleHeaderRow(detailsSheet.getRow(1));

  let currentDetailRow = 2;
  orders.forEach((order) => {
    order.items.forEach((item) => {
      detailsSheet.addRow({
        number: order.number,
        customer: order.customer.name,
        title: item.title,
        qty: Number(item.qty),
        price: Number(item.price),
        sum: { formula: `D${currentDetailRow}*E${currentDetailRow}` }
      });
      currentDetailRow++;
    });
  });

  const lastDetailDataRow = currentDetailRow - 1;
  const detailTotalRow = detailsSheet.getRow(currentDetailRow);
  detailTotalRow.getCell(1).value = 'Итого';
  detailTotalRow.getCell(4).value = { formula: `SUM(D2:D${lastDetailDataRow})` };
  detailTotalRow.getCell(6).value = { formula: `SUM(F2:F${lastDetailDataRow})` };

  detailTotalRow.font = { bold: true };
  detailTotalRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFF3F4F6' }
  };

  detailsSheet.getColumn('price').numFmt = '#,##0.00 "₽"';
  detailsSheet.getColumn('sum').numFmt = '#,##0.00 "₽"';
  detailsSheet.autoFilter = 'A1:F1';
  applyThinBorders(detailsSheet);
  autoFitColumns(detailsSheet);

  await workbook.xlsx.write(res);
  res.end();
}

module.exports = { streamOrdersExcel };
