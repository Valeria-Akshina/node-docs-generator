const path = require('path');
const PDFDocument = require('pdfkit');
const QRCode = require('qrcode');

const regularFontPath = path.join(__dirname, '..', 'fonts', 'regular.ttf');
const boldFontPath = path.join(__dirname, '..', 'fonts', 'bold.ttf');

const STATUS_LABELS = {
  new: 'Новый',
  paid: 'Оплачен',
  cancelled: 'Отменён'
};

function formatMoney(value) {
  return Number(value).toLocaleString('ru-RU', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }) + ' ₽';
}

async function streamOrderPdf(order, verifyUrl, res) {
  const qrBuffer = await QRCode.toBuffer(verifyUrl, {
    width: 110,
    margin: 1
  });

  const doc = new PDFDocument({
    size: 'A4',
    margin: 40,
    bufferPages: true
  });

  doc.pipe(res);

  doc.registerFont('Regular', regularFontPath);
  doc.registerFont('Bold', boldFontPath);

  const leftMargin = doc.page.margins.left;
  const rightMargin = doc.page.margins.right;
  const pageWidth = doc.page.width - leftMargin - rightMargin; // 515.28 pt
  const bottomLimit = doc.page.height - doc.page.margins.bottom - 25;

  // 1. Шапка документа и QR-код в правом верхнем углу
  const headerTopY = 40;
  doc.image(qrBuffer, doc.page.width - rightMargin - 95, headerTopY, { width: 95 });
  doc
    .font('Regular')
    .fontSize(8)
    .fillColor('#555555')
    .text('Проверить заказ', doc.page.width - rightMargin - 95, headerTopY + 98, {
      width: 95,
      align: 'center'
    });

  doc.fillColor('#111111').font('Bold').fontSize(18).text(`Счёт-накладная ${order.number}`, leftMargin, headerTopY);

  doc.font('Regular').fontSize(10).fillColor('#333333');
  doc.text(`Дата оформления: ${order.date}`, leftMargin, headerTopY + 28);
  doc.text(`Клиент: ${order.customer.name}`, leftMargin, headerTopY + 44);
  doc.text(`Email: ${order.customer.email}`, leftMargin, headerTopY + 60);

  doc.font('Bold').text(`Статус заказа: ${STATUS_LABELS[order.status] || order.status}`, leftMargin, headerTopY + 78);

  // Координаты колонок таблицы (суммарно ~515 pt)
  const cols = [
    { key: 'num', label: '№', x: leftMargin, width: 30, align: 'center' },
    { key: 'title', label: 'Наименование', x: leftMargin + 30, width: 255, align: 'left' },
    { key: 'qty', label: 'Кол-во', x: leftMargin + 285, width: 50, align: 'right' },
    { key: 'price', label: 'Цена', x: leftMargin + 335, width: 85, align: 'right' },
    { key: 'sum', label: 'Сумма', x: leftMargin + 420, width: 95, align: 'right' }
  ];

  // Функция отрисовки шапки таблицы
  function drawTableHeader(yPos) {
    const headerHeight = 24;
    doc.save();
    doc.rect(leftMargin, yPos, pageWidth, headerHeight).fill('#1F2937');
    doc.fillColor('#FFFFFF').font('Bold').fontSize(9.5);

    cols.forEach((col) => {
      doc.text(col.label, col.x + 4, yPos + 7, {
        width: col.width - 8,
        align: col.align
      });
    });

    doc.restore();
    return yPos + headerHeight;
  }

  let currentY = drawTableHeader(headerTopY + 120);
  let grandTotal = 0;

  // 2. Динамическая отрисовка строк таблицы
  order.items.forEach((item, index) => {
    const qty = Number(item.qty);
    const price = Number(item.price);
    const rowSum = qty * price;
    grandTotal += rowSum;

    doc.font('Regular').fontSize(9.5);
    const titleWidth = cols[1].width - 8;
    const textHeight = doc.heightOfString(item.title, { width: titleWidth });
    const rowHeight = Math.max(textHeight + 12, 24);

    // 3. Проверка выхода за нижнюю границу и перенос на новую страницу
    if (currentY + rowHeight > bottomLimit) {
      doc.addPage();
      currentY = drawTableHeader(doc.page.margins.top);
    }

    // Чередование фона (зебра) и нижняя граница строки
    if (index % 2 === 1) {
      doc.save();
      doc.rect(leftMargin, currentY, pageWidth, rowHeight).fill('#F9FAFB');
      doc.restore();
    }

    doc.save();
    doc
      .strokeColor('#E5E7EB')
      .lineWidth(0.5)
      .moveTo(leftMargin, currentY + rowHeight)
      .lineTo(leftMargin + pageWidth, currentY + rowHeight)
      .stroke();
    doc.restore();

    doc.fillColor('#111111').font('Regular').fontSize(9.5);
    const textOffsetY = currentY + 6;

    doc.text(String(index + 1), cols[0].x + 4, textOffsetY, {
      width: cols[0].width - 8,
      align: cols[0].align
    });
    doc.text(item.title, cols[1].x + 4, textOffsetY, {
      width: titleWidth,
      align: cols[1].align
    });
    doc.text(String(qty), cols[2].x + 4, textOffsetY, {
      width: cols[2].width - 8,
      align: cols[2].align
    });
    doc.text(formatMoney(price), cols[3].x + 4, textOffsetY, {
      width: cols[3].width - 8,
      align: cols[3].align
    });
    doc.text(formatMoney(rowSum), cols[4].x + 4, textOffsetY, {
      width: cols[4].width - 8,
      align: cols[4].align
    });

    currentY += rowHeight;
  });

  // 4. Итоговый блок с проверкой места на текущей странице
  const totalBlockHeight = 55;
  if (currentY + totalBlockHeight > bottomLimit) {
    doc.addPage();
    currentY = doc.page.margins.top;
  }

  currentY += 14;
  doc.save();
  doc.rect(leftMargin, currentY, pageWidth, 34).fill('#F3F4F6');
  doc.restore();

  doc.fillColor('#111111').font('Bold').fontSize(12);
  doc.text(`Всего наименований: ${order.items.length}`, leftMargin + 10, currentY + 10);
  doc.text(`Итого к оплате: ${formatMoney(grandTotal)}`, leftMargin + 200, currentY + 10, {
    width: pageWidth - 210,
    align: 'right'
  });

  // 5. Сквозная нумерация страниц "Страница X из Y"
  const { start, count } = doc.bufferedPageRange();
  for (let i = start; i < start + count; i++) {
    doc.switchToPage(i);
    doc
      .font('Regular')
      .fontSize(9)
      .fillColor('#6B7280')
      .text(
        `Страница ${i + 1} из ${count}`,
        leftMargin,
        doc.page.height - 30,
        {
          align: 'center',
          width: pageWidth,
          lineBreak: false
        }
      );
  }

  doc.end();
}

module.exports = { streamOrderPdf };
