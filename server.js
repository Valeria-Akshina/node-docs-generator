const path = require('path');
const express = require('express');
const orders = require('./data/orders');
const { streamOrderPdf } = require('./services/pdfService');
const { streamOrdersExcel } = require('./services/excelService');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.static(path.join(__dirname, 'public')));

// 1. Список заказов с опциональной фильтрацией по статусу
app.get('/api/orders', (req, res) => {
  const { status } = req.query;
  const filtered = status ? orders.filter((o) => o.status === status) : orders;
  res.json(filtered);
});

// 2. Экспорт в Excel (объявляем ДО /api/orders/:id!)
app.get('/api/orders/export/xlsx', async (req, res) => {
  try {
    const { status } = req.query;
    const filtered = status ? orders.filter((o) => o.status === status) : orders;

    if (filtered.length === 0) {
      return res.status(404).json({ error: 'Заказы по выбранному фильтру не найдены' });
    }

    const filename = status ? `orders-${status}.xlsx` : 'orders-report.xlsx';

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);

    await streamOrdersExcel(filtered, res);
  } catch (err) {
    console.error('Ошибка генерации Excel:', err);
    if (!res.headersSent) {
      res.status(500).json({ error: 'Ошибка при генерации Excel-файла' });
    }
  }
});

// 3. Данные одного заказа в JSON (сюда ведёт QR-код из PDF)
app.get('/api/orders/:id', (req, res) => {
  const id = Number(req.params.id);
  const order = orders.find((o) => o.id === id);

  if (!order) {
    return res.status(404).json({ error: 'Заказ не найден' });
  }

  res.json(order);
});

// 4. Генерация PDF-накладной (inline или attachment)
app.get('/api/orders/:id/pdf', async (req, res) => {
  try {
    const id = Number(req.params.id);
    const order = orders.find((o) => o.id === id);

    if (!order) {
      return res.status(404).json({ error: 'Заказ не найден' });
    }

    const isDownload = req.query.download === '1';
    const disposition = isDownload ? 'attachment' : 'inline';
    const filename = `order-${order.number}.pdf`;
    const verifyUrl = `${req.protocol}://${req.get('host')}/api/orders/${order.id}`;

    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `${disposition}; filename="${filename}"`);

    await streamOrderPdf(order, verifyUrl, res);
  } catch (err) {
    console.error('Ошибка генерации PDF:', err);
    if (!res.headersSent) {
      res.status(500).json({ error: 'Ошибка при генерации PDF-документа' });
    }
  }
});

app.listen(PORT, () => {
  console.log(`Сервер запущен: http://localhost:${PORT}`);
});
