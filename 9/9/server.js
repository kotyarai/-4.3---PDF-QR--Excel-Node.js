const express = require('express');
const path = require('path');
const orders = require('./data/orders');
const { streamOrderPdf } = require('./services/pdfService');
const { streamOrdersExcel } = require('./services/excelService');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.static(path.join(__dirname, 'public')));

function filteredOrders(status) {
  return status ? orders.filter(order => order.status === status) : orders;
}

app.get('/api/orders/export/xlsx', async (req, res, next) => {
  try {
    const result = filteredOrders(req.query.status);
    if (!result.length) return res.status(404).json({ error: 'Заказы по заданному фильтру не найдены' });
    await streamOrdersExcel(result, res);
  } catch (error) {
    next(error);
  }
});

app.get('/api/orders', (req, res) => {
  res.json(filteredOrders(req.query.status));
});

app.get('/api/orders/:id/pdf', async (req, res, next) => {
  try {
    const order = orders.find(item => item.id === req.params.id);
    if (!order) return res.status(404).json({ error: 'Заказ не найден' });

    const disposition = req.query.download === '1' ? 'attachment' : 'inline';
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `${disposition}; filename="order-${order.number}.pdf"`);
    await streamOrderPdf(order, `${req.protocol}://${req.get('host')}/api/orders/${order.id}`, res);
  } catch (error) {
    next(error);
  }
});

app.get('/api/orders/:id', (req, res) => {
  const order = orders.find(item => item.id === req.params.id);
  if (!order) return res.status(404).json({ error: 'Заказ не найден' });
  res.json(order);
});

app.use((err, req, res, next) => {
  console.error(err);
  if (res.headersSent) return next(err);
  res.status(500).json({ error: err.message || 'Внутренняя ошибка сервера' });
});

app.listen(PORT, () => {
  console.log(`Сервер запущен: http://localhost:${PORT}`);
});
