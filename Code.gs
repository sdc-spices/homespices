const SPREADSHEET_ID = '1_RyTspMxzIJrtnRx0cLeXdeAA28RWvMm3v_j9u2nNEE';
const ORDERS_SHEET_NAME = 'Website Orders';
const ORDER_HEADERS = [
  'Received At',
  'Order ID',
  'Customer Name',
  'Phone',
  'Delivery Address',
  'Items',
  'Order Total (INR)'
];

function doPost(e) {
  try {
    const rawPayload = e && e.parameter && e.parameter.payload;
    if (!rawPayload || rawPayload.length > 20000) {
      throw new Error('Missing or oversized order payload.');
    }

    const order = JSON.parse(rawPayload);
    const name = requiredText(order.name, 'Customer name', 160);
    const address = requiredText(order.addr, 'Delivery address', 1000);
    const phone = optionalText(order.phone, 40);
    if (!Array.isArray(order.items) || order.items.length === 0 || order.items.length > 50) {
      throw new Error('Invalid order items.');
    }

    const items = order.items.map(function(item) {
      const itemName = requiredText(item.name, 'Item name', 160);
      const size = requiredText(item.size, 'Pack size', 20);
      const quantity = Number(item.qty);
      const price = Number(item.price);
      if (!Number.isInteger(quantity) || quantity < 1 || quantity > 99 ||
          !Number.isFinite(price) || price < 0 || price > 1000000) {
        throw new Error('Invalid item quantity or price.');
      }
      return {
        name: itemName,
        size: size,
        quantity: quantity,
        price: price
      };
    });

    const total = Number(order.total);
    const calculatedTotal = items.reduce(function(sum, item) {
      return sum + item.quantity * item.price;
    }, 0);
    if (!Number.isFinite(total) || total < 0 || Math.abs(total - calculatedTotal) > 0.01) {
      throw new Error('Order total does not match the items.');
    }

    const itemsText = safeCell(items.map(function(item) {
      return item.name + ' | ' + item.size + ' × ' + item.quantity +
        ' @ ₹' + item.price + ' = ₹' + item.quantity * item.price;
    }).join('\n'));
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
      let sheet = spreadsheet.getSheetByName(ORDERS_SHEET_NAME);
      if (!sheet) {
        sheet = spreadsheet.insertSheet(ORDERS_SHEET_NAME);
      }
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(ORDER_HEADERS);
        sheet.setFrozenRows(1);
      } else {
        const existingHeaders = sheet.getRange(1, 1, 1, ORDER_HEADERS.length).getValues()[0];
        if (existingHeaders.join('\u0000') !== ORDER_HEADERS.join('\u0000')) {
          throw new Error('The Website Orders tab has unexpected headers.');
        }
      }
      sheet.appendRow([
        new Date(),
        safeCell(String(order.id || '')),
        safeCell(name),
        safeCell(phone),
        safeCell(address),
        itemsText,
        total
      ]);
    } finally {
      lock.releaseLock();
    }

    return ContentService.createTextOutput('OK');
  } catch (error) {
    console.error(error && error.stack ? error.stack : error);
    return ContentService.createTextOutput('ERROR: ' + error.message);
  }
}

function requiredText(value, label, maxLength) {
  if (typeof value !== 'string') {
    throw new Error('Invalid ' + label + '.');
  }
  const text = value.trim();
  if (!text || text.length > maxLength) {
    throw new Error('Invalid ' + label + '.');
  }
  return text;
}

function optionalText(value, maxLength) {
  if (value == null || value === '') {
    return '';
  }
  if (typeof value !== 'string' || value.length > maxLength) {
    throw new Error('Invalid phone number.');
  }
  return value.trim();
}

function safeCell(value) {
  return /^\s*[=+\-@]/.test(value) ? "'" + value : value;
}
