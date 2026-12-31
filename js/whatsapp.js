/**
 * Utilidades de formato multimoneda (USD / Bs.) y generación de enlaces WhatsApp.
 */

export function formatUsd(amount) {
  const num = Number(amount) || 0;
  return `$${num.toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  })}`;
}

export function formatBs(amountUsd, exchangeRate) {
  const bs = (Number(amountUsd) || 0) * (Number(exchangeRate) || 0);
  return `Bs. ${bs.toLocaleString('es-VE', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  })}`;
}

export function formatRate(exchangeRate) {
  const num = Number(exchangeRate) || 0;
  return `Bs. ${num.toLocaleString('es-VE', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  })}`;
}

export function sanitizePhone(phone) {
  return String(phone || '').replace(/\D+/g, '');
}

export function buildOrderMessage({ config, items, customer }) {
  const rate = Number(config.exchangeRate) || 0;
  const lines = [];
  const orderDate = new Date().toLocaleString('es-VE', {
    dateStyle: 'short',
    timeStyle: 'short'
  });

  lines.push(`*Nuevo pedido — ${config.storeName}*`);
  lines.push(`Fecha: ${orderDate}`);
  lines.push('');
  lines.push('*Datos del cliente*');
  lines.push(`• Nombre / Razón Social: ${customer.fullName.trim()}`);
  lines.push(`• Cédula / RIF: ${customer.idType}-${customer.idNumber.trim()}`);
  lines.push(`• Teléfono: ${customer.phone.trim()}`);
  lines.push(`• Entrega: ${customer.deliveryMethod}`);
  if (customer.deliveryMethod === 'Delivery') {
    lines.push(`• Dirección / Referencia: ${customer.address.trim()}`);
  }
  lines.push(`• Método de pago: ${customer.paymentMethod}`);
  if (customer.notes && customer.notes.trim()) {
    lines.push(`• Notas: ${customer.notes.trim()}`);
  }

  lines.push('');
  lines.push('*Productos*');

  let totalUsd = 0;
  items.forEach((item) => {
    const subtotalUsd = item.priceUsd * item.qty;
    totalUsd += subtotalUsd;
    lines.push(
      `• ${item.qty}× ${item.name} (${item.code}) — ${formatUsd(subtotalUsd)} / ${formatBs(subtotalUsd, rate)}`
    );
  });

  lines.push('');
  lines.push(`*Total USD:* ${formatUsd(totalUsd)}`);
  lines.push(`*Total Bs.:* ${formatBs(totalUsd, rate)}`);
  lines.push(`_(Tasa aplicada: ${formatRate(rate)} / $1)_`);

  if (customer.deliveryMethod === 'Delivery') {
    lines.push('');
    lines.push('_Por favor confírmenme el costo de delivery y disponibilidad para proceder con el pago._');
  } else {
    lines.push('');
    lines.push('_Quedo atento a la confirmación para retirar en tienda._');
  }

  return lines.join('\n');
}

export function buildWhatsAppOrderUrl(payload) {
  const phone = sanitizePhone(payload.config.whatsappNumber);
  const message = buildOrderMessage(payload);
  return `https://wa.me/${phone}?text=${encodeURIComponent(message)}`;
}

export function buildWhatsAppDirectUrl(config, customText) {
  const phone = sanitizePhone(config.whatsappNumber);
  const text = customText || `Hola, quiero hacer una consulta sobre productos en ${config.storeName}.`;
  return `https://wa.me/${phone}?text=${encodeURIComponent(text)}`;
}
