// App web del Inventario de Vapes. Lee y escribe en la hoja de Google.
const ID = PropertiesService.getScriptProperties().getProperty('SHEET_ID');

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Inventario de Vapes')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- utilidades ---------- */
function textoProducto_(v) {
  return String(v == null ? '' : v).replace(/[\u200B-\u200D\uFEFF]/g, '').replace(/\s+/g, ' ').trim();
}

function claveProducto_(marca, sabor) {
  const normal = v => textoProducto_(v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  return normal(marca) + '|' + normal(sabor);
}

function ultimaFila_(hoja, col) {
  const v = hoja.getRange(1, col, hoja.getMaxRows(), 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][0] !== '') return i + 1;
  return 0;
}

function validarClave_(ss, clave) {
  const real = String(ss.getSheetByName('Config').getRange('A10').getDisplayValue()).trim();
  if (!real) throw new Error('Falta escribir la clave de la app en la pestaña Config, celda A10.');
  if (String(clave || '').trim() !== real) throw new Error('CLAVE');
}

function numero_(v, nombre, entero) {
  const n = Number(v);
  if (!isFinite(n)) throw new Error('Revisa el campo "' + nombre + '": debe ser un número.');
  if (entero && Math.floor(n) !== n) throw new Error('Revisa el campo "' + nombre + '": debe ser un número entero.');
  return n;
}

function leer_(ss) {
  const tz = ss.getSpreadsheetTimeZone();
  const dia = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  const hoy = dia(new Date()), mes = hoy.slice(0, 7);

  const p = ss.getSheetByName('Productos').getDataRange().getValues();
  const productos = [], porNombre = {};
  for (let i = 1; i < p.length; i++) {
    const r = p[i];
    if (r[0] === '') continue;
    const prod = { fila: i + 1, marca: String(r[0]), sabor: String(r[1]), nombre: String(r[0]) + ' - ' + String(r[1]),
      costo: Number(r[3]) || 0, precio: Number(r[4]) || 0, stock: 0, vendidas: 0 };
    productos.push(prod); porNombre[prod.nombre] = prod;
  }

  const hm = ss.getSheetByName('Movimientos'), ult = ultimaFila_(hm, 2);
  const m = ult > 1 ? hm.getRange(2, 1, ult - 1, 11).getValues() : [];
  const r = { ventasHoy: 0, unidadesHoy: 0, ventasMes: 0, gananciaMes: 0, unidadesMes: 0, ventasTotal: 0, gananciaTotal: 0, unidadesTotal: 0, cobrosTotal: 0, fiadoTotal: 0 };
  const movimientos = [];
  m.forEach((f, i) => {
    const tipo = String(f[1]), cant = Number(f[3]) || 0, total = Number(f[4]) || 0, prod = porNombre[String(f[2])];
    if (!tipo) return;
    const fecha = f[0] instanceof Date ? dia(f[0]) : '';
    if (tipo === 'Venta') {
      const gan = total - cant * (prod ? prod.costo : 0);
      if (prod) { prod.stock -= cant; prod.vendidas += cant; }
      r.ventasTotal += total; r.gananciaTotal += gan; r.unidadesTotal += cant;
      if (textoProducto_(f[6]).toLowerCase() === 'fiado') r.fiadoTotal += total;
      else r.cobrosTotal += total;
      if (fecha.slice(0, 7) === mes) { r.ventasMes += total; r.gananciaMes += gan; r.unidadesMes += cant; }
      if (fecha === hoy) { r.ventasHoy += total; r.unidadesHoy += cant; }
    } else if (prod) prod.stock += cant;
    movimientos.push({ fila: i + 2, fecha: fecha, tipo: tipo, producto: String(f[2]), cantidad: cant,
      total: tipo === 'Venta' ? total : null, vendedor: String(f[5]), pago: String(f[6]), cliente: String(f[10] || ''), nota: String(f[7]) });
  });
  // El resumen de la hoja es la fuente del descuento por reinversión.
  // Se conserva la ganancia de ventas y se muestra un saldo separado.
  const hr = ss.getSheetByName('Resumen');
  r.reinversionTotal = hr ? Number(hr.getRange('B30').getValue()) || 0 : 0;
  r.saldoTrasReinvertir = r.gananciaTotal - r.reinversionTotal;
  r.saldoCobros = r.cobrosTotal - r.reinversionTotal;
  r.stock = 0; r.valorCosto = 0; r.valorVenta = 0;
  productos.forEach(x => { const s = Math.max(0, x.stock); r.stock += s; r.valorCosto += s * x.costo; r.valorVenta += s * x.precio; });

  const vendedores = ss.getSheetByName('Config').getRange('A2:A5').getValues().map(x => String(x[0])).filter(String);
  return { productos: productos, ventas: movimientos.filter(m => m.tipo === "Venta").reverse(), movimientos: movimientos.slice(-40).reverse(), resumen: r, vendedores: vendedores, hoy: hoy };
}

function escribirMovimiento_(ss, tipo, producto, cantidad, total, vendedor, pago, nota, cliente) {
  const h = ss.getSheetByName('Movimientos');
  const fila = ultimaFila_(h, 2) + 1;
  if (fila > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 200);
  const tz = ss.getSpreadsheetTimeZone();
  // Fecha sin hora, para que las fórmulas de "hoy" de la hoja la reconozcan.
  const fecha = Utilities.parseDate(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd') + ' 00:00:00', tz, 'yyyy-MM-dd HH:mm:ss');
  h.getRange(fila, 11).setValue(cliente ? "'" + cliente : '');
  h.getRange(fila, 1, 1, 8).setValues([[fecha, tipo, producto, cantidad, total === null ? '' : total, vendedor || '', pago || '', nota || '']]);
}

function conCandado_(clave, accion) {
  const ss = SpreadsheetApp.openById(ID);
  validarClave_(ss, clave);
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  try {
    accion(ss);
    SpreadsheetApp.flush();
    return leer_(ss);
  } finally { candado.releaseLock(); }
}

function buscar_(ss, nombre) {
  const prod = leer_(ss).productos.filter(x => x.nombre === nombre)[0];
  if (!prod) throw new Error('No encontré ese producto en la hoja. Recarga la página.');
  return prod;
}

/* ---------- funciones que llama la página ---------- */
function cargar(clave) {
  const ss = SpreadsheetApp.openById(ID);
  validarClave_(ss, clave);
  return leer_(ss);
}

function registrarMovimiento(clave, d) {
  return conCandado_(clave, ss => {
    const prod = buscar_(ss, String(d.producto));
    const cant = numero_(d.cantidad, 'Cantidad', true);
    if (cant <= 0) throw new Error('La cantidad debe ser mayor que cero.');
    if (d.tipo === 'Venta') {
      if (cant > prod.stock) throw new Error('Solo quedan ' + prod.stock + ' de ' + prod.nombre + '.');
      const total = d.total === '' || d.total == null ? prod.precio * cant : numero_(d.total, 'Total cobrado');
      if (total < 0) throw new Error('El total cobrado no puede ser negativo.');
      escribirMovimiento_(ss, 'Venta', prod.nombre, cant, total, d.vendedor, d.pago, d.nota, textoProducto_(d.cliente).slice(0, 100));
    } else if (d.tipo === 'Entrada') {
      escribirMovimiento_(ss, 'Entrada', prod.nombre, cant, null, d.vendedor, '', d.nota);
    } else throw new Error('Tipo de movimiento no válido.');
  });
}

function contarStock(clave, nombre, contado) {
  return conCandado_(clave, ss => {
    const prod = buscar_(ss, String(nombre));
    const real = numero_(contado, 'Unidades contadas', true);
    if (real < 0) throw new Error('Las unidades contadas no pueden ser negativas.');
    const dif = real - prod.stock;
    if (dif !== 0) escribirMovimiento_(ss, 'Ajuste', prod.nombre, dif, null, '', '', 'Conteo de stock');
  });
}

function cambiarPrecio(clave, nombre, precio) {
  return conCandado_(clave, ss => {
    const prod = buscar_(ss, String(nombre));
    const n = numero_(precio, 'Precio de venta');
    if (n < 0) throw new Error('El precio no puede ser negativo.');
    ss.getSheetByName('Productos').getRange(prod.fila, 5).setValue(n);
  });
}

function agregarProducto(clave, d) {
  return conCandado_(clave, ss => {
    const marca = textoProducto_(d.marca), sabor = textoProducto_(d.sabor);
    if (!marca || !sabor) throw new Error('Escribe la marca y el sabor.');
    const nombre = marca + ' - ' + sabor;
    const existente = leer_(ss).productos.find(x => claveProducto_(x.marca, x.sabor) === claveProducto_(marca, sabor));
    if (existente) throw new Error('Ya existe ' + existente.nombre + '. Usa "Llegaron" para sumar unidades al mismo producto.');
    const costo = numero_(d.costo, 'Costo'), precio = numero_(d.precio, 'Precio de venta');
    const unidades = d.unidades === '' || d.unidades == null ? 0 : numero_(d.unidades, 'Unidades', true);
    if (costo < 0 || precio < 0 || unidades < 0) throw new Error('Los números no pueden ser negativos.');
    const h = ss.getSheetByName('Productos');
    const fila = ultimaFila_(h, 1) + 1;
    if (fila > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 100);
    h.getRange(fila, 1, 1, 2).setValues([[marca, sabor]]);
    h.getRange(fila, 4, 1, 2).setValues([[costo, precio]]);
    if (unidades > 0) escribirMovimiento_(ss, 'Entrada', nombre, unidades, null, '', '', 'Producto nuevo');
  });
}

function anularMovimiento(clave, fila, firma) {
  return conCandado_(clave, ss => {
    const h = ss.getSheetByName('Movimientos');
    fila = numero_(fila, 'Fila', true);
    if (fila < 2 || fila > h.getMaxRows()) throw new Error('Ese movimiento ya no existe. Recarga la página.');
    const f = h.getRange(fila, 1, 1, 4).getValues()[0];
    if ([f[1], f[2], Number(f[3])].join('|') !== String(firma)) throw new Error('La hoja cambió desde que abriste la página. Recarga e intenta otra vez.');
    h.deleteRow(fila);
  });
}

/* Cotizaciones: un documento independiente de ventas y existencias. */
function generarCotizacion(clave, pedido) {
  const ss = SpreadsheetApp.openById(ID);
  validarClave_(ss, clave);
  const cliente = textoProducto_(pedido.cliente);
  if (!cliente || cliente.length > 100) throw new Error('Revisa el nombre del cliente.');
  if (!Array.isArray(pedido.lineas) || !pedido.lineas.length || pedido.lineas.length > 50)
    throw new Error('Incluye entre 1 y 50 productos.');
  const catalogo = new Set(leer_(ss).productos.map(p => p.nombre));
  const escapar = v => String(v).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const dinero = cents => '$' + (cents / 100).toFixed(2).replace('.', ',');
  let suma = 0;
  const filas = pedido.lineas.map(l => {
    const cantidad = numero_(l.cantidad, 'Cantidad', true);
    const precio = Math.round(numero_(l.precio, 'Precio') * 100);
    if (!catalogo.has(l.producto) || cantidad < 1 || cantidad > 99999 || precio < 1 || precio > 9999999)
      throw new Error('Revisa producto, cantidad y precio en cada línea.');
    suma += precio * cantidad;
    return '<tr><td>' + escapar(l.producto) + '</td><td>' + cantidad + '</td><td>' + dinero(precio) + '</td><td>' + dinero(precio * cantidad) + '</td></tr>';
  }).join('');
  const fecha = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'dd/MM/yyyy');
  const numero = 'COT-' + fecha.slice(-4) + '-' + Utilities.getUuid().slice(0,8).toUpperCase();
  const tarifa = pedido.tarifa === 'mayor' ? 'Mayorista' : 'Al público';
  const html = '<html><head><meta charset="utf-8"><style>@page{size:A4;margin:18mm}body{font:12px Arial;color:#251d34}table{width:100%;border-collapse:collapse}td,th{padding:10px;text-align:right;border-bottom:1px solid #c5a6d9}td:first-child,th:first-child{text-align:left}th{background:#462559;color:white;border-bottom:2px solid #b83286}tr{page-break-inside:avoid}h2{margin-top:36px}small{color:#5f5468}hr{border:0;border-top:1px solid #b83286}table:first-of-type td{border-bottom:2px solid #b83286}</style></head><body>' +
    '<table><tr><td> <span style="display:inline-block;vertical-align:middle;text-align:left"><b>Inventario</b><br><small>@Inventario_store.ec</small></span></td><td><h1>Cotización</h1>' + numero + '<br>' + fecha + '</td></tr></table>' +
    '<h2>' + escapar(cliente) + '</h2><p>Tarifa · ' + tarifa + '</p><table><thead><tr><th>Producto y sabor</th><th>Cantidad</th><th>Precio unitario</th><th>Subtotal</th></tr></thead><tbody>' +
    filas + '</tbody></table><h2 style="text-align:right;color:#633881;border-top:2px solid #633881;padding-top:12px">Total &nbsp; ' + dinero(suma) + '</h2><p>Disponibilidad por sabor al confirmar el pedido.</p><hr><small>098 140 0504 &nbsp; · &nbsp; 098 996 3667</small></body></html>';
  const pdf = Utilities.newBlob(html,'text/html',numero+'.html').getAs('application/pdf');
  return {numero:numero, total:dinero(suma), pdf:Utilities.base64Encode(pdf.getBytes())};
}

function cobrarVenta(clave, vista, metodo) {
  return conCandado_(clave, ss => {
    if (!['Efectivo','Transferencia'].includes(metodo)) throw new Error('Selecciona una forma de pago.');
    const venta = leer_(ss).ventas.find(m => m.fila === vista.fila);
    if (!venta || venta.pago.trim().toLowerCase() !== 'fiado' ||
        ['producto','cliente','cantidad','fecha','vendedor','nota','total'].some(k=>venta[k]!==vista[k]))
      throw new Error('La venta cambió. Actualiza y vuelve a revisar el saldo.');
    const fecha=Utilities.formatDate(new Date(),ss.getSpreadsheetTimeZone(),'dd/MM/yyyy');
    ss.getSheetByName('Movimientos').getRange(venta.fila,7,1,2).setValues([[metodo,"'"+[venta.nota,'Fiado cobrado el '+fecha].filter(Boolean).join(' · ')]]);
  });
}
