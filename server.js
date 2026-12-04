const http = require('http');
const fs = require('fs');
const path = require('path');
const { Pool } = require('pg');
const XLSX = require('xlsx');
const { ImapFlow } = require('imapflow');
const { simpleParser } = require('mailparser');
let webpush; try { webpush = require('web-push'); } catch(e) { console.log('web-push no instalado'); }

const PORT = process.env.PORT || 3000;
const API_KEY = process.env.CONTIFICO_API_KEY || '';
const VAPID_PUBLIC_KEY = process.env.VAPID_PUBLIC_KEY || '';
const VAPID_PRIVATE_KEY = process.env.VAPID_PRIVATE_KEY || '';
if (webpush && VAPID_PUBLIC_KEY && VAPID_PRIVATE_KEY) {
  webpush.setVapidDetails('mailto:info@cosetika.com', VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY);
  console.log('✓ Web Push VAPID configurado');
}
// Credenciales de la casilla pedidos@cosetika.com — configuradas como variables de
// entorno en Railway, nunca hardcodeadas en el código.
const PEDIDOS_EMAIL_HOST = process.env.PEDIDOS_EMAIL_HOST || '';
const PEDIDOS_EMAIL_USER = process.env.PEDIDOS_EMAIL_USER || '';
const PEDIDOS_EMAIL_PASS = process.env.PEDIDOS_EMAIL_PASS || '';
const PEDIDOS_EMAIL_PORT = parseInt(process.env.PEDIDOS_EMAIL_PORT) || 993;
// Casilla de referidos (formulario web). Host/puerto heredan de la de pedidos si no se definen.
// .trim() elimina espacios/saltos de línea invisibles que se cuelan al copiar y pegar en Railway
const REFERIDOS_EMAIL_HOST = (process.env.REFERIDOS_EMAIL_HOST || process.env.PEDIDOS_EMAIL_HOST || '').trim();
const REFERIDOS_EMAIL_USER = (process.env.REFERIDOS_EMAIL_USER || '').trim();
const REFERIDOS_EMAIL_PASS = (process.env.REFERIDOS_EMAIL_PASS || '').trim();
const REFERIDOS_EMAIL_PORT = parseInt(process.env.REFERIDOS_EMAIL_PORT) || parseInt(process.env.PEDIDOS_EMAIL_PORT) || 993;


// Inferir provincia desde dirección — mapa basado en datos reales de clientes Cosétika
// Ordenado de más específico a más general (longer match first)
const CIUDAD_PROV_ENTRIES = [
  ['GUAYAQUIL KENNEDY NORTE','GUAYAS'],['GUAYAQUIL KENNEDY','GUAYAS'],['GUAYAQUIL CDLA','GUAYAS'],
  ['GUAYAQUIL.','GUAYAS'],['BASTIÓN POPULAR','GUAYAS'],['KENNEDY NORTE','GUAYAS'],
  ['REPUBLICA DEL SALVADOR','PICHINCHA'],['REPUBLICA DEL','PICHINCHA'],
  ['AV. ELOY ALFARO','PICHINCHA'],['ELOY ALFARO','PICHINCHA'],
  ['MARISCAL SUCRE Y','PICHINCHA'],['MARISCAL SUCRE','PICHINCHA'],
  ['QUITO VALLE DE','PICHINCHA'],['QUITO VALLE','PICHINCHA'],
  ['QUITO AV.','PICHINCHA'],['QUITO AV','PICHINCHA'],
  ['TUMBACO CALLE','PICHINCHA'],['VALLE DE LOS','PICHINCHA'],['VALLE DE','PICHINCHA'],
  ['AV. ELOY','PICHINCHA'],['AV DE LOS','PICHINCHA'],['AV DE','PICHINCHA'],
  ['SANTO DOMINGO DE LOS','SANTO DOMINGO'],['SANTO DOMINGO','SANTO DOMINGO'],
  ['LAGO AGRIO','SUCUMBÍOS'],['LA TRONCAL','CAÑAR'],['EL EMPALME','GUAYAS'],
  ['LUIS CORDERO','PICHINCHA'],['LAS CASAS','PICHINCHA'],
  ['AMBATO AV','TUNGURAHUA'],['AMBATO.','TUNGURAHUA'],
  ['MACHALA.','EL ORO'],['MANTA','MANABÍ'],['PORTOVIEJO','MANABÍ'],
  ['GYE VILLA','GUAYAS'],['GYE.','GUAYAS'],
  ['ALBORADA','GUAYAS'],['BASTIÓN','GUAYAS'],['CDLA.','GUAYAS'],
  ['URDESA','GUAYAS'],['KENNEDY','GUAYAS'],
  ['GUAYAQUIL','GUAYAS'],
  ['CUMBAYA','PICHINCHA'],['CUMBAYÁ','PICHINCHA'],['CONOCOTO','PICHINCHA'],
  ['QUITUMBE','PICHINCHA'],['POMASQUI','PICHINCHA'],['SANGOLQUI','PICHINCHA'],
  ['CARCELEN','PICHINCHA'],['TUMBACO','PICHINCHA'],['PUEMBO','PICHINCHA'],
  ['MACHACHI','PICHINCHA'],['SHYRIS Y','PICHINCHA'],['SHYRIS','PICHINCHA'],
  ['LLANO','PICHINCHA'],['QUITO','PICHINCHA'],
  ['CUENCA','AZUAY'],
  ['AMBATO','TUNGURAHUA'],['RIOBAMBA','CHIMBORAZO'],
  ['IBARRA','IMBABURA'],['OTAVALO','IMBABURA'],
  ['QUEVEDO','LOS RÍOS'],['LOS RIOS','LOS RÍOS'],
  ['LAGO','SUCUMBÍOS'],['SUCUMBIOS','SUCUMBÍOS'],
  ['CAYAMBE','PICHINCHA'],['PUJILI','COTOPAXI'],['LATACUNGA','COTOPAXI'],
  ['BABAHOYO','LOS RÍOS'],['MACHALA','EL ORO'],
  ['ESMERALDAS','ESMERALDAS'],['LOJA','LOJA'],
  ['TULCAN','CARCHI'],['TULCÁN','CARCHI'],
  ['GUARANDA','BOLÍVAR'],['AZOGUES','CAÑAR'],
  ['SANTA ELENA','SANTA ELENA'],['SALINAS','SANTA ELENA'],
  ['TENA','NAPO'],['PUYO','PASTAZA'],['MACAS','MORONA SANTIAGO'],
  ['ZAMORA','ZAMORA CHINCHIPE'],
  ['NUEVA LOJA','SUCUMBÍOS'],['COCA','ORELLANA'],
];

const PROVINCIAS_NOMBRE = ['PICHINCHA','GUAYAS','AZUAY','TUNGURAHUA','CHIMBORAZO','LOJA',
  'IMBABURA','CARCHI','COTOPAXI','LOS RÍOS','MANABÍ','EL ORO','ESMERALDAS',
  'SANTO DOMINGO','PASTAZA','NAPO','SUCUMBÍOS','ORELLANA','MORONA SANTIAGO',
  'ZAMORA CHINCHIPE','BOLÍVAR','CAÑAR','SANTA ELENA','GALÁPAGOS'];

function provinciaDesdeDir(dir){
  if(!dir) return '';
  const d = dir.toUpperCase();
  for(const [ciudad, prov] of CIUDAD_PROV_ENTRIES){
    if(d.startsWith(ciudad) || d.includes(' '+ciudad) || d.includes(','+ciudad)) return prov;
  }
  for(const prov of PROVINCIAS_NOMBRE){
    if(d.includes(prov)) return prov;
  }
  return '';
}

const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: { rejectUnauthorized: false }
});

// ─── CACHÉ v2 ────────────────────────────────────────────────
let cache = { documentos: [], ultima_sync: null, sincronizando: false };

// ─── CATÁLOGO PRODUCTOS ───────────────────────────────────────
// Estado de la conexión con Contifico (se declara arriba: la usa el catálogo al arrancar)
let CONTIFICO_ESTADO = { ultimo_ok: null, ultimo_error: null, error: null, http: null };
let catalogoProductos = {};
// Decimales con los que Contifico está configurado para los precios de venta.
// Se cambió de 3 a 2 en agosto 2026; si vuelve a cambiar, se ajusta con la variable
// CONTIFICO_DECIMALES en Railway sin tocar código.
const DECIMALES_PRECIO = Math.min(6, Math.max(0, parseInt(process.env.CONTIFICO_DECIMALES) || 2));
function redondearPrecio(v){
  const f = Math.pow(10, DECIMALES_PRECIO);
  return Math.round((parseFloat(v) || 0) * f) / f;
}
let catalogoSyncedAt = null;

let categoriasContifico = {};
async function sincronizarCategorias() {
  try {
    const mapa = {};
    for (const v of ['v1','v2']) {
      let next = `https://api.contifico.com/sistema/api/${v}/categoria/?page_size=100`;
      let pg = 0;
      while (next && pg < 30) {
        const r = await fetch(next, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        if (!r.ok) break;
        const d = await r.json();
        const lista = Array.isArray(d) ? d : (d.results || []);
        lista.forEach(c => { if (c && c.id) mapa[c.id] = String(c.nombre || c.descripcion || '').trim(); });
        next = (d && d.next) || null; pg++;
      }
      if (Object.keys(mapa).length) break;
    }
    if (Object.keys(mapa).length) { categoriasContifico = mapa; console.log('Categorías: ' + Object.keys(mapa).length); }
  } catch(e) { console.error('Error categorías:', e.message); }
}

async function sincronizarCatalogo() {
  try {
    await sincronizarCategorias();
    let nuevosCatalogo = {};
    let nextUrl = 'https://api.contifico.com/sistema/api/v2/producto/?page_size=100';
    let paginas = 0;
    while (nextUrl && paginas < 50) {
      // Una página que falla hace fallar todo: un catálogo a medias dejaría productos
      // fuera de las prefacturas y de bodegas. Se conserva el catálogo anterior.
      const data = await paginaContifico(nextUrl);
      (data.results || []).forEach(p => {
        if (p.id) nuevosCatalogo[p.id] = {
          nombre: (p.nombre || '').trim(),
          marca:  (p.marca_nombre || p.marca || '').trim().toUpperCase(),
          codigo: (p.codigo || '').trim(),
          // Precios de lista de Contifico (para las prefacturas) + IVA del producto
          pvp1: parseFloat(p.pvp1) || 0,
          pvp2: parseFloat(p.pvp2) || 0,
          pvp3: parseFloat(p.pvp3) || 0,
          pvp4: parseFloat(p.pvp4) || 0,
          // Contifico valida que el precio enviado coincida EXACTO con uno de los precios
          // del producto ("el precio de venta no está entre los disponibles"). Un 54.350
          // convertido a número se vuelve 54.35 y deja de coincidir, así que se guarda
          // también el texto tal cual vino de la API y ese es el que se manda.
          pvp_txt: {
            pvp1: (p.pvp1 == null ? null : String(p.pvp1)),
            pvp2: (p.pvp2 == null ? null : String(p.pvp2)),
            pvp3: (p.pvp3 == null ? null : String(p.pvp3)),
            pvp4: (p.pvp4 == null ? null : String(p.pvp4))
          },
          iva:  (p.porcentaje_iva === 0 ? 0 : 15),
          // Costo: Contifico expone el campo con distintos nombres según la versión de la
          // ficha. Tomamos el primero con valor y dejamos anotado cuál fue, para poder
          // auditarlo desde el panel sin adivinar.
          costo: (function(){
            const cands = [['costo_promedio',p.costo_promedio],['costo',p.costo],['costo_produccion',p.costo_produccion],['costo_ultima_compra',p.costo_ultima_compra],['precio_costo',p.precio_costo]];
            for (const [k,v] of cands) { const n = parseFloat(v); if (n > 0) return n; }
            return 0;
          })(),
          costo_campo: (function(){
            const cands = [['costo_promedio',p.costo_promedio],['costo',p.costo],['costo_produccion',p.costo_produccion],['costo_ultima_compra',p.costo_ultima_compra],['precio_costo',p.precio_costo]];
            for (const [k,v] of cands) { if (parseFloat(v) > 0) return k; }
            return null;
          })(),
          categoria: String(p.categoria_nombre || categoriasContifico[p.categoria_id] || (p.categoria && (p.categoria.nombre || p.categoria)) || '').trim(),
          categoria_id: p.categoria_id || null,
          estado: String(p.estado || '').trim(),
          tipo: String(p.tipo || '').trim()
        };
      });
      nextUrl = data.next || null;
      paginas++;
    }
    if (Object.keys(nuevosCatalogo).length > 0) {
      catalogoProductos = nuevosCatalogo;
      catalogoSyncedAt = new Date().toISOString();
      console.log('Catálogo: ' + Object.keys(catalogoProductos).length + ' productos');
    }
  } catch(e) { console.error('Error catálogo:', e.message); }
}
sincronizarCatalogo().catch(e => console.error(e));
setInterval(() => sincronizarCatalogo().catch(e => console.error(e)), 24 * 60 * 60 * 1000);

// ─── GENERADOR DATA.JSON ──────────────────────────────────────
// ─── CONTIFICO CAÍDO: nunca usar datos a medias ─────────────────────────────────
// Antes, si Contifico no respondía, el bucle de páginas hacía `break` en silencio y
// devolvía lo que alcanzó a leer (o nada). Ese resultado vacío REEMPLAZABA las ventas
// del mes en la app, y la regeneración nocturna podía guardar un histórico vacío encima
// del bueno. Ahora cada página se reintenta y, si Contifico sigue sin responder, se
// lanza un error: quien llama conserva lo que ya tenía en vez de pisarlo.
async function paginaContifico(url){
  let resp = null, err = null;
  for (let intento = 0; intento < 3; intento++) {
    if (intento) await new Promise(r => setTimeout(r, [0, 2000, 6000][intento]));
    try {
      resp = await fetch(url, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      if (resp.ok) {
        const data = await resp.json();
        CONTIFICO_ESTADO.ultimo_ok = new Date().toISOString();
        CONTIFICO_ESTADO.error = null; CONTIFICO_ESTADO.http = resp.status;
        return data;
      }
      if (resp.status === 401 || resp.status === 403) break;   // clave rechazada: reintentar no sirve
    } catch(e) { err = e; resp = null; }
  }
  const http = resp ? resp.status : 0;
  const msg = http === 401 || http === 403
    ? 'Contifico rechazó la API key (HTTP ' + http + ')'
    : 'Contifico no responde' + (http ? ' (HTTP ' + http + ')' : (err ? ' (' + err.message + ')' : ''));
  CONTIFICO_ESTADO.ultimo_error = new Date().toISOString();
  CONTIFICO_ESTADO.error = msg; CONTIFICO_ESTADO.http = http;
  throw new Error(msg);
}

async function generarDataJson(fi, ff) {
  const vendedores = {};
  // Reasignaciones manuales: el cliente (todo su historial) se agrupa bajo la vendedora destino
  const REASIG = {};
  try {
    const rr = await pool.query('SELECT cliente_ruc, vendedora_destino FROM clientes_reasignados');
    rr.rows.forEach(x => { const k = String(x.cliente_ruc||'').replace(/\D/g,''); if (k) REASIG[k] = x.vendedora_destino; });
    if (rr.rows.length) console.log(`Reasignaciones activas: ${rr.rows.length}`);
  } catch(e) { console.log('Sin reasignaciones:', e.message); }
  const documentosVistos = new Set(); // evita procesar el mismo documento dos veces (ej: si la API repite en paginación)
  let nextUrl = 'https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=' + fi + '&fecha_final=' + ff + '&page_size=100';
  let paginas = 0;
  let duplicadosOmitidos = 0;
  while (nextUrl && paginas < 500) {
    // Si una página falla tres veces, se lanza error: NUNCA devolver datos a medias
    const data = await paginaContifico(nextUrl);
    const docs = (data.results || []).filter(d => {
      if (d.tipo_registro !== 'CLI') return false;  // solo clientes
      if (d.anulado) return false;                   // excluir anulados
      // Las notas de crédito (NC) SÍ pasan: se restan del total (neteo, igual que Contifico)
      if (noEsVenta(d)) return false;  // cotizaciones, proformas y PREFACTURAS no son ventas
      // Si no hay objeto vendedor pero hay identificación, lo incluimos como "Sin asignar"
      if (!d.vendedor && !d.vendedor_id && !d.vendedor_identificacion) return false;
      // Excluir autoconsumo: facturas al cliente Corporación Cosétika (RUC 1793143660001)
      const cliRuc = (d.cliente?.ruc || d.cliente?.cedula || '').trim();
      if (cliRuc === '1793143660001') return false;
      // Evitar procesar el mismo documento dos veces
      const docKey = d.id || d.documento;
      if (documentosVistos.has(docKey)) { duplicadosOmitidos++; return false; }
      documentosVistos.add(docKey);
      return true;
    });
    docs.forEach(doc => {
      let vendId = doc.vendedor?.id || doc.vendedor_identificacion || 'sin_vendedor';
      let vendNom = doc.vendedor?.razon_social || ('Vendedor ' + (doc.vendedor_identificacion || 'Sin Asignar'));
      // Reasignación manual de cliente → vendedora (Configuración → Sincronización)
      const rucReasig = String((doc.cliente && (doc.cliente.ruc || doc.cliente.cedula)) || '').replace(/\D/g,'');
      if (rucReasig && REASIG[rucReasig]) { vendNom = REASIG[rucReasig]; vendId = 'reasig::' + vendNom; }
      const cliId = doc.cliente && doc.cliente.id ? doc.cliente.id : doc.persona_id;
      const cliNom = (doc.cliente && (doc.cliente.razon_social || doc.cliente.nombre_comercial)) || '—';
      const cliRuc = (doc.cliente && (doc.cliente.ruc || doc.cliente.cedula)) || '';
      // Buscar provincia con prioridad: override manual por RUC/Cédula (Excel) > catálogo
      // sincronizado de Contifico (por persona_id) > inferencia por dirección.
      const cliProv = resolverProvinciaCliente(cliRuc, cliId, doc.cliente?.direccion || '');
      const mes = parseInt((doc.fecha_emision || '').split('/')[1]) || 0;
      // Notas de crédito restan (neteo contra la factura original, igual que Contifico)
      const signoDoc = esNotaCredito(doc) ? -1 : 1;
      const totalDoc = signoDoc * parseFloat(doc.total || 0);
      const subDoc = signoDoc * parseFloat(doc.subtotal || doc.subtotal_12 || 0);
      if (!cliId || totalDoc === 0) return;
      if (!vendedores[vendId]) vendedores[vendId] = { nombre: vendNom, clientes: {} };
      vendedores[vendId].nombre = vendNom;
      const vObj = vendedores[vendId].clientes;
      if (!vObj[cliId]) vObj[cliId] = { id: cliId, nombre: cliNom, ruc: cliRuc, total: 0, subtotal: 0, saldo: 0, num_compras: 0, provincia: cliProv, marcas: {}, marcasPorAnio: {}, marcasPorMes: {}, productos: {}, frecuencia: {}, telefono: '', direccion: '' };
      const cli = vObj[cliId];
      cli.nombre = cliNom; cli.ruc = cliRuc;
      // Teléfono y dirección: se actualiza cada vez que aparece en una factura nueva
      const telCli = doc.cliente?.telefonos || doc.cliente?.telefono;
      if(telCli) cli.telefono = String(telCli);
      if(doc.cliente?.direccion) cli.direccion = doc.cliente.direccion;
      // La provincia se recalcula siempre con el valor más reciente de cliProv, en vez de
      // quedarse fija con el primer valor calculado. Esto es necesario porque el override
      // manual de provincias (Excel subido por Fernando) puede actualizarse en cualquier
      // momento, y de lo contrario un cliente que ya tenía un valor (aunque fuera "Sin
      // provincia" o uno inferido incorrectamente) nunca reflejaría la corrección.
      if(cliProv) cli.provincia = cliProv;
      cli.total += totalDoc; cli.subtotal += subDoc; if (signoDoc > 0) { cli.num_compras++; cli.saldo += parseFloat(doc.saldo || 0); }
      const anioDoc = parseInt((doc.fecha_emision || '').split('/')[2]) || new Date().getFullYear();
      const freqKey = `${anioDoc}-${String(mes).padStart(2,'0')}`;
      if (!cli.frecuencia[freqKey]) cli.frecuencia[freqKey] = { anio: anioDoc, mes, total: 0, subtotal: 0, compras: 0, saldo: 0 };
      cli.frecuencia[freqKey].total += totalDoc; cli.frecuencia[freqKey].subtotal += subDoc;
      if (signoDoc > 0) { cli.frecuencia[freqKey].compras++; cli.frecuencia[freqKey].saldo += parseFloat(doc.saldo || 0); }
      // Desglose exacto por día — para el gráfico "ventas del mes por día" (instantáneo, sin pegarle a Contifico en vivo)
      const diaDoc = parseInt((doc.fecha_emision || '').split('/')[0]) || 0;
      if (diaDoc) {
        const diaKey = `${anioDoc}-${String(mes).padStart(2,'0')}-${String(diaDoc).padStart(2,'0')}`;
        if (!cli.frecuenciaPorDia) cli.frecuenciaPorDia = {};
        if (!cli.frecuenciaPorDia[diaKey]) cli.frecuenciaPorDia[diaKey] = { anio: anioDoc, mes, dia: diaDoc, total: 0, subtotal: 0, compras: 0 };
        cli.frecuenciaPorDia[diaKey].total += totalDoc;
        cli.frecuenciaPorDia[diaKey].subtotal += subDoc;
        if (signoDoc > 0) cli.frecuenciaPorDia[diaKey].compras++;
      }
      (doc.detalles || []).forEach(det => {
        const prodId = det.producto_id || '';
        const cantidad = signoDoc * parseFloat(det.cantidad || 0);
        const base = signoDoc * parseFloat(det.base_gravable || det.base_cero || 0);
        // Solo se descarta si no hay producto identificable o si la cantidad es cero.
        // base===0 es válido (regalos, cortesías, descuento 100%): se cuenta la unidad
        // vendida/entregada, simplemente no aporta nada al total en $.
        if (!prodId || cantidad === 0) return;
        const cat = catalogoProductos[prodId] || {};
        const marca = cat.marca || '';
        const nom = cat.nombre || det.producto_nombre || '';
        if (!cli.productos[prodId]) cli.productos[prodId] = { id: prodId, nombre: nom, codigo: cat.codigo || '', marca, cantidad: 0, total: 0 };
        cli.productos[prodId].nombre = nom;
        cli.productos[prodId].cantidad += cantidad;
        cli.productos[prodId].total += base;
        // Desglose exacto por año y mes para gráficos mensuales por producto
        const pmKey = `${anioDoc}-${mes}-${prodId}`;
        if (!cli.productosPorMes) cli.productosPorMes = {};
        if (!cli.productosPorMes[pmKey]) cli.productosPorMes[pmKey] = { anio: anioDoc, mes, id: prodId, nombre: nom, marca, cantidad: 0, total: 0 };
        cli.productosPorMes[pmKey].cantidad += cantidad;
        cli.productosPorMes[pmKey].total += base;
        if (marca) {
          cli.marcas[marca] = (cli.marcas[marca] || 0) + base;
          // Desglose exacto por año y mes (sin necesidad de ratio en el frontend)
          const mkKey = `${anioDoc}-${marca}`;
          if (!cli.marcasPorAnio) cli.marcasPorAnio = {};
          if (!cli.marcasPorAnio[mkKey]) cli.marcasPorAnio[mkKey] = { anio: anioDoc, marca, total: 0 };
          cli.marcasPorAnio[mkKey].total += base;
          const mkMesKey = `${anioDoc}-${mes}-${marca}`;
          if (!cli.marcasPorMes) cli.marcasPorMes = {};
          if (!cli.marcasPorMes[mkMesKey]) cli.marcasPorMes[mkMesKey] = { anio: anioDoc, mes, marca, total: 0 };
          cli.marcasPorMes[mkMesKey].total += base;
        }
      });
    });
    nextUrl = data.next || null;
    paginas++;
  }
  const resultado = {};
  Object.values(vendedores).forEach(vend => {
    const listaCli = Object.values(vend.clientes).map(cli => ({
      id: cli.id, nombre: cli.nombre, ruc: cli.ruc,
      telefono: cli.telefono || '',
      direccion: cli.direccion || '',
      total: Math.round(cli.total * 100) / 100,
      subtotal: Math.round(cli.subtotal * 100) / 100,
      saldo: Math.round((cli.saldo || 0) * 100) / 100,
      num_compras: cli.num_compras, provincia: cli.provincia,
      marcas: Object.entries(cli.marcas).map(([m,t]) => ({ marca: m, total: Math.round(t*100)/100 })).sort((a,b) => b.total-a.total),
      marcas_anio: Object.values(cli.marcasPorAnio||{}).map(x => ({ anio: x.anio, marca: x.marca, total: Math.round(x.total*100)/100 })),
      marcas_mes: Object.values(cli.marcasPorMes||{}).map(x => ({ anio: x.anio, mes: x.mes, marca: x.marca, total: Math.round(x.total*100)/100 })),
      productos: Object.values(cli.productos).map(p => ({ id: p.id, nombre: p.nombre, codigo: p.codigo, marca: p.marca, cantidad: Math.round(p.cantidad), total: Math.round(p.total*100)/100 })).sort((a,b) => b.cantidad-a.cantidad),
      productos_mes: Object.values(cli.productosPorMes||{}).map(x => ({ anio: x.anio, mes: x.mes, id: x.id, nombre: x.nombre, marca: x.marca, cantidad: Math.round(x.cantidad*100)/100, total: Math.round(x.total*100)/100 })),
      frecuencia: Object.values(cli.frecuencia).map(f => ({ anio: f.anio, mes: f.mes, total: Math.round(f.total*100)/100, subtotal: Math.round(f.subtotal*100)/100, compras: f.compras, saldo: Math.round((f.saldo||0)*100)/100 })).sort((a,b) => a.anio!==b.anio ? a.anio-b.anio : a.mes-b.mes),
      frecuencia_dia: Object.values(cli.frecuenciaPorDia||{}).map(f => ({ anio: f.anio, mes: f.mes, dia: f.dia, total: Math.round(f.total*100)/100, subtotal: Math.round(f.subtotal*100)/100, compras: f.compras }))
    })).sort((a,b) => b.total-a.total);
    // Acumular (no sobreescribir): una vendedora puede aparecer con su id real y con
    // el id sintético 'reasig::' — ambos grupos se fusionan bajo el mismo nombre
    if (!resultado[vend.nombre]) resultado[vend.nombre] = [];
    resultado[vend.nombre].push(...listaCli);
  });
  Object.keys(resultado).forEach(k => resultado[k].sort((a,b) => b.total - a.total));
  console.log(`Generación completa. Duplicados omitidos: ${duplicadosOmitidos}`);
  return resultado;
}

function nowEC() {
  // Retorna un Date ajustado a la hora actual de Ecuador (UTC-5)
  return new Date(new Date().toLocaleString('en-US', { timeZone: 'America/Guayaquil' }));
}

function fmtDateEC(d) {
  // Siempre usar hora de Ecuador (UTC-5) independientemente del timezone del servidor
  const ecDate = new Date(d.toLocaleString('en-US', { timeZone: 'America/Guayaquil' }));
  const dd = String(ecDate.getDate()).padStart(2,'0');
  const mm = String(ecDate.getMonth()+1).padStart(2,'0');
  const yyyy = ecDate.getFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

// ─── INVENTARIO: parseo del Excel "Reporte de Saldos de Inventario por Bodega" ──
// Lee SKU (columna 'Código'), suma 'Bodega POS' + 'BODEGA CASA', e ignora el resto
// de bodegas/personas. Hace match contra catalogoProductos por código (SKU corto),
// que ya viene poblado desde la API de productos de Contifico (p.codigo).
function parsearExcelInventario(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const filas = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  // Fecha de corte: buscar en las primeras filas una celda que diga "Fecha de Corte: YYYY-MM-DD"
  let fechaCorte = null;
  for (let i = 0; i < Math.min(6, filas.length); i++) {
    const celda = (filas[i] || []).find(c => typeof c === 'string' && c.includes('Fecha de Corte'));
    if (celda) {
      const m = /(\d{4}-\d{2}-\d{2})/.exec(celda);
      if (m) fechaCorte = m[1];
    }
  }
  if (!fechaCorte) fechaCorte = fmtDateEC(nowEC()).split('/').reverse().join('-'); // fallback: hoy

  // Encontrar la fila de encabezados: la que contiene 'Código' y 'Producto'
  let filaEncabezado = -1;
  for (let i = 0; i < Math.min(15, filas.length); i++) {
    const fila = filas[i] || [];
    if (fila.includes('Código') && fila.includes('Producto')) { filaEncabezado = i; break; }
  }
  if (filaEncabezado === -1) throw new Error('No se encontró la fila de encabezados (Código/Producto) en el Excel');

  const encabezados = filas[filaEncabezado];
  const idxCodigo = encabezados.indexOf('Código');
  const idxProducto = encabezados.indexOf('Producto');
  const idxMarca = encabezados.indexOf('Marca');
  const idxPOS = encabezados.indexOf('Bodega POS');
  const idxCasa = encabezados.findIndex(h => (h||'').toString().toUpperCase().trim() === 'BODEGA CASA');
  if (idxCodigo === -1) throw new Error('No se encontró la columna Código');
  if (idxPOS === -1 && idxCasa === -1) throw new Error('No se encontraron las columnas Bodega POS / BODEGA CASA');

  const filasProducto = [];
  for (let i = filaEncabezado + 1; i < filas.length; i++) {
    const fila = filas[i];
    if (!fila || fila[idxCodigo] === null || fila[idxCodigo] === undefined || fila[idxCodigo] === '') continue; // fila de totales u otra vacía
    const sku = String(fila[idxCodigo]).trim();
    const nombre = idxProducto !== -1 ? (fila[idxProducto]||'').toString().trim() : '';
    const marca = idxMarca !== -1 ? (fila[idxMarca]||'').toString().trim().toUpperCase() : '';
    const cantPOS = idxPOS !== -1 ? (parseFloat(fila[idxPOS]) || 0) : 0;
    const cantCasa = idxCasa !== -1 ? (parseFloat(fila[idxCasa]) || 0) : 0;
    filasProducto.push({ sku, nombre, marca, cantidad: cantPOS + cantCasa });
  }
  return { fechaCorte, filasProducto };
}

// Resuelve cada fila del Excel (por SKU) contra catalogoProductos (por p.codigo),
// devolviendo { productos: { [producto_id]: {cantidad, sku, nombre, marca} }, sinMatch: [...] }
function resolverInventarioContraCatalogo(filasProducto) {
  const skuAProductoId = {};
  Object.entries(catalogoProductos).forEach(([id, info]) => {
    const cod = (info.codigo||'').trim();
    if (cod) skuAProductoId[cod] = id;
  });
  const productos = {};
  const sinMatch = [];
  filasProducto.forEach(f => {
    const prodId = skuAProductoId[f.sku];
    if (prodId) {
      productos[prodId] = { cantidad: f.cantidad, sku: f.sku, nombre: f.nombre, marca: f.marca };
    } else {
      sinMatch.push(f);
    }
  });
  return { productos, sinMatch };
}

// Rotación mensual promedio.
//
// Por defecto usa los últimos meses CERRADOS, pero puede incluir el mes en curso
// proyectado a mes completo (regla de tres sobre los días transcurridos). Esto último
// hace falta para decidir promociones a mitad de mes: sin ello, a fines de agosto la
// rotación seguía mirando mayo, junio y julio, ignorando por completo lo que estaba
// pasando ahora — justo lo que cambia cuando se ajustan precios o entra una línea nueva.
//
// La proyección solo se aplica después del día 8: antes, dos o tres días de ventas
// multiplicados por diez producen cifras disparatadas.
// Rotación para decidir el MÍNIMO de bodega. Se mide contra hoy e incluye el mes en
// curso proyectado a mes completo. Sin esto, un producto que empezó a venderse este mes
// aparecía con rotación casi cero: la CREMA ANTI-IMPERFECCIONES llevaba 81 unidades
// vendidas en noviembre y el panel le calculaba un mínimo de 1, porque solo miraba los
// meses cerrados (1 unidad en octubre, nada en agosto ni septiembre).
function rotacionParaBodegas(){
  const hoy = new Date().toLocaleDateString('en-CA', { timeZone: 'America/Guayaquil' });
  return calcularRotacionMensual(hoy, { incluirMesActual: true });
}

function calcularRotacionMensual(fechaCorte, opciones) {
  opciones = opciones || {};
  const nMeses = [2,3,4,6].includes(parseInt(opciones.meses)) ? parseInt(opciones.meses) : 3;
  const incluirActual = !!opciones.incluirMesActual;
  const [anioCorte, mesCorte] = fechaCorte.split('-').map(Number);

  const hoyEcR = nowEC();
  const esMesEnCursoElCorte = (hoyEcR.getFullYear() === anioCorte && (hoyEcR.getMonth()+1) === mesCorte);
  const diaHoy = hoyEcR.getDate();
  const diasDelMes = new Date(anioCorte, mesCorte, 0).getDate();
  // Factor de la regla de tres: cuánto representaría el mes completo al ritmo actual
  const factorProyeccion = (diaHoy >= 8 ? diasDelMes / diaHoy : null);
  const usarActual = incluirActual && esMesEnCursoElCorte && factorProyeccion !== null;

  // Meses cerrados anteriores. Si se incluye el mes en curso, ocupa uno de los espacios.
  const cerrados = [];
  let a = anioCorte, m = mesCorte;
  for (let i = 0; i < (usarActual ? nMeses - 1 : nMeses); i++) {
    m -= 1;
    if (m === 0) { m = 12; a -= 1; }
    cerrados.push({ anio: a, mes: m });
  }

  const acumulado = {};
  Object.values(DATA_CACHE||{}).forEach(clientes => {
    (clientes||[]).forEach(cli => {
      (cli.productos_mes||[]).forEach(pm => {
        const key = pm.id || pm.nombre;
        if (cerrados.some(x => x.anio===pm.anio && x.mes===pm.mes)) {
          acumulado[key] = (acumulado[key]||0) + (pm.cantidad||0);
        } else if (usarActual && pm.anio===anioCorte && pm.mes===mesCorte) {
          acumulado[key] = (acumulado[key]||0) + (pm.cantidad||0) * factorProyeccion;
        }
      });
    });
  });

  const divisor = usarActual ? nMeses : cerrados.length;
  const rotacion = {};
  Object.entries(acumulado).forEach(([id, total]) => { rotacion[id] = total / divisor; });
  console.log(`Rotación: ${cerrados.map(x=>x.mes+'/'+x.anio).join(', ')}`
    + (usarActual ? ` + ${mesCorte}/${anioCorte} proyectado (día ${diaHoy} de ${diasDelMes}, ×${factorProyeccion.toFixed(2)})` : '')
    + ` · promedio de ${divisor}`);
  rotacion.__meta = { meses: divisor, incluye_mes_actual: usarActual,
    factor: usarActual ? Math.round(factorProyeccion*100)/100 : null, dia: diaHoy, dias_mes: diasDelMes };
  return rotacion;
}

// Mínimo de seguridad y umbral de alerta amarilla, por marca (en meses de cobertura)
const INVENTARIO_REGLAS_MARCA = {
  'BIOSKIN':   { minimo: 1, amarillo: 1.5 },
  'ZIAJA':     { minimo: 3, amarillo: 4 },
  'ZIAJA PRO': { minimo: 3, amarillo: 4 },
  'ERAYBA':    { minimo: 3, amarillo: 4 }
};

function calcularSemaforo(marca, coberturaMeses) {
  const reglas = INVENTARIO_REGLAS_MARCA[marca] || { minimo: 3, amarillo: 4 };
  if (coberturaMeses < reglas.minimo) return 'rojo';
  if (coberturaMeses < reglas.amarillo) return 'amarillo';
  return 'verde';
}

// Construye la lista completa de inventario por marca: todos los productos del catálogo
// de esa marca, con su inventario actual (0 si no está en el Excel cargado), rotación
// mensual, cobertura en meses, y semáforo.
function construirInventarioPorMarca(marcaFiltro, opciones) {
  if (!INVENTARIO_CACHE) return { fecha_corte: null, productos: [] };
  opciones = opciones || {};
  // La rotación se mide contra HOY cuando se pide incluir el mes en curso: el Excel de
  // inventario puede tener una fecha de corte anterior y no debe fijar el calendario.
  const refFecha = opciones.incluirMesActual
    ? new Date().toLocaleDateString('en-CA',{timeZone:'America/Guayaquil'})
    : INVENTARIO_CACHE.fecha_corte;
  const rotacion = calcularRotacionMensual(refFecha, opciones);
  const meta = rotacion.__meta || {};

  // Meses que se muestran como columnas de ventas: los cerrados del cálculo, y si se
  // incluye el mes en curso, ese va al final marcado como proyectado.
  const [anioCorte, mesCorte] = refFecha.split('-').map(Number);
  const nCols = meta.meses || 3;
  const meses3 = [];
  let a = anioCorte, m = mesCorte;
  const cerradosAMostrar = meta.incluye_mes_actual ? nCols - 1 : nCols;
  for(let i = 0; i < cerradosAMostrar; i++){
    m -= 1; if(m === 0){ m = 12; a -= 1; }
    meses3.unshift({ anio: a, mes: m }); // orden cronológico
  }
  if (meta.incluye_mes_actual) meses3.push({ anio: anioCorte, mes: mesCorte, enCurso: true });

  // Acumular ventas por producto por mes
  const ventasMes = {}; // { prodId: { 'anio-mes': cantidad } }
  Object.values(DATA_CACHE||{}).forEach(clientes => {
    (clientes||[]).forEach(cli => {
      (cli.productos_mes||[]).forEach(pm => {
        if(!meses3.some(x => x.anio===pm.anio && x.mes===pm.mes)) return;
        const key = pm.id || pm.nombre;
        if(!ventasMes[key]) ventasMes[key] = {};
        const mk = `${pm.anio}-${pm.mes}`;
        ventasMes[key][mk] = (ventasMes[key][mk]||0) + (pm.cantidad||0);
      });
    });
  });

  const MESES_LABEL = ['','Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];

  const productosDelCatalogo = Object.entries(catalogoProductos)
    .filter(([id, info]) => (info.marca||'').toUpperCase() === marcaFiltro)
    .filter(([id, info]) => !(info.nombre||'').trim().toUpperCase().startsWith('PROMO'))
    .filter(([id, info]) => !(info.nombre||'').trim().toUpperCase().startsWith('LÍNEA') && !(info.nombre||'').trim().toUpperCase().startsWith('LINEA'))
    .filter(([id, info]) => !/\bKITS?\b/.test((info.nombre||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase()));

  const lista = productosDelCatalogo.map(([id, info]) => {
    const inv = INVENTARIO_CACHE.productos[id];
    const stock = inv ? inv.cantidad : 0;
    const rotacionMensual = rotacion[id] || 0;
    const cobertura = rotacionMensual > 0 ? stock / rotacionMensual : (stock > 0 ? 99 : 0);
    const necesidad12Meses = (rotacionMensual * 12) - stock;

    // Ventas de cada uno de los 3 meses cerrados
    const vm = ventasMes[id] || {};
    const ventas3 = meses3.map(x => ({
      label: MESES_LABEL[x.mes] + (x.enCurso ? '*' : ''),
      en_curso: !!x.enCurso,
      cantidad: Math.round(vm[`${x.anio}-${x.mes}`] || 0)
    }));

    return {
      id,
      sku: info.codigo || (inv ? inv.sku : ''),
      nombre: info.nombre,
      marca: marcaFiltro,
      stock: Math.round(stock*100)/100,
      rotacion_mensual: Math.round(rotacionMensual*100)/100,
      cobertura_meses: Math.round(cobertura*10)/10,
      necesidad_12_meses: Math.round(necesidad12Meses),
      semaforo: calcularSemaforo(marcaFiltro, cobertura),
      ventas3
    };
  }).sort((a,b) => a.cobertura_meses - b.cobertura_meses);

  return { fecha_corte: INVENTARIO_CACHE.fecha_corte, productos: lista,
    meses3labels: meses3.map(x=>MESES_LABEL[x.mes] + (x.enCurso ? '*' : '')),
    rotacion_meta: meta };
}

async function sincronizarHoy() {
  if (cache.sincronizando) return;
  cache.sincronizando = true;
  try {
    const now = nowEC();
    const fecha = fmtDateEC(now);
    const url = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${fecha}&fecha_final=${fecha}&page_size=100`;
    console.log('Sincronizando v2:', url);
    let todos = [];
    let nextUrl = url;
    let paginas = 0;
    while (nextUrl && paginas < 20) {
      const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      const data = await resp.json();
      todos = todos.concat(data.results || []);
      nextUrl = data.next || null;
      paginas++;
      console.log(`Página ${paginas}: ${(data.results||[]).length} docs, total: ${todos.length}`);
    }
    const clientes = todos.filter(d => d.tipo_registro === 'CLI' && !d.anulado && !esNotaCredito(d) && !noEsVenta(d));
    // Notas de crédito del día — se restan en los gráficos (mismo neteo que la regeneración)
    cache.nc_documentos = todos.filter(d => d.tipo_registro === 'CLI' && !d.anulado && esNotaCredito(d));
    // Agregar cliente_nombre directo desde el objeto cliente
    clientes.forEach(d => {
      d.cliente_nombre = d.cliente?.razon_social || d.cliente?.nombre_comercial || d.persona_id || '—';
    });
    cache.documentos = clientes;
    cache.ultima_sync = new Date().toISOString();
    console.log(`✓ Sync: ${clientes.length} facturas de clientes hoy`);

    // Guardar el detalle de cada factura en la BD para tener historial real consultable
    // por fecha (la tabla en memoria `cache.documentos` se sobreescribe cada hora, así
    // que sin esto perderíamos el detalle de días anteriores al pasar la medianoche).
    try {
      for (const d of clientes) {
        const vendNom = d.vendedor?.razon_social || d.vendedor?.nombre || 'Sin asignar';
        await pool.query(
          `INSERT INTO facturas_detalle(documento_id, fecha, documento, cliente_nombre, vendedor_nombre, subtotal, total, cedula_ruc)
           VALUES($1,$2,$3,$4,$5,$6,$7,$8)
           ON CONFLICT (documento_id, fecha) DO UPDATE SET
             documento=$3, cliente_nombre=$4, vendedor_nombre=$5, subtotal=$6, total=$7, cedula_ruc=$8, actualizado_at=NOW()`,
          [
            String(d.id || d.documento),
            fechaParaSQL(fecha), // fecha en formato YYYY-MM-DD
            d.documento || '',
            d.cliente_nombre || '—',
            vendNom,
            parseFloat(d.subtotal || (d.total/1.15) || 0),
            parseFloat(d.total || 0),
            String(d.cliente?.cedula || d.cliente?.ruc || d.cliente?.identificacion || '').replace(/\D/g,'') || null
          ]
        );
      }
    } catch(eDb) {
      console.error('Error guardando facturas_detalle:', eDb.message);
    }
  } catch(e) {
    console.error('Error sync:', e.message);
  }
  cache.sincronizando = false;
}

// Correo que recibe la clienta con su número de guía.
// Enlace directo al rastreo de Servientrega con la guía ya cargada: la clienta
// abre el link y ve el estado del paquete sin tener que copiar ni escribir nada.
function urlRastreo(guia){
  const g = String(guia||'').trim().replace(/[^A-Za-z0-9]/g, '');
  return 'https://www.servientrega.com.ec/Tracking/?guia=' + encodeURIComponent(g) + '&tipo=GUIA';
}

// Versión en texto plano del mismo correo. Enviar solo HTML es una de las señales que
// más pesa en los filtros de spam: los correos legítimos casi siempre llevan las dos.
function textoCorreoGuia(nombre, guia, ciudad){
  return [
    'Hola ' + nombre + ',',
    '',
    'Tu pedido ya salió de nuestra oficina y está en camino' + (ciudad ? ' hacia ' + ciudad : '') + '.',
    '',
    'Número de guía (Servientrega): ' + guia,
    'Rastrea tu envío aquí: ' + urlRastreo(guia),
    '',
    'El enlace abre el rastreo con tu guía ya cargada, no tienes que escribir nada.',
    '',
    'Gracias por confiar en nosotros. Cualquier novedad con tu pedido, responde a este correo.',
    '',
    'Corporación Cosétika S.A.S.'
  ].join('\n');
}

function plantillaCorreoGuia(nombre, guia, ciudad){
  const esc = v => String(v==null?'':v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  const link = urlRastreo(guia);
  const linkAttr = link.replace(/&/g, '&amp;');   // válido dentro de href
  return `<!DOCTYPE html><html lang="es"><body style="margin:0;padding:0;background:#f6f3ef;font-family:'Helvetica Neue',Helvetica,Arial,sans-serif">
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f6f3ef;padding:28px 12px">
    <tr><td align="center">
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:520px;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 2px 14px rgba(0,0,0,0.06)">
        <tr><td style="background:#1a1108;padding:22px 26px;text-align:center">
          <div style="color:#ffffff;font-size:22px;font-weight:800;letter-spacing:6px">COSÉTIKA</div>
        </td></tr>
        <tr><td style="padding:28px 26px 8px">
          <p style="margin:0 0 14px;font-size:16px;color:#2b2118">Hola ${esc(nombre)},</p>
          <p style="margin:0 0 20px;font-size:14px;line-height:1.6;color:#5b5248">
            Tu pedido ya salió de nuestra oficina y está en camino${ciudad ? ' hacia ' + esc(ciudad) : ''}.
            Puedes seguirlo con este número de guía:
          </p>
          <div style="background:#faf7f4;border:1px solid #e7dccd;border-radius:11px;padding:18px;text-align:center;margin-bottom:20px">
            <div style="font-size:10px;letter-spacing:2px;text-transform:uppercase;color:#8b8177;margin-bottom:6px">Número de guía · Servientrega</div>
            <div style="font-size:26px;font-weight:800;color:#8a5a3b;letter-spacing:1px">${esc(guia)}</div>
          </div>
          <table role="presentation" cellpadding="0" cellspacing="0" width="100%" style="margin:0 0 18px">
            <tr><td align="center">
              <a href="${linkAttr}" target="_blank" style="display:inline-block;background:#8a5a3b;color:#ffffff;text-decoration:none;font-size:15px;font-weight:700;letter-spacing:0.5px;padding:15px 34px;border-radius:10px">RASTREAR MI PEDIDO</a>
            </td></tr>
          </table>
          <p style="margin:0 0 22px;font-size:13px;line-height:1.6;color:#8b8177;text-align:center">
            El botón abre el rastreo con tu guía ya cargada, no tienes que escribir nada.<br>
            Si no te funciona, copia este enlace: <a href="${linkAttr}" style="color:#8a5a3b">${link}</a>
          </p>
          <p style="margin:0 0 6px;font-size:14px;line-height:1.6;color:#5b5248">
            Gracias por confiar en nosotros. Cualquier novedad con tu pedido, respóndenos este correo.
          </p>
        </td></tr>
        <tr><td style="padding:18px 26px 26px;border-top:1px solid #f0eae3;text-align:center">
          <div style="font-size:12px;color:#8b8177">Corporación Cosétika S.A.S.</div>
        </td></tr>
      </table>
    </td></tr>
  </table>
</body></html>`;
}

// ─── CARTERA POR COBRAR (en vivo desde Contifico) ─────────────────────────────────
// Suma el saldo pendiente de las facturas y separa lo vencido de lo que aún está en plazo,
// usando los días de crédito de cada clienta. Se refresca dos veces al día.
let CARTERA = { total:0, vencida:0, por_vencer:0, docs:0, clientes:[], vencimientos:[], at:null, error:null };
let CARTERA_EN_CURSO = false;
// Trabajo masivo de reasignación en Contifico (vista previa o aplicación de un Excel).
// Vive fuera de la petición porque con cientos de clientas tarda minutos.
let ASIG_JOB = { enCurso:false, modo:null, archivo:'', total:0, hechos:0, filas:[], detenido:null, inicio:null, fin:null };
// Avance del barrido en curso, para poder decirle al panel que está trabajando
// y cuánto lleva, en vez de un «actualizando…» que no se sabe si avanza.
let CARTERA_PROGRESO = { inicio: 0, paginas: 0, facturas: 0 };
// ─── COMPORTAMIENTO DE PAGO ───────────────────────────────────────────────────────
// Guarda la foto diaria del saldo de cada factura. Una factura que ayer tenía saldo y
// hoy ya no, se pagó entre ayer y hoy: esa es la fecha de pago.
//
// Las facturas que ya estaban pagadas la primera vez que las vemos entran marcadas como
// NO medibles, porque no sabemos cuándo se pagaron y meterlas al promedio lo falsearía.
function fmtISO_EC(d){
  return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0');
}

async function registrarFotoDePagos(docs, hoyISO){
  if (!Array.isArray(docs) || !docs.length) return { pendientes: 0, pagadas_hoy: 0 };
  const pendientes = docs.filter(d => d.pendiente);
  const pagadas    = docs.filter(d => !d.pendiente);

  // 1) Facturas CON saldo: se registran o se refrescan, y queda anotado el primer día
  //    que las vimos pendientes. Ese "primer día" es lo que después permite afirmar
  //    que el paso a cero fue un pago y no simplemente que empezamos a mirar tarde.
  for (let i = 0; i < pendientes.length; i += 200) {
    const lote = pendientes.slice(i, i + 200);
    const vals = [], params = [];
    lote.forEach((d, j) => {
      const b = j * 8;
      vals.push(`($${b+1},$${b+2},$${b+3},$${b+4},$${b+5}::date,$${b+6},$${b+7},$${b+8}::date,NULL,NULL,true,NOW())`);
      params.push(d.id, d.ident, String(d.nombre).substring(0,300), d.documento, d.emision, d.dias, d.total, hoyISO);
    });
    await pool.query(`
      INSERT INTO facturas_pago
        (documento_id, identificacion, cliente, documento, fecha_emision, dias_credito, total,
         visto_pendiente_at, pagado_at, dias_en_pagar, medible, actualizado)
      VALUES ${vals.join(',')}
      ON CONFLICT (documento_id) DO UPDATE SET
        identificacion = EXCLUDED.identificacion,
        cliente        = EXCLUDED.cliente,
        total          = EXCLUDED.total,
        dias_credito   = EXCLUDED.dias_credito,
        visto_pendiente_at = COALESCE(facturas_pago.visto_pendiente_at, EXCLUDED.visto_pendiente_at),
        medible        = true,
        actualizado    = NOW()`, params);
  }

  // 2) Facturas SIN saldo que nunca habíamos visto: se anotan como NO medibles. Ya estaban
  //    pagadas antes de que empezáramos a mirar, así que no sabemos cuánto se demoraron y
  //    meterlas al promedio lo falsearía.
  for (let i = 0; i < pagadas.length; i += 200) {
    const lote = pagadas.slice(i, i + 200);
    const vals = [], params = [];
    lote.forEach((d, j) => {
      const b = j * 7;
      vals.push(`($${b+1},$${b+2},$${b+3},$${b+4},$${b+5}::date,$${b+6},$${b+7},NULL,NULL,NULL,false,NOW())`);
      params.push(d.id, d.ident, String(d.nombre).substring(0,300), d.documento, d.emision, d.dias, d.total);
    });
    await pool.query(`
      INSERT INTO facturas_pago
        (documento_id, identificacion, cliente, documento, fecha_emision, dias_credito, total,
         visto_pendiente_at, pagado_at, dias_en_pagar, medible, actualizado)
      VALUES ${vals.join(',')}
      ON CONFLICT (documento_id) DO NOTHING`, params);
  }

  // 3) El pago propiamente dicho: las que ayer tenían saldo y hoy ya no.
  //    La condición visto_pendiente_at IS NOT NULL es la que impide contar como "pagada hoy"
  //    una factura que ya venía pagada de antes.
  let pagadasHoy = 0;
  const ids = pagadas.map(d => d.id);
  for (let i = 0; i < ids.length; i += 500) {
    const r = await pool.query(`
      UPDATE facturas_pago
         SET pagado_at = $1::date,
             dias_en_pagar = ($1::date - fecha_emision),
             actualizado = NOW()
       WHERE documento_id = ANY($2::varchar[])
         AND visto_pendiente_at IS NOT NULL
         AND pagado_at IS NULL
      RETURNING documento_id`, [hoyISO, ids.slice(i, i + 500)]);
    pagadasHoy += r.rowCount;
  }
  if (pagadasHoy) console.log(`💵 Pagos detectados: ${pagadasHoy} factura(s) pasaron a saldo cero`);
  return { pendientes: pendientes.length, pagadas_hoy: pagadasHoy };
}

// Resumen por clienta: cuánto se demora en pagar y con qué semáforo.
// Verde hasta 5 días de gracia · naranja hasta 10 · rojo de ahí en adelante.
const PAGO_GRACIA_VERDE = 5, PAGO_GRACIA_NARANJA = 10;
let PAGOS_RESUMEN = { at: null, mapa: {} };

async function resumenComportamientoPago(){
  const r = await pool.query(`
    SELECT identificacion,
           MAX(cliente) AS cliente,
           COUNT(*) FILTER (WHERE pagado_at IS NOT NULL) AS pagadas,
           ROUND(AVG(dias_en_pagar) FILTER (WHERE pagado_at IS NOT NULL))::int AS dias_promedio,
           MAX(dias_en_pagar) FILTER (WHERE pagado_at IS NOT NULL) AS dias_max,
           ROUND(AVG(dias_credito))::int AS plazo,
           COUNT(*) FILTER (WHERE pagado_at IS NOT NULL AND dias_en_pagar > dias_credito + $1) AS tarde,
           COUNT(*) FILTER (WHERE pagado_at IS NULL AND visto_pendiente_at IS NOT NULL) AS pendientes,
           MAX(pagado_at) AS ultimo_pago
    FROM facturas_pago
    WHERE identificacion IS NOT NULL AND identificacion <> ''
    GROUP BY identificacion`, [PAGO_GRACIA_VERDE]);

  const mapa = {};
  r.rows.forEach(x => {
    const pagadas = parseInt(x.pagadas) || 0;
    if (!pagadas) return;                       // sin ninguna factura medida, no hay dato
    const plazo = parseInt(x.plazo) || 30;
    const prom = parseInt(x.dias_promedio) || 0;
    const atraso = prom - plazo;
    const color = atraso <= PAGO_GRACIA_VERDE ? 'verde'
                : atraso <= PAGO_GRACIA_NARANJA ? 'naranja' : 'rojo';
    const info = {
      dias_promedio: prom, dias_max: parseInt(x.dias_max) || prom, plazo,
      atraso_promedio: atraso, pagadas, tarde: parseInt(x.tarde) || 0,
      pendientes: parseInt(x.pendientes) || 0,
      ultimo_pago: x.ultimo_pago ? String(x.ultimo_pago).substring(0,10) : null,
      color, cliente: x.cliente
    };
    const d = String(x.identificacion).replace(/\D/g,'');
    if (d) { mapa[d] = info; if (d.length === 13) mapa[d.substring(0,10)] = info; }
  });
  PAGOS_RESUMEN = { at: new Date().toISOString(), mapa };
  return PAGOS_RESUMEN;
}

async function sincronizarCartera(){
  if (!API_KEY) return;
  if (CARTERA_EN_CURSO) return;      // evita que dos peticiones disparen el mismo barrido
  CARTERA_EN_CURSO = true;
  CARTERA_PROGRESO = { inicio: Date.now(), paginas: 0, facturas: 0 };
  try {
    const hoyK = nowEC();
    // Contifico reporta TODA la cartera pendiente, sin importar la antigüedad. Con una
    // ventana de 6 meses las facturas viejas quedaban fuera y el total no cuadraba.
    // 6 meses cubre hasta ~150 días de atraso, que es donde está el 98% de la cartera.
    // Se puede subir con CARTERA_MESES en Railway si el total deja de cuadrar con Contifico.
    const MESES_CARTERA = Math.max(3, parseInt(process.env.CARTERA_MESES) || 6);
    const desdeD = new Date(hoyK); desdeD.setMonth(desdeD.getMonth() - MESES_CARTERA);
    const desde = fmtDateEC(desdeD), hasta = fmtDateEC(hoyK);
    // El día se da por cerrado a esta hora: a partir de ahí, lo que vencía hoy ya no se
    // cuenta como "por cobrar hoy" sino como vencido, y sale del calendario de caja.
    const HORA_CIERRE = Math.min(23, Math.max(0, parseInt(process.env.CARTERA_CIERRE_HORA) || 18));
    const diaCerrado = hoyK.getHours() >= HORA_CIERRE;
    const antig = { por_vencer:0, d1_30:0, d31_60:0, d61_90:0, d91_120:0, d120_mas:0 };
    let url = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desde}&fecha_final=${hasta}&page_size=100`;
    let pg = 0; const vistos = new Set(); const porCliente = {}; const porDia = {};
    const paraPagos = [];   // foto del saldo de cada factura, para medir días de pago
    let total = 0, vencida = 0, docs = 0;
    let fallos = 0;
    while (url && pg < 400) {
      // Contifico limita las peticiones seguidas. Antes se hacía `if (!r.ok) break;` y el
      // barrido se rendía en la primera página estrangulada, dejando la cartera con una
      // fracción del total. Ahora se reintenta con espera creciente y solo se abandona
      // después de tres intentos fallidos sobre la MISMA página.
      let d = null;
      for (let intento = 0; intento < 3 && !d; intento++) {
        if (intento) await new Promise(res => setTimeout(res, [0, 2000, 6000][intento]));
        try {
          const r = await fetch(url, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
          if (r.ok) d = await r.json();
          else { fallos++; console.log(`Cartera: página ${pg+1} devolvió HTTP ${r.status} (intento ${intento+1})`); }
        } catch(e) { fallos++; console.log(`Cartera: error de red en página ${pg+1}: ${e.message}`); }
      }
      if (!d) { console.error(`✗ Cartera incompleta: la página ${pg+1} falló tres veces`); break; }
      (d.results || []).forEach(doc => {
        if (doc.tipo_registro !== 'CLI' || doc.anulado || noEsVenta(doc) || esNotaCredito(doc)) return;
        const k = doc.id || doc.documento;
        if (vistos.has(k)) return; vistos.add(k);
        const saldo = parseFloat(doc.saldo || 0);
        const ident = String((doc.cliente && (doc.cliente.ruc || doc.cliente.cedula)) || '').replace(/\D/g,'');
        if (ident === '1793143660001') return;   // autoconsumo
        const info = ident ? (CREDITO_CACHE[ident] || (ident.length===13?CREDITO_CACHE[ident.substring(0,10)]:null)) : null;
        // Foto del saldo de TODAS las facturas, pagadas o no: así se puede detectar el día
        // en que una pasa de tener saldo a cero, que es el día en que la clienta pagó.
        if (ident) {
          const fe0 = String(doc.fecha_emision || '').split('/');
          if (fe0.length === 3) {
            paraPagos.push({
              id: String(k), ident,
              nombre: (doc.cliente && (doc.cliente.razon_social || doc.cliente.nombre_comercial)) || '—',
              documento: String(doc.documento || '').substring(0,60),
              emision: `${fe0[2]}-${fe0[1]}-${fe0[0]}`,
              dias: (info && info.dias > 0) ? info.dias : 30,
              total: parseFloat(doc.total || 0),
              pendiente: saldo > 0.01
            });
          }
        }
        if (!(saldo > 0.01)) return;
        // Regla del negocio: toda clienta con crédito paga a 30 días. Si Contifico tiene un
        // plazo distinto para alguien, manda el de Contifico.
        const dias = (info && info.dias > 0) ? info.dias : 30;
        const fe = String(doc.fecha_emision || '').split('/');
        const fEmis = fe.length===3 ? new Date(parseInt(fe[2]), parseInt(fe[1])-1, parseInt(fe[0])) : null;
        let estaVencida = false, diasAtraso = 0, claveVence = null;
        if (fEmis) {
          const vence = new Date(fEmis); vence.setDate(vence.getDate() + dias);
          const hoy0 = new Date(hoyK.getFullYear(), hoyK.getMonth(), hoyK.getDate());
          // Después de la hora de cierre, lo que vencía hoy ya cuenta como vencido
          const corte = new Date(hoy0); if (diaCerrado) corte.setDate(corte.getDate() + 1);
          if (vence < corte) { estaVencida = true; diasAtraso = Math.max(0, Math.round((hoy0 - vence)/86400000)); }
          claveVence = vence.getFullYear()+'-'+String(vence.getMonth()+1).padStart(2,'0')+'-'+String(vence.getDate()).padStart(2,'0');
          if (!estaVencida) {
            if (!porDia[claveVence]) porDia[claveVence] = { fecha: claveVence, monto: 0, docs: 0 };
            porDia[claveVence].monto += saldo; porDia[claveVence].docs++;
          }
        }
        // Tramos de antigüedad, para poder comparar contra el reporte de Contifico
        if (!estaVencida) antig.por_vencer += saldo;
        else if (diasAtraso <= 30) antig.d1_30 += saldo;
        else if (diasAtraso <= 60) antig.d31_60 += saldo;
        else if (diasAtraso <= 90) antig.d61_90 += saldo;
        else if (diasAtraso <= 120) antig.d91_120 += saldo;
        else antig.d120_mas += saldo;
        total += saldo; docs++;
        if (estaVencida) vencida += saldo;
        // Tramo de antigüedad de ESTA factura, con los mismos cortes que el reporte de
        // Contifico. Es lo que deja ver en CXC cuánto de lo que debe una clienta es
        // reciente y cuánto lleva meses parado.
        const tramo = !estaVencida ? 'por_vencer'
          : diasAtraso <= 30 ? 'd30' : diasAtraso <= 60 ? 'd60'
          : diasAtraso <= 90 ? 'd90' : diasAtraso <= 120 ? 'd120' : 'mas120';

        const nom = (doc.cliente && (doc.cliente.razon_social || doc.cliente.nombre_comercial)) || '—';
        if (!porCliente[nom]) porCliente[nom] = { nombre: nom, ident, total:0, vencido:0, docs:0, atraso:0,
          tramos: { por_vencer:0, d30:0, d60:0, d90:0, d120:0, mas120:0 }, facturas: [] };
        if (!porCliente[nom].ident && ident) porCliente[nom].ident = ident;
        porCliente[nom].total += saldo; porCliente[nom].docs++;
        porCliente[nom].tramos[tramo] += saldo;
        porCliente[nom].facturas.push({
          // Solo los 4 últimos dígitos: es como las identifica el equipo al cobrar
          doc: String(doc.documento || '').replace(/\D/g,'').slice(-4),
          emision: fe.length === 3 ? `${fe[2]}-${fe[1]}-${fe[0]}` : '',
          vence: claveVence || '',
          saldo, tramo, atraso: diasAtraso
        });
        if (estaVencida) { porCliente[nom].vencido += saldo; porCliente[nom].atraso = Math.max(porCliente[nom].atraso, diasAtraso); }
      });
      url = d.next || null; pg++;
      CARTERA_PROGRESO.paginas = pg; CARTERA_PROGRESO.facturas = docs;
      if (url) await new Promise(res => setTimeout(res, 200));   // respiro entre páginas
    }
    const r2 = x => Math.round(x*100)/100;
    CARTERA = {
      total: r2(total), vencida: r2(vencida), por_vencer: r2(total - vencida), docs,
      clientes: Object.values(porCliente).sort((a,b)=>b.total-a.total).slice(0,25)
        .map(c=>({ ...c, total:r2(c.total), vencido:r2(c.vencido) })),
      // Lista COMPLETA de quién debe y cuánto. Es la que alimenta el panel CXC: ahí cada
      // asesora necesita ver toda su cartera, no solo las 25 clientas más grandes.
      todos_clientes: Object.values(porCliente).sort((a,b)=>b.total-a.total)
        .map(c=>({ nombre:c.nombre, ident:c.ident||'', total:r2(c.total), vencido:r2(c.vencido),
                   docs:c.docs, atraso:c.atraso,
                   tramos: Object.fromEntries(Object.entries(c.tramos).map(([k,v])=>[k, r2(v)])),
                   facturas: c.facturas.sort((a,b)=>(a.vence||'').localeCompare(b.vence||''))
                     .map(f=>({ ...f, saldo: r2(f.saldo) })) })),
      // Calendario de vencimientos: qué se cobra cada día de aquí en adelante
      vencimientos: Object.values(porDia).sort((a,b)=>a.fecha.localeCompare(b.fecha))
        .map(d=>({ ...d, monto: r2(d.monto) })),
      antiguedad: {
        por_vencer: r2(antig.por_vencer), vencido_30: r2(antig.d1_30), vencido_60: r2(antig.d31_60),
        vencido_90: r2(antig.d61_90), vencido_120: r2(antig.d91_120), vencido_mas_120: r2(antig.d120_mas)
      },
      meses_leidos: MESES_CARTERA, dia_cerrado: diaCerrado, hora_cierre: HORA_CIERRE,
      paginas: pg, reintentos: fallos, completo: !url,
      at: new Date().toISOString(), error: null
    };
    // Persistir: tras un redeploy el panel muestra la última lectura conocida en vez de ceros
    try { await setConfigApp('cartera_cache', JSON.stringify(CARTERA)); } catch(e) {}
    try {
      await registrarFotoDePagos(paraPagos, fmtISO_EC(hoyK));
      await resumenComportamientoPago();
    } catch(e) { console.error('Pagos:', e.message); }
    console.log(`✓ Cartera: ${docs} facturas · total ${CARTERA.total} · vencida ${CARTERA.vencida} · ${pg} páginas · ${MESES_CARTERA} meses${fallos?' ('+fallos+' reintentos)':''}`);
    if (antig.d120_mas > 0) console.log(`  ⚠ Hay ${r2(antig.d120_mas)} con más de 120 días: si no cuadra con Contifico, sube CARTERA_MESES.`);
  } catch(e) { CARTERA.error = e.message; console.error('Error cartera:', e.message); }
  CARTERA_EN_CURSO = false;
}
// Al arrancar se recupera la última lectura guardada; el recálculo completo corre una vez
// al día (de madrugada) o cuando se pide a mano desde el panel.
setTimeout(async () => {
  try {
    const raw = await getConfigApp('cartera_cache', null);
    if (raw) { const c = JSON.parse(raw); if (c && c.at) { CARTERA = c; console.log(`✓ Cartera recuperada del caché: ${c.docs} facturas · ${c.at}`); } }
  } catch(e) {}
  if (!CARTERA.at) sincronizarCartera().catch(e=>console.error(e));
  try { await resumenComportamientoPago(); } catch(e) {}
}, 60 * 1000);
// Sincronización automática de la cartera: UNA VEZ AL DÍA, a las 08:30 de Ecuador, para
// que el panel CXC esté al día cuando el equipo empieza a llamar. Antes corría también a
// las 18:10; se quitó a pedido, así que la foto diaria de saldos —con la que se mide
// quién pagó y en cuántos días— se toma ahora por la mañana en vez de al cierre.
// Se puede volver a poner más de una corrida con CARTERA_SYNC_HORAS="8:30,18:10".
// Se revisa cada 5 minutos y cada hora se marca para que no corra dos veces el mismo día.
const CARTERA_HORARIOS = (() => {
  const crudo = String(process.env.CARTERA_SYNC_HORAS || '').trim();
  if (crudo) {
    const l = crudo.split(',').map(t => {
      const [h, m] = String(t).trim().split(':');
      const H = parseInt(h), M = parseInt(m);
      return (isNaN(H) || H < 0 || H > 23) ? null : { H, M: isNaN(M) ? 0 : Math.min(59, Math.max(0, M)) };
    }).filter(Boolean);
    if (l.length) return l;
  }
  // Compatibilidad con las variables antiguas, que definían una sola corrida
  const hora = parseInt(process.env.CARTERA_SYNC_HORA);
  const min  = parseInt(process.env.CARTERA_SYNC_MIN);
  if (!isNaN(hora)) return [{ H: hora, M: isNaN(min) ? 0 : min }];
  return [{ H: 8, M: 30 }];
})();
const CARTERA_ULTIMA_CORRIDA = {};   // "AAAA-M-D|H:M" ya ejecutada
setInterval(() => {
  const n = nowEC();
  const dia = n.getFullYear()+'-'+n.getMonth()+'-'+n.getDate();
  const minutosAhora = n.getHours()*60 + n.getMinutes();
  for (const { H, M } of CARTERA_HORARIOS) {
    const clave = dia + '|' + H + ':' + M;
    const minutosMeta = H*60 + M;
    if (!CARTERA_ULTIMA_CORRIDA[clave] && minutosAhora >= minutosMeta && minutosAhora < minutosMeta + 30) {
      CARTERA_ULTIMA_CORRIDA[clave] = true;
      // Se olvidan las marcas de días anteriores para que el objeto no crezca sin fin
      Object.keys(CARTERA_ULTIMA_CORRIDA).forEach(k => { if (!k.startsWith(dia + '|')) delete CARTERA_ULTIMA_CORRIDA[k]; });
      console.log(`⏰ Cartera: sincronización automática de las ${String(H).padStart(2,'0')}:${String(M).padStart(2,'0')}`);
      sincronizarCartera().catch(e=>console.error(e));
      break;                                   // una sola corrida por vuelta
    }
  }
}, 5 * 60 * 1000);

// ─── FUENTE ÚNICA DE VERDAD ───────────────────────────────────────────────────────
// El data.json que recibe el navegador ya viene COMPLETO: caché histórica + el tramo que
// aún no ha entrado en ella, fusionado aquí con la MISMA función que genera todo el resto
// (generarDataJson). El navegador no vuelve a aplicar ninguna regla de negocio.
//
// Por qué importa: durante meses las reglas (qué es venta, qué se descarta, cómo se netean
// las notas de crédito) vivían escritas dos veces —una en el servidor y otra en el navegador—
// y bastaba que una se quedara atrás para que las cifras se separaran de Contifico. Con una
// sola implementación, esa clase de error deja de ser posible.
const _r2 = x => Math.round((x||0)*100)/100;
function _consolidar(lista, clave, sumar){
  const m = {};
  (lista||[]).forEach(x => {
    if (!x) return;
    const k = clave(x);
    if (!m[k]) m[k] = { ...x };
    else sumar(m[k], x);
  });
  return Object.values(m);
}
// REEMPLAZO DEL MES EN CURSO.
// No intenta adivinar hasta dónde llega el caché ni pegarle encima lo que falta: borra el
// mes completo de lo guardado y lo repone con lo que Contifico dice AHORA. Da igual si el
// caché venía corto, adelantado o con días repetidos — el mes queda exacto por construcción.
//
// Los totales del cliente se DERIVAN de su detalle mensual (frecuencia, marcas_mes,
// productos_mes) en vez de arrastrarse sumando y restando. Así no pueden acumular deriva.
function fusionMesActual(base, extra, anio, mes){
  const delMes = x => x && x.anio === anio && x.mes === mes;
  const out = {};

  // 1) Copiar el caché SIN el mes objetivo
  Object.entries(base || {}).forEach(([v, cls]) => {
    out[v] = (cls || []).map(c => ({
      ...c,
      frecuencia:     (c.frecuencia||[]).filter(x => !delMes(x)),
      frecuencia_dia: (c.frecuencia_dia||[]).filter(x => !delMes(x)),
      marcas_mes:     (c.marcas_mes||[]).filter(x => !delMes(x)),
      productos_mes:  (c.productos_mes||[]).filter(x => !delMes(x)),
      _saldoCache:    c.saldo || 0,
      _codigos:       Object.fromEntries((c.productos||[]).map(p => [p.id || p.nombre, p.codigo || '']))
    }));
  });

  // 2) Reponer el mes con los datos frescos
  Object.entries(extra || {}).forEach(([v, cls]) => {
    if (!out[v]) out[v] = [];
    const porId = {}; out[v].forEach(c => { porId[c.id] = c; });
    (cls || []).forEach(ce => {
      let c = porId[ce.id];
      if (!c) {
        c = { ...ce, frecuencia:[], frecuencia_dia:[], marcas_mes:[], productos_mes:[], _saldoCache:null,
              _codigos: Object.fromEntries((ce.productos||[]).map(p => [p.id || p.nombre, p.codigo || ''])) };
        out[v].push(c); porId[ce.id] = c;
      }
      c.nombre = ce.nombre || c.nombre;
      if (ce.ruc) c.ruc = ce.ruc;
      if (ce.telefono) c.telefono = ce.telefono;
      if (ce.direccion) c.direccion = ce.direccion;
      if (ce.provincia) c.provincia = ce.provincia;
      (ce.productos||[]).forEach(p => { if (p.codigo) c._codigos[p.id || p.nombre] = p.codigo; });
      c.frecuencia     = c.frecuencia.concat((ce.frecuencia||[]).filter(delMes));
      c.frecuencia_dia = c.frecuencia_dia.concat((ce.frecuencia_dia||[]).filter(delMes));
      c.marcas_mes     = c.marcas_mes.concat((ce.marcas_mes||[]).filter(delMes));
      c.productos_mes  = c.productos_mes.concat((ce.productos_mes||[]).filter(delMes));
    });
  });

  // 3) Derivar todos los agregados desde el detalle mensual
  Object.values(out).forEach(cls => cls.forEach(c => {
    c.frecuencia.sort((a,b) => a.anio!==b.anio ? a.anio-b.anio : a.mes-b.mes);
    c.total       = _r2(c.frecuencia.reduce((a,f) => a + (f.total||0), 0));
    c.subtotal    = _r2(c.frecuencia.reduce((a,f) => a + (f.subtotal||0), 0));
    c.num_compras = c.frecuencia.reduce((a,f) => a + (f.compras||0), 0);
    // Saldo: derivado si el caché ya trae saldo por mes; si es un caché viejo que no lo
    // tiene, se conserva el saldo guardado (se vuelve exacto tras la próxima regeneración).
    const traeSaldo = c.frecuencia.some(f => f.saldo !== undefined);
    c.saldo = traeSaldo ? _r2(c.frecuencia.reduce((a,f) => a + (f.saldo||0), 0))
                        : _r2(c._saldoCache || 0);
    c.marcas_anio = _consolidar(c.marcas_mes.map(x => ({ anio:x.anio, marca:x.marca, total:x.total })),
      x => x.anio+'|'+x.marca, (a,b) => { a.total = _r2(a.total + b.total); });
    c.marcas = _consolidar(c.marcas_mes.map(x => ({ marca:x.marca, total:x.total })),
      x => x.marca, (a,b) => { a.total = _r2(a.total + b.total); }).sort((a,b) => b.total - a.total);
    c.productos = _consolidar(c.productos_mes.map(x => ({ id:x.id, nombre:x.nombre, codigo:(c._codigos||{})[x.id||x.nombre]||'', marca:x.marca, cantidad:x.cantidad, total:x.total })),
      x => x.id || x.nombre, (a,b) => { a.cantidad = _r2(a.cantidad + b.cantidad); a.total = _r2(a.total + b.total); })
      .sort((a,b) => b.cantidad - a.cantidad);
    delete c._saldoCache; delete c._codigos;
  }));

  Object.keys(out).forEach(v => out[v].sort((a,b) => b.total - a.total));
  return out;
}

let DATA_SERVIDA = { clave:'', ts:0, data:null };
// Recalcular el mes en curso en segundo plano, un poco antes de que expire el memo (3 min).
// Así la petición de un usuario siempre encuentra el resultado listo en vez de esperar a
// que se recorra Contifico — era el principal motivo de que la app tardara en abrir.
setInterval(() => { dataCompleta().catch(e=>console.error('Precalentado data:', e.message)); }, 2 * 60 * 1000);
setTimeout(() => { dataCompleta().catch(e=>console.error('Precalentado data:', e.message)); }, 25 * 1000);
async function dataCompleta(){
  const cacheBase = DATA_CACHE || {};
  const hoy = nowEC();
  const anio = hoy.getFullYear();
  const mes = hoy.getMonth() + 1;
  const hastaStr = fmtDateEC(hoy);
  const clave = anio + '-' + mes + '|' + hastaStr + '|' + (DATA_CACHE_TS || '');
  if (DATA_SERVIDA.data && DATA_SERVIDA.clave === clave && (Date.now() - DATA_SERVIDA.ts) < 3 * 60 * 1000) {
    return DATA_SERVIDA.data;
  }
  try {
    // El mes en curso se recalcula ENTERO con las mismas reglas de siempre y reemplaza al
    // del caché. No se infiere nada sobre hasta dónde llegaba lo guardado.
    const desdeStr = '01/' + String(mes).padStart(2,'0') + '/' + anio;
    const mesFresco = await generarDataJson(desdeStr, hastaStr);
    const fusion = fusionMesActual(cacheBase, mesFresco, anio, mes);
    DATA_SERVIDA = { clave, ts: Date.now(), data: fusion };
    console.log(`✓ data.json: mes ${desdeStr}→${hastaStr} reemplazado con datos frescos`);
    return fusion;
  } catch(e) {
    console.error('Error recalculando el mes en curso:', e.message);
    return cacheBase;   // degradar antes que romper
  }
}

// ─── VENTAS PENDIENTES ────────────────────────────────────────────────────────────
// El data.json guardado llega hasta cierta fecha de corte (app_config.data_hasta). Todo
// lo emitido después vive solo en Contifico. Esta función trae ese tramo completo — no
// únicamente "hoy" — para que no exista forma de perder un día.
let PEND_CACHE = { ts: 0, clave: '', data: null };
// Último día con ventas presente en el caché guardado (usa el desglose diario del data.json)
function ultimoDiaEnCache(){
  let max = null;
  try {
    Object.values(DATA_CACHE || {}).forEach(clientes => (clientes || []).forEach(c => {
      (c.frecuencia_dia || []).forEach(f => {
        if (!f || !f.anio || !f.mes || !f.dia) return;
        const d = new Date(f.anio, f.mes - 1, f.dia);
        if (!max || d > max) max = d;
      });
    }));
  } catch(e) {}
  return max;
}
function _parseDDMMYYYY(str){
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(str||'').trim());
  if (!m) return null;
  return new Date(parseInt(m[3]), parseInt(m[2])-1, parseInt(m[1]));
}
async function ventasPendientes(forzar){
  const hoyD = nowEC();
  const hasta = fmtDateEC(hoyD);
  let desde = hasta;
  // El corte REAL se deduce del propio caché: el último día con ventas registradas.
  // Es imposible que se solapen (nunca pedimos un día que el caché ya tenga) y es
  // inmune a que la regeneración nocturna falle, se atrase o se salte días.
  let corte = ultimoDiaEnCache();
  const corteStr = corte ? fmtDateEC(corte) : (await getConfigApp('data_hasta', '') || null);
  if (!corte) corte = _parseDDMMYYYY(corteStr);
  if (corte) {
    const sig = new Date(corte); sig.setDate(sig.getDate() + 1);
    // Tope de seguridad: nunca pedir más de 40 días hacia atrás
    const tope = new Date(hoyD); tope.setDate(tope.getDate() - 40);
    desde = fmtDateEC(sig < tope ? tope : sig);
  }
  const dDesde = _parseDDMMYYYY(desde);
  const dHasta = _parseDDMMYYYY(hasta);
  if (dDesde && dHasta && dDesde > dHasta) desde = hasta;  // el caché ya cubre hoy

  // El memo se invalida solo si cambia el rango. Sin esto, cuando la regeneración
  // avanzaba el corte del caché, el memo viejo seguía devolviendo días que el caché
  // ya había absorbido — y esos días se contaban dos veces.
  const claveRango = desde + '|' + hasta;
  if (!forzar && PEND_CACHE.data && PEND_CACHE.clave === claveRango && (Date.now() - PEND_CACHE.ts) < 5 * 60 * 1000) {
    return PEND_CACHE.data;
  }

  let todos = [];
  let nextUrl = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desde}&fecha_final=${hasta}&page_size=100`;
  let pgs = 0;
  while (nextUrl && pgs < 60) {
    let data;
    try { data = await paginaContifico(nextUrl); }
    catch(e) {
      // Contifico caído: se sigue mostrando la última lectura buena en vez de vaciar
      if (PEND_CACHE.data) { console.log('Pendientes: ' + e.message + ' — se conserva la última lectura'); return PEND_CACHE.data; }
      throw e;
    }
    todos = todos.concat(data.results || []);
    nextUrl = data.next || null;
    pgs++;
  }
  const vistos = new Set();
  const base = todos.filter(d => {
    if (d.tipo_registro !== 'CLI' || d.anulado || noEsVenta(d)) return false;
    // Cinturón de seguridad: jamás devolver un día que el caché ya contiene
    if (corte) {
      const fe = String(d.fecha_emision || '').split('/');
      const fd = new Date(parseInt(fe[2]), parseInt(fe[1]) - 1, parseInt(fe[0]));
      if (!isNaN(fd) && fd <= corte) return false;
    }
    const k = d.id || d.documento;
    if (vistos.has(k)) return false;
    vistos.add(k);
    return true;
  });
  const documentos = base.filter(d => !esNotaCredito(d));
  const nc_documentos = base.filter(d => esNotaCredito(d));
  documentos.forEach(d => { d.cliente_nombre = d.cliente?.razon_social || d.cliente?.nombre_comercial || d.persona_id || '—'; });
  nc_documentos.forEach(d => { d.cliente_nombre = d.cliente?.razon_social || d.cliente?.nombre_comercial || d.persona_id || '—'; });
  const out = { total: documentos.length, desde, hasta, corte_cache: corteStr || null, documentos, nc_documentos, generado: new Date().toISOString() };
  PEND_CACHE = { ts: Date.now(), clave: claveRango, data: out };
  console.log(`✓ Ventas pendientes ${desde} → ${hasta}: ${documentos.length} facturas, ${nc_documentos.length} NC`);
  return out;
}
// Refrescar el tramo pendiente cada 10 minutos para que la app abra siempre al instante
setInterval(() => { ventasPendientes(true).catch(e => console.error('Pendientes:', e.message)); }, 10 * 60 * 1000);
setTimeout(() => { ventasPendientes(true).catch(e => console.error('Pendientes:', e.message)); }, 45 * 1000);

// Convierte fecha DD/MM/YYYY (formato Contifico) a YYYY-MM-DD (formato SQL)
function fechaParaSQL(fechaDDMMYYYY){
  const [d,m,y] = fechaDDMMYYYY.split('/');
  return `${y}-${m}-${d}`;
}

// ─── PEDIDOS WEB: lectura de correos "Nuevo pedido" de WooCommerce vía IMAP ──────
// Convierte el HTML del correo a texto plano preservando saltos de línea entre bloques,
// para que los regex de extracción no peguen palabras de celdas/párrafos distintos.
function stripHtmlParaPedido(html){
  return (html || '')
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<\/(p|div|tr|h[1-6]|li)>/gi, '\n')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&#8217;|&rsquo;/g, "'")
    .replace(/&#36;|&dollar;/gi, '$')
    .replace(/&#44;/g, ',')
    .replace(/&#46;/g, '.')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n\s*\n+/g, '\n')
    .trim();
}

// Extrae los datos del pedido desde el HTML del correo de WooCommerce "Nuevo pedido".
// Plantilla estable de WooCommerce — ver ejemplo real en conversación con Fernando (pedido #16548).
function parsearPedidoWooCommerce(html, asuntoCorreo, fechaCorreo){
  const texto = stripHtmlParaPedido(html);

  // Número de pedido: preferimos el asunto "...#16548" (más confiable), si no del cuerpo
  let numeroPedido = null;
  const mAsunto = (asuntoCorreo || '').match(/#(\d+)/);
  if (mAsunto) numeroPedido = mAsunto[1];
  if (!numeroPedido) {
    const mCuerpo = texto.match(/n\.?º\s*(\d+)|#(\d+)/);
    if (mCuerpo) numeroPedido = mCuerpo[1] || mCuerpo[2];
  }
  if (!numeroPedido) return null; // sin número de pedido no podemos identificar el registro

  let cliente = null;
  const mCliente = texto.match(/Has recibido un nuevo pedido de\s+(.+?):/i);
  if (mCliente) cliente = mCliente[1].trim();

  let cedulaRuc = null;
  const mCedula = texto.match(/C[ée]dula o RUC:?\s*([0-9]{10,13})/i);
  if (mCedula) cedulaRuc = mCedula[1];

  let total = null;
  // Más tolerante: permite texto/entidades cortas entre "Total:" y el monto (ej. símbolo
  // de moneda en HTML separado, o markup residual que stripTags no limpió del todo)
  const mTotal = texto.match(/\bTotal:?\s*[^\d\n]{0,15}?\$?\s*([\d,]+\.\d{2})/i);
  if (mTotal) total = parseFloat(mTotal[1].replace(/,/g, ''));

  let subtotal = null;
  const mSubtotal = texto.match(/Subtotal:?\s*[^\d\n]{0,15}?\$?\s*([\d,]+\.\d{2})/i);
  if (mSubtotal) subtotal = parseFloat(mSubtotal[1].replace(/,/g, ''));

  const productos = [];
  const regexProducto = /(.+?)\s*\(#(\w+)\)\s*\n?×(\d+)\s*\n?\$?\s*([\d,]+\.\d{2})/g;
  let m;
  while ((m = regexProducto.exec(texto)) !== null) {
    productos.push({
      nombre: m[1].trim(),
      sku: m[2],
      cantidad: parseInt(m[3]),
      precio: parseFloat(m[4].replace(',', ''))
    });
  }

  let telefono = null;
  const mTel = texto.match(/\b(09\d{8})\b/);
  if (mTel) telefono = mTel[1];

  // Fecha del pedido: usamos la fecha del correo (más confiable que parsear "junio 30, 2026")
  const fecha = fechaCorreo
    ? `${fechaCorreo.getFullYear()}-${String(fechaCorreo.getMonth()+1).padStart(2,'0')}-${String(fechaCorreo.getDate()).padStart(2,'0')}`
    : null;

  // Forma de pago. El correo de WooCommerce la trae con etiquetas distintas según la
  // plantilla ("Método de pago:", "Forma de pago:", "Pagado mediante"), así que se
  // aceptan todas. Es solo un respaldo: la fuente buena es la API de WooCommerce
  // (payment_method_title), que completa este dato un minuto después.
  let metodoPago = null;
  const mPago = texto.match(/(?:M[ée]todo de pago|Forma de pago|Pagado mediante|Payment method)\s*:?\s*([^\n\r·|]{3,80})/i);
  if (mPago) metodoPago = mPago[1].trim().replace(/\s{2,}/g,' ').substring(0,115);

  return { numeroPedido, cliente, cedulaRuc, telefono, subtotal, total, productos, fecha, metodoPago };
}

// Conecta a la casilla pedidos@cosetika.com vía IMAP, revisa correos no leídos de
// "Nuevo pedido", los parsea y guarda en pedidos_web. Marca los correos como leídos
// para no reprocesarlos en la siguiente corrida.
async function enviarPushATodos(payload) {
  if (!webpush) { console.log('⚠️ web-push no disponible'); return; }
  if (!VAPID_PUBLIC_KEY) { console.log('⚠️ VAPID_PUBLIC_KEY no configurado'); return; }
  try {
    const r = await pool.query('SELECT * FROM push_subscriptions');
    const subs = r.rows;
    console.log(`📱 Enviando push a ${subs.length} dispositivos:`, payload.title);
    if (subs.length === 0) { console.log('⚠️ No hay suscripciones registradas'); return; }
    const badge = 0; // Badge se maneja desde el cliente
    const fullPayload = JSON.stringify({ ...payload, badge });
    await Promise.allSettled(subs.map(async sub => {
      const pushSub = { endpoint: sub.endpoint, keys: { p256dh: sub.p256dh, auth: sub.auth } };
      try {
        await webpush.sendNotification(pushSub, fullPayload);
        console.log(`✓ Push enviado a ${sub.usuario_nombre}`);
      } catch(e) {
        console.error(`✗ Error push a ${sub.usuario_nombre}:`, e.message, e.statusCode);
        if (e.statusCode === 410 || e.statusCode === 404) {
          await pool.query('DELETE FROM push_subscriptions WHERE endpoint=$1', [sub.endpoint]);
          console.log(`🗑️ Suscripción eliminada (expirada): ${sub.usuario_nombre}`);
        }
      }
    }));
  } catch(e) { console.error('Error enviando push:', e.message); }
}

async function sincronizarPedidosWeb(opciones){
  opciones = opciones || {};
  if (!PEDIDOS_EMAIL_HOST || !PEDIDOS_EMAIL_USER || !PEDIDOS_EMAIL_PASS) {
    console.log('⚠️ Pedidos web: variables de entorno de correo no configuradas, omitiendo sync');
    return { ok: false, error: 'Credenciales de correo no configuradas' };
  }

  let client;
  let procesados = 0;
  let errores = 0;
  try {
    client = new ImapFlow({
      host: PEDIDOS_EMAIL_HOST,
      port: PEDIDOS_EMAIL_PORT,
      secure: true,
      auth: { user: PEDIDOS_EMAIL_USER, pass: PEDIDOS_EMAIL_PASS },
      logger: false
    });
    await client.connect();

    const lock = await client.getMailboxLock('INBOX');
    try {
      // Normalmente solo correos no leídos; con incluirLeidos:true (resync manual)
      // se reprocesan TODOS, incluso los ya marcados como leídos.
      const mensajes = opciones.incluirLeidos
        ? await client.search({ all: true })
        : await client.search({ seen: false });
      for (const seq of (mensajes || [])) {
        try {
          const { content } = await client.download(seq, undefined, { uid: false });
          const parsed = await simpleParser(content);
          const asunto = parsed.subject || '';

          // Filtrar solo correos de "nuevo pedido" (evita procesar otros correos que
          // puedan llegar a esa casilla)
          if (!/nuevo pedido/i.test(asunto)) {
            await client.messageFlagsAdd(seq, ['\\Seen']);
            continue;
          }

          const html = parsed.html || parsed.textAsHtml || '';
          const pedido = parsearPedidoWooCommerce(html, asunto, parsed.date || new Date());

          if (pedido && pedido.numeroPedido) {
            // Verificar si ya existe ANTES de insertar para evitar push duplicados
            const yaExiste = await pool.query('SELECT id FROM pedidos_web WHERE numero_pedido=$1', [pedido.numeroPedido]);
            const esNuevo = yaExiste.rows.length === 0;

            await pool.query(
              `INSERT INTO pedidos_web(numero_pedido, fecha, cliente_nombre, cedula_ruc, telefono, subtotal, total, productos, email_uid, html_crudo, metodo_pago)
               VALUES($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11)
               ON CONFLICT (numero_pedido) DO UPDATE SET
                 cliente_nombre=$3, cedula_ruc=$4, telefono=$5, subtotal=$6, total=$7, productos=$8, html_crudo=$10,
                 metodo_pago=COALESCE(NULLIF($11,''), pedidos_web.metodo_pago)`,
              [
                pedido.numeroPedido, pedido.fecha, pedido.cliente || '—',
                pedido.cedulaRuc || null, pedido.telefono || null,
                pedido.subtotal || 0, pedido.total || 0,
                JSON.stringify(pedido.productos || []), String(seq), html,
                pedido.metodoPago || null
              ]
            );
            procesados++;
            // Solo enviar push si es un pedido GENUINAMENTE NUEVO
            if (esNuevo) {
              console.log(`🛒 Nuevo pedido #${pedido.numeroPedido} — enviando push`);
              // El VALOR va primero en el título: en el móvil el título se recorta y un
              // nombre largo dejaba el monto fuera de pantalla. El nombre pasa al cuerpo,
              // que sí admite dos líneas y no se pierde.
              enviarPushATodos({
                title: 'Nuevo pedido',
                body: `${String(pedido.cliente || '—').substring(0,90)}\n$${parseFloat(pedido.total||0).toFixed(2)}`,
                tag: `pedido-${pedido.numeroPedido}`,
                url: '/'
              }).catch(()=>{});
            } else {
              console.log(`ℹ️ Pedido #${pedido.numeroPedido} ya existía — sin push`);
            }
          } else {
            errores++;
            console.log('⚠️ No se pudo parsear pedido del correo:', asunto);
          }

          await client.messageFlagsAdd(seq, ['\\Seen']);
        } catch (eMsg) {
          errores++;
          console.error('Error procesando correo de pedido:', eMsg.message);
        }
      }
    } finally {
      lock.release();
    }

    await client.logout();
    console.log(`✓ Pedidos web sync: ${procesados} pedidos guardados, ${errores} errores`);
    // Si entraron pedidos nuevos, completar YA sus datos desde la API de WooCommerce
    // (cédula/RUC, teléfono, email, dirección y SKUs) — sin esperar el ciclo periódico
    if (procesados > 0) {
      completarPedidosDesdeWoo(Math.max(procesados, 5)).catch(e => console.error('Woo backfill:', e.message));
    }
    return { ok: true, procesados, errores };
  } catch (e) {
    // Mismo detalle que ya teníamos en la casilla de referidos: ImapFlow lanza
    // "Command failed" a secas, que no dice nada. El motivo real viene en
    // authenticationFailed / responseText / code.
    let detalle = e.message || 'Error desconocido';
    if (e.authenticationFailed) {
      detalle = 'Login rechazado intentando como "' + PEDIDOS_EMAIL_USER + '" en ' + PEDIDOS_EMAIL_HOST + ':' + PEDIDOS_EMAIL_PORT
        + (e.responseText ? ' — el servidor dijo: ' + e.responseText : '')
        + '. Verifica PEDIDOS_EMAIL_PASS en Railway (sin espacios ni comillas) y prueba entrar en webmail.dreamhost.com con esas mismas credenciales.';
    } else if (e.responseText) {
      detalle = detalle + ' — respuesta del servidor: ' + e.responseText;
    } else if (e.code) {
      detalle = detalle + ' (código: ' + e.code + ', host: ' + PEDIDOS_EMAIL_HOST + ':' + PEDIDOS_EMAIL_PORT + ')';
    }
    console.error('Error conectando a pedidos@cosetika.com:', detalle);
    try { if (client) await client.logout(); } catch(e2){}
    return { ok: false, error: detalle };
  }
}

// ─── REFERIDOS: lectura de correos "Nuevo Formulario de referidos" vía IMAP ─────
// La casilla puede ser compartida (ej. info@cosetika.com), por eso la búsqueda se hace
// SOLO por asunto — nunca se tocan ni se marcan como leídos otros correos de la casilla.
function parsearReferido(texto){
  const t = String(texto||'').replace(/\s+/g,' ').trim();
  const m = /Recu[eé]rdanos tu nombre y apellido\s*:?\s*(.*?)\s*Nombre y apellido de tu referido\s*:?\s*(.*?)\s*N[uú]mero de tel[eé]fono de tu referido\s*:?\s*([+\d][\d\s()+.-]*)/i.exec(t);
  if(!m) return null;
  const limpiar = x => String(x||'').replace(/[*_#|]/g,'').trim().substring(0,490);
  return {
    cliente: limpiar(m[1]),
    referido: limpiar(m[2]),
    telefono: String(m[3]||'').replace(/[^\d+]/g,'').substring(0,90)
  };
}

async function sincronizarReferidos(opciones){
  opciones = opciones || {};
  if (!REFERIDOS_EMAIL_HOST || !REFERIDOS_EMAIL_USER || !REFERIDOS_EMAIL_PASS) {
    console.log('⚠️ Referidos: variables de entorno de correo no configuradas, omitiendo sync');
    return { ok: false, error: 'Credenciales de correo de referidos no configuradas (REFERIDOS_EMAIL_USER/PASS)' };
  }
  let client;
  let procesados = 0, nuevos = 0, errores = 0;
  try {
    client = new ImapFlow({
      host: REFERIDOS_EMAIL_HOST,
      port: REFERIDOS_EMAIL_PORT,
      secure: true,
      auth: { user: REFERIDOS_EMAIL_USER, pass: REFERIDOS_EMAIL_PASS },
      logger: false
    });
    await client.connect();
    const lock = await client.getMailboxLock('INBOX');
    try {
      // Búsqueda SOLO por asunto. Normal: solo no leídos; incluirLeidos: todo el historial.
      const criterio = opciones.incluirLeidos
        ? { subject: 'Formulario de referidos' }
        : { subject: 'Formulario de referidos', seen: false };
      const mensajes = await client.search(criterio);
      for (const seq of (mensajes || [])) {
        try {
          const { content } = await client.download(seq, undefined, { uid: false });
          const parsed = await simpleParser(content);
          const texto = parsed.text || String(parsed.html||'').replace(/<[^>]+>/g,' ');
          const ref = parsearReferido(texto);
          if (ref && (ref.referido || ref.telefono)) {
            const msgId = (parsed.messageId || '').substring(0,290) || null;
            const fecha = parsed.date ? new Date(parsed.date).toISOString().substring(0,10) : new Date().toISOString().substring(0,10);
            if (msgId) {
              const r = await pool.query(
                `INSERT INTO referidos(cliente,referido,telefono,fecha,message_id)
                 VALUES($1,$2,$3,$4,$5) ON CONFLICT (message_id) DO NOTHING RETURNING id`,
                [ref.cliente, ref.referido, ref.telefono, fecha, msgId]
              );
              if (r.rows.length > 0) {
                nuevos++;
                // Push solo en el sync automático — no al importar historial (evita avalancha)
                if (!opciones.incluirLeidos) {
                  console.log(`💜 Nuevo referido: ${ref.referido} — enviando push`);
                  enviarPushATodos({
                    title: `Nuevo referido: ${ref.referido || '—'}`,
                    body: `Tel: ${ref.telefono || '—'} · Refiere: ${ref.cliente || '—'}`,
                    tag: `referido-${r.rows[0].id}`,
                    url: '/'
                  }).catch(()=>{});
                }
              }
            } else {
              // Sin message-id: dedup manual por contenido+fecha
              const ya = await pool.query(
                'SELECT id FROM referidos WHERE cliente=$1 AND referido=$2 AND telefono=$3 AND fecha=$4',
                [ref.cliente, ref.referido, ref.telefono, fecha]
              );
              if (ya.rows.length === 0) {
                await pool.query('INSERT INTO referidos(cliente,referido,telefono,fecha) VALUES($1,$2,$3,$4)',
                  [ref.cliente, ref.referido, ref.telefono, fecha]);
                nuevos++;
                if (!opciones.incluirLeidos) {
                  enviarPushATodos({
                    title: `Nuevo referido: ${ref.referido || '—'}`,
                    body: `Tel: ${ref.telefono || '—'} · Refiere: ${ref.cliente || '—'}`,
                    tag: `referido-nuevo-${Date.now()}`,
                    url: '/'
                  }).catch(()=>{});
                }
              }
            }
            procesados++;
          } else {
            errores++;
            console.log('⚠️ No se pudo parsear referido del correo:', parsed.subject);
          }
          await client.messageFlagsAdd(seq, ['\\Seen']);
        } catch (eMsg) { errores++; console.error('Error procesando correo de referido:', eMsg.message); }
      }
    } finally { lock.release(); }
    await client.logout();
    console.log(`✓ Referidos sync: ${procesados} procesados, ${nuevos} nuevos, ${errores} errores`);
    return { ok: true, procesados, nuevos, errores };
  } catch (e) {
    // Armar un mensaje descriptivo: ImapFlow lanza "Command failed" genérico,
    // pero trae el detalle en authenticationFailed/responseText/serverResponseCode
    let detalle = e.message || 'Error desconocido';
    if (e.authenticationFailed) {
      detalle = 'Login rechazado intentando como "' + REFERIDOS_EMAIL_USER + '" en ' + REFERIDOS_EMAIL_HOST + ':' + REFERIDOS_EMAIL_PORT
        + (e.responseText ? ' — el servidor dijo: ' + e.responseText : '')
        + '. Verifica la contraseña en Railway (sin espacios ni comillas) y prueba entrar en webmail.dreamhost.com con esas mismas credenciales.';
    } else if (e.responseText) {
      detalle = detalle + ' — respuesta del servidor: ' + e.responseText;
    } else if (e.code) {
      detalle = detalle + ' (código: ' + e.code + ', host: ' + REFERIDOS_EMAIL_HOST + ':' + REFERIDOS_EMAIL_PORT + ')';
    }
    console.error('Error conectando a casilla de referidos:', detalle);
    try { if (client) await client.logout(); } catch(e2){}
    return { ok: false, error: detalle };
  }
}

// Sync de referidos cada 20 segundos (igual que pedidos)
setTimeout(() => sincronizarReferidos().catch(e => console.error('Error sync referidos inicial:', e.message)), 20000);
setInterval(() => sincronizarReferidos().catch(e => console.error('Error sync referidos:', e.message)), 20 * 1000);

// ─── INSTITUTOS: alumnas marcadas en el campo adicional de Contifico ────────
async function getConfigApp(clave, porDefecto){
  try{
    const r = await pool.query('SELECT valor FROM app_config WHERE clave=$1',[clave]);
    return r.rows.length ? r.rows[0].valor : porDefecto;
  }catch(e){ return porDefecto; }
}
async function setConfigApp(clave, valor){
  await pool.query('INSERT INTO app_config(clave,valor) VALUES($1,$2) ON CONFLICT (clave) DO UPDATE SET valor=$2',[clave,valor]);
}

let INSTITUTOS_ULTIMA_SYNC = null;
const CAMPOS_ADICIONALES = ['adicional1_cliente','adicional2_cliente','adicional3_cliente','adicional4_cliente'];

// ─── SEGURIDAD: token de sesión firmado y guardia de administrador ──────────
const zlib = require('zlib');
const crypto = require('crypto');
const SESION_SECRET = process.env.SESION_SECRET || (process.env.CONTIFICO_API_KEY || 'cosetika') + '::sesion';
if (!process.env.SESION_SECRET) {
  console.warn('⚠️  SEGURIDAD: falta la variable SESION_SECRET. Se está firmando con un valor derivado '
    + 'de la clave de Contifico. Crea SESION_SECRET en Railway con 40+ caracteres aleatorios.');
}
// ─── CONTRASEÑAS ──────────────────────────────────────────────────────────────
// scrypt con sal por usuario. Antes se guardaban en texto plano: cualquiera que
// viera la tabla (o un backup) tenía las claves de todo el equipo.
function hashClave(clave, salHex){
  const sal = salHex || crypto.randomBytes(16).toString('hex');
  const h = crypto.scryptSync(String(clave), sal, 32).toString('hex');
  return 'scrypt$' + sal + '$' + h;
}

// Compara sin filtrar información por el tiempo de respuesta
function igualSeguro(a, b){
  const A = Buffer.from(String(a)), B = Buffer.from(String(b));
  if (A.length !== B.length) return false;
  return crypto.timingSafeEqual(A, B);
}

// true si la clave es correcta. Acepta las antiguas en texto plano para poder migrar.
function claveCorrecta(guardada, intento){
  const g = String(guardada || '');
  if (g.startsWith('scrypt$')) {
    const [, sal] = g.split('$');
    return igualSeguro(g, hashClave(intento, sal));
  }
  return igualSeguro(g, intento);      // formato viejo, se migra al entrar
}

// ─── FRENO DE INTENTOS ────────────────────────────────────────────────────────
// Sin esto se pueden probar contraseñas sin límite hasta acertar.
const INTENTOS = new Map();
const MAX_INTENTOS = 8, VENTANA_MS = 15 * 60 * 1000;

function bloqueadoPorIntentos(clave){
  const e = INTENTOS.get(clave);
  if (!e) return 0;
  if (Date.now() - e.desde > VENTANA_MS) { INTENTOS.delete(clave); return 0; }
  if (e.n < MAX_INTENTOS) return 0;
  return Math.ceil((VENTANA_MS - (Date.now() - e.desde)) / 60000);
}

function anotarFallo(clave){
  const e = INTENTOS.get(clave);
  if (!e || Date.now() - e.desde > VENTANA_MS) INTENTOS.set(clave, { n:1, desde: Date.now() });
  else e.n++;
}

// Subir este número invalida TODAS las sesiones abiertas de golpe: es el botón de
// pánico si se sospecha que alguien entró con credenciales robadas.
const SESION_VERSION = 2;

function firmarSesion(u){
  const datos = { id: u.id, rol: u.rol, nombre: u.nombre, v: SESION_VERSION };
  if (u.debe_cambiar_clave) datos.cc = 1;      // sesión "a medias": solo puede cambiar su clave
  const payload = Buffer.from(JSON.stringify(datos)).toString('base64url');
  const firma = crypto.createHmac('sha256', SESION_SECRET).update(payload).digest('base64url');
  return payload + '.' + firma;
}
function leerSesion(req){
  try {
    let t = String(req.headers['x-sesion'] || '').trim();
    if (!t) {
      const ck = String(req.headers.cookie || '');
      const m = ck.match(/(?:^|;\s*)cosetika_ses=([^;]+)/);
      if (m) t = decodeURIComponent(m[1]);
    }
    if (!t || !t.includes('.')) return null;
    const [payload, firma] = t.split('.');
    const esperada = crypto.createHmac('sha256', SESION_SECRET).update(payload).digest('base64url');
    if (firma !== esperada) return null;
    const s = JSON.parse(Buffer.from(payload, 'base64url').toString('utf8'));
    if (s.v !== SESION_VERSION) return null;   // sesión de una versión anterior: caducada
    return s;
  } catch(e) { return null; }
}
// Devuelve true si la petición NO es de un admin (y ya respondió 403)
function bloquearSiNoAdmin(req, res){
  const s = leerSesion(req);
  if (s && s.rol === 'admin') return false;
  res.writeHead(403, {'Content-Type':'application/json'});
  res.end(JSON.stringify({ ok:false, error:'Acceso restringido: solo el administrador puede ver esta información',
                           tu_rol: (s && s.rol) || 'sin sesión' }));
  return true;
}

// Igual que la anterior, pero para tareas operativas que no son solo del admin.
// El mensaje dice qué rol tiene la persona y cuáles se necesitan, para no tener que
// adivinar cuando alguien reporta "no me deja".
function bloquearSiNoRol(req, res, roles){
  const s = leerSesion(req);
  const permitidos = ['admin'].concat(roles || []);
  if (s && permitidos.includes(s.rol)) return false;
  res.writeHead(403, {'Content-Type':'application/json'});
  res.end(JSON.stringify({ ok:false,
    error: 'Tu usuario (' + ((s && s.rol) || 'sin sesión') + ') no tiene permiso para esto. Se necesita: ' + permitidos.join(' o ') + '.',
    tu_rol: (s && s.rol) || 'sin sesión', roles_permitidos: permitidos }));
  return true;
}

// Vacaciones: lo ve y lo edita quien tiene acceso al panel de Documentos (y el admin)
async function bloquearSiNoVacaciones(req, res){
  const s = leerSesion(req);
  if (s && s.rol === 'admin') return false;
  if (s && s.id && (await modulosDe(s.id)).includes('documentos')) return false;
  res.writeHead(403, {'Content-Type':'application/json'});
  res.end(JSON.stringify({ ok:false, error: 'Tu usuario no tiene acceso a Vacaciones (permiso "Documentos").' }));
  return true;
}

// Permiso para subir o eliminar documentos. El token de sesión no lleva los módulos
// (y las sesiones duran 180 días), así que se consulta la tabla: así el permiso aplica
// al instante, sin obligar a nadie a volver a entrar.
async function bloquearSiNoPuedeDocumentos(req, res){
  const s = leerSesion(req);
  if (s && s.rol === 'admin') return false;
  if (s && s.id && (await modulosDe(s.id)).includes('subir_documentos')) return false;
  res.writeHead(403, {'Content-Type':'application/json'});
  res.end(JSON.stringify({ ok:false,
    error: 'Tu usuario no tiene permiso para subir ni eliminar documentos. Pídeselo al administrador (Configuración → Permisos → "Subir documentos").' }));
  return true;
}

// ─── PEDIDOS WEB: completar cédula/RUC y SKUs desde la API de WooCommerce ───
// El correo de WooCommerce a veces trae los datos de pago en vez de la cédula; la API
// siempre entrega el pedido completo, así que la usamos como fuente de verdad.
function cedulaDesdeOrdenWoo(orden){
  const bill = orden.billing || {};
  const candidatos = [];
  (orden.meta_data || []).forEach(m => {
    const k = String((m && m.key) || '').toLowerCase();
    if (/cedula|c\u00e9dula|ruc|identificacion|identificaci\u00f3n|dni|nit/.test(k)) candidatos.push(String((m && m.value) || ''));
  });
  Object.entries(bill).forEach(([k, v]) => {
    if (/cedula|ruc|identific|dni/.test(String(k).toLowerCase())) candidatos.push(String(v||''));
  });
  Object.entries(bill).forEach(([k, v]) => {
    const kl = String(k).toLowerCase();
    if (kl.includes('phone') || kl.includes('postcode') || kl.includes('telefono')) return;
    candidatos.push(String(v||''));
  });
  (orden.meta_data || []).forEach(m => {
    const k = String((m && m.key) || '').toLowerCase();
    if (k.includes('phone') || k.includes('telefono')) return;
    candidatos.push(String((m && m.value) || ''));
  });
  for (const c of candidatos) {
    const d = String(c).replace(/\D/g, '');
    if (d.length === 10 || d.length === 13) return d;
  }
  return '';
}

// Datos del cobro (Nuvei/Paymentez u otra pasarela): el transaction_id del pedido, los
// campos ocultos que deja el plugin de pago y las notas del pedido que hablan del cobro
// ("Transacción aprobada… código de autorización…"). Para transferencias no se piden
// notas (no hay pasarela).
const RX_PAGO_META = /nuvei|paymentez|transac|transaction|authori|autoriz|auth_code|approval|aprob|card|tarjeta|bin|last4|lote|batch|reference|referencia|ltid|tid|voucher|installment|cuota|bank|banco|status_detail|payment_id|order_id_gw/i;
async function pagoInfoDeOrdenWoo(o, base){
  const info = { transaction_id: String(o.transaction_id || '').trim(), pasarela: String(o.payment_method_title || o.payment_method || '').trim(),
                 fecha_pago: o.date_paid || null, campos: [], notas: [] };
  (o.meta_data || []).forEach(m => {
    const k = String(m && m.key || ''); let v = m && m.value;
    if (!k || !RX_PAGO_META.test(k) || v == null || v === '') return;
    if (typeof v === 'object') v = JSON.stringify(v);
    v = String(v); if (v.length > 300) v = v.substring(0, 300) + '…';
    info.campos.push({ k: k.replace(/^_+/, ''), v });
  });
  const esTransfer = /transfer|bacs|deposit|banco|bank/i.test(info.pasarela) && !/tarjeta|card|nuvei|paymentez/i.test(info.pasarela);
  if (!esTransfer && base && !wooPausado()) {
    try {
      const r = await fetch(`${base.url}/wp-json/wc/v3/orders/${encodeURIComponent(o.id)}/notes?consumer_key=${encodeURIComponent(base.ck)}&consumer_secret=${encodeURIComponent(base.cs)}`, { headers:{ 'Accept':'application/json' } });
      wooMarcar429(r);
      if (r.ok) {
        const notas = await r.json();
        (Array.isArray(notas) ? notas : []).forEach(n => {
          const t = String(n.note || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
          if (t && /nuvei|paymentez|transac|autoriz|authori|aprob|approv|tarjeta|card|c[oó]digo|code|referen|pago|payment/i.test(t) && !/correo|email/i.test(t))
            info.notas.push({ fecha: n.date_created || null, texto: t.substring(0, 500) });
        });
      }
    } catch(e) {}
  }
  return (info.transaction_id || info.campos.length || info.notas.length) ? info : null;
}

// ─── FRENO CONTRA EL LÍMITE DE WOOCOMMERCE (HTTP 429) ───────────────────────────
// La web (cosetika.com) corta si se le hacen demasiadas consultas seguidas. Si responde
// 429, las tareas AUTOMÁTICAS se pausan 15 minutos; las que pide una persona (prefactura,
// diagnóstico) siguen intentando. Además, cada pedido se revisa como máximo cada 30 min.
let WOO_PAUSA_HASTA = 0;
const WOO_REVISADO = new Map();        // numero → última vez que se pidió a WooCommerce
function wooPausado(){ return Date.now() < WOO_PAUSA_HASTA; }
function wooMarcar429(resp){ if (resp && resp.status === 429) { WOO_PAUSA_HASTA = Date.now() + 15 * 60 * 1000; console.log('⏸ WooCommerce devolvió 429: tareas automáticas en pausa 15 min'); return true; } return false; }

async function completarPedidosDesdeWoo(limite = 25){
  const WOO_URL0 = (process.env.WOO_URL || '').trim();
  const mU = WOO_URL0.match(/https?:\/\/[^\s"']+/);
  const WOO_URL = (mU ? mU[0] : WOO_URL0).replace(/\/+$/, '');
  const CK = process.env.WOO_CK || process.env.WC_CONSUMER_KEY || '';
  const CS = process.env.WOO_CS || process.env.WC_CONSUMER_SECRET || '';
  if (!WOO_URL || !CK || !CS) return { ok:false, error:'Faltan credenciales de WooCommerce' };
  try {
    // Solo pedidos de HOY en adelante (los históricos se dejan como están)
    const r = await pool.query(
      `SELECT numero_pedido FROM pedidos_web
       WHERE ((cedula_ruc IS NULL OR LENGTH(REGEXP_REPLACE(cedula_ruc,'\\D','','g')) NOT IN (10,13))
              OR direccion IS NULL OR direccion = ''
              OR metodo_pago IS NULL OR metodo_pago = ''
              OR ((pago_info IS NULL OR (pago_info LIKE '%"vacio":true%' AND created_at > NOW() - INTERVAL '2 hours'))
                  AND COALESCE(metodo_pago,'') !~* '(transfer|bacs|dep[oó]sito)'))
         AND fecha >= CURRENT_DATE - 1 ORDER BY id DESC LIMIT $1`, [limite]);
    let actualizados = 0;
    for (const row of r.rows) {
      const num = row.numero_pedido;
      if (wooPausado()) break;
      const ult = WOO_REVISADO.get(num);
      if (ult && Date.now() - ult < 30 * 60 * 1000) continue;
      WOO_REVISADO.set(num, Date.now());
      try {
        const resp = await fetch(`${WOO_URL}/wp-json/wc/v3/orders/${encodeURIComponent(num)}?consumer_key=${encodeURIComponent(CK)}&consumer_secret=${encodeURIComponent(CS)}`, { headers:{'Accept':'application/json'} });
        if (wooMarcar429(resp)) break;
        if (!resp.ok) continue;
        const orden = await resp.json();
        const ced = cedulaDesdeOrdenWoo(orden);
        // Productos con SKU real desde la API
        const prods = (orden.line_items || []).map(it => ({
          sku: it.sku || '', nombre: it.name || '',
          cantidad: parseFloat(it.quantity || 0),
          total: Math.round((parseFloat(it.total || 0) + parseFloat(it.total_tax || 0)) * 100) / 100
        }));
        const b = orden.billing || {}; const sh = orden.shipping || {};
        const tel = String(b.phone || '').replace(/\D/g,'').substring(0,20);
        const dir = [sh.address_1 || b.address_1, sh.address_2 || b.address_2].filter(Boolean).join(' · ').substring(0,390);
        const ciu = String(sh.city || b.city || '').substring(0,140);
        const prov = String(sh.state || b.state || '').substring(0,140);
        const mail = String(b.email || '').substring(0,190);
        const nota = String(orden.customer_note || '').substring(0,900);
        // Forma de pago: payment_method_title es el nombre que ve la clienta en la web
        // ("Tarjeta de crédito/débito", "Transferencia bancaria"); payment_method es el
        // código interno de la pasarela y sirve de respaldo.
        const pago = String(orden.payment_method_title || orden.payment_method || '').substring(0,115);
        const pInfo = await pagoInfoDeOrdenWoo(orden, { url: WOO_URL, ck: CK, cs: CS });
        // Sin datos todavía: se marca "vacío" y se vuelve a mirar durante 2 horas (la
        // pasarela a veces escribe la nota del cobro unos minutos después)
        await pool.query('UPDATE pedidos_web SET pago_info=$2 WHERE numero_pedido=$1', [num, JSON.stringify(pInfo || { vacio:true })]);
        await pool.query(
          `UPDATE pedidos_web SET cedula_ruc   = COALESCE(NULLIF($1,''), cedula_ruc),
                                  telefono     = COALESCE(NULLIF($2,''), telefono),
                                  productos    = CASE WHEN $3::text <> '[]' THEN $3 ELSE productos END,
                                  email        = COALESCE(NULLIF($5,''), email),
                                  direccion    = COALESCE(NULLIF($6,''), direccion),
                                  ciudad       = COALESCE(NULLIF($7,''), ciudad),
                                  provincia_env= COALESCE(NULLIF($8,''), provincia_env),
                                  nota_cliente = COALESCE(NULLIF($9,''), nota_cliente),
                                  metodo_pago  = COALESCE(NULLIF($10,''), metodo_pago)
           WHERE numero_pedido = $4`,
          [ced, tel, JSON.stringify(prods), num, mail, dir, ciu, prov, nota, pago]);
        if (ced) actualizados++;
      } catch(e) {}
    }
    if (actualizados) console.log(`✓ Cédulas completadas desde WooCommerce: ${actualizados} pedido(s)`);
    return { ok:true, revisados: r.rows.length, actualizados };
  } catch(e) { console.error('Error completando pedidos desde Woo:', e.message); return { ok:false, error:e.message }; }
}
// ─── PEDIDOS DIRECTO DESDE LA API DE WOOCOMMERCE ─────────────────────────────
// No depende del correo: cada minuto se piden a WooCommerce los pedidos de las últimas
// 48 horas y los que no estén en la app se agregan (con push de "Nuevo pedido"). Los que
// ya están no se tocan (ni facturado ni prefactura). El correo sigue funcionando como
// respaldo; los dos usan el número de pedido, así que nunca se duplica.
// Capital de cada provincia (respaldo para ubicar sectores cuando la ciudad aún no tiene ninguno)
const PROV_CAPITAL_COORD = { 'PICHINCHA':{lat:-0.1807,lng:-78.4678}, 'GUAYAS':{lat:-2.1700,lng:-79.9224}, 'AZUAY':{lat:-2.9006,lng:-79.0045}, 'TUNGURAHUA':{lat:-1.2491,lng:-78.6168},
  'CHIMBORAZO':{lat:-1.6636,lng:-78.6546}, 'LOJA':{lat:-3.9931,lng:-79.2042}, 'IMBABURA':{lat:0.3517,lng:-78.1223}, 'CARCHI':{lat:0.8119,lng:-77.7173}, 'COTOPAXI':{lat:-0.9352,lng:-78.6155},
  'LOS RÍOS':{lat:-1.8022,lng:-79.5344}, 'MANABÍ':{lat:-1.0546,lng:-80.4545}, 'EL ORO':{lat:-3.2581,lng:-79.9554}, 'ESMERALDAS':{lat:0.9682,lng:-79.6517}, 'SANTO DOMINGO':{lat:-0.2530,lng:-79.1754},
  'PASTAZA':{lat:-1.4924,lng:-78.0024}, 'NAPO':{lat:-0.9938,lng:-77.8129}, 'SUCUMBÍOS':{lat:0.0847,lng:-76.8828}, 'ORELLANA':{lat:-0.4625,lng:-76.9842}, 'MORONA SANTIAGO':{lat:-2.3087,lng:-78.1114},
  'ZAMORA CHINCHIPE':{lat:-4.0692,lng:-78.9567}, 'BOLÍVAR':{lat:-1.5905,lng:-79.0024}, 'CAÑAR':{lat:-2.7397,lng:-78.8486}, 'SANTA ELENA':{lat:-2.2262,lng:-80.8587}, 'GALÁPAGOS':{lat:-0.7393,lng:-90.3138} };
let PINES_JOB = { enCurso:false, total:0, hechos:0, ok:0, fallos:0, error:null };
let WOO_PEDIDOS_ESTADO = { ultimo: null, ok: null, nuevos: 0, revisados: 0, error: null };
const WOO_ESTADOS_IGNORADOS = new Set(['pending','failed','cancelled','refunded','checkout-draft','trash','draft']);
// Guarda un pedido de WooCommerce si es nuevo (lo usan la consulta periódica y el webhook).
// Devuelve true si entró como pedido nuevo.
async function guardarOrdenWoo(o, base){
  if (!o || WOO_ESTADOS_IGNORADOS.has(String(o.status || ''))) return false;
  const num = String(o.number || o.id || '').trim(); if (!num) return false;
  // Día del pedido = cuando se PAGÓ (es cuando WooCommerce manda el correo "Nuevo
  // pedido"); si aún no tiene fecha de pago, cuando se creó.
  const fecha = String(o.date_paid || o.date_created || '').substring(0, 10) || new Date().toISOString().substring(0, 10);
  const ya = await pool.query('SELECT fecha, email_uid, facturado, prefactura_doc FROM pedidos_web WHERE numero_pedido=$1', [num]);
  if (ya.rows.length) {
    // Si lo trajo esta misma sincronización con la fecha de creación y todavía no se
    // ha tocado (sin prefactura ni factura), se pasa al día en que se pagó
    const x = ya.rows[0];
    const f0 = x.fecha instanceof Date ? `${x.fecha.getFullYear()}-${String(x.fecha.getMonth()+1).padStart(2,'0')}-${String(x.fecha.getDate()).padStart(2,'0')}` : String(x.fecha || '').substring(0, 10);
    if (x.email_uid === 'woo-api' && !x.facturado && !x.prefactura_doc && f0 !== fecha)
      await pool.query('UPDATE pedidos_web SET fecha=$2 WHERE numero_pedido=$1', [num, fecha]);
    return false;
  }
  const b = o.billing || {}, sh = o.shipping || {};
  const cliente = [b.first_name, b.last_name].filter(Boolean).join(' ').trim() || String(b.company || '').trim() || '—';
  const prods = (o.line_items || []).map(it => {
    const cant = parseFloat(it.quantity || 0);
    const tot = Math.round((parseFloat(it.total || 0) + parseFloat(it.total_tax || 0)) * 100) / 100;
    return { sku: it.sku || '', nombre: it.name || '', cantidad: cant, total: tot, precio: cant ? Math.round(tot / cant * 100) / 100 : tot };
  });
  const subtotal = (o.line_items || []).reduce((a, it) => a + parseFloat(it.subtotal || 0), 0);
  let tel = String(b.phone || '').replace(/\D/g,'');
  if (/^593\d{9}$/.test(tel)) tel = '0' + tel.substring(3);      // +593 98… → 098… (como en el correo)
  tel = tel.substring(0, 20);
  const dir = [sh.address_1 || b.address_1, sh.address_2 || b.address_2].filter(Boolean).join(' · ').substring(0, 390);
  const ins = await pool.query(
    `INSERT INTO pedidos_web (numero_pedido, fecha, cliente_nombre, cedula_ruc, telefono, subtotal, total, productos, email_uid,
       email, direccion, ciudad, provincia_env, nota_cliente, metodo_pago)
     VALUES ($1,$2,$3,$4,$5,$6,$7,$8,'woo-api',$9,$10,$11,$12,$13,$14)
     ON CONFLICT (numero_pedido) DO NOTHING RETURNING id`,
    [num, fecha, cliente.substring(0, 490), cedulaDesdeOrdenWoo(o) || null, tel || null,
     Math.round(subtotal * 100) / 100, parseFloat(o.total || 0), JSON.stringify(prods),
     String(b.email || '').substring(0, 190) || null, dir || null, String(sh.city || b.city || '').substring(0, 140) || null,
     String(sh.state || b.state || '').substring(0, 140) || null, String(o.customer_note || '').substring(0, 900) || null,
     String(o.payment_method_title || o.payment_method || '').substring(0, 115) || null]);
  if (ins.rows.length) {
    try { const pInfo = await pagoInfoDeOrdenWoo(o, base);
      if (pInfo) await pool.query('UPDATE pedidos_web SET pago_info=$2 WHERE numero_pedido=$1', [num, JSON.stringify(pInfo)]); } catch(e) {}
    console.log(`🛒 Nuevo pedido #${num} desde WooCommerce (${base.origen || 'API'}) — enviando push`);
    enviarPushATodos({ title: 'Nuevo pedido', body: `${cliente.substring(0, 90)}\n$${parseFloat(o.total || 0).toFixed(2)}`, tag: `pedido-${num}`, url: '/' }).catch(() => {});
    return true;
  }
  return false;
}
async function sincronizarPedidosDesdeWoo(horas = 48){
  const WOO_URL0 = (process.env.WOO_URL || '').trim();
  const mU = WOO_URL0.match(/https?:\/\/[^\s"']+/);
  const WOO_URL = (mU ? mU[0] : WOO_URL0).replace(/\/+$/, '');
  const CK = process.env.WOO_CK || process.env.WC_CONSUMER_KEY || '';
  const CS = process.env.WOO_CS || process.env.WC_CONSUMER_SECRET || '';
  if (!WOO_URL || !CK || !CS) { WOO_PEDIDOS_ESTADO = { ...WOO_PEDIDOS_ESTADO, ultimo: new Date().toISOString(), ok:false, error:'Faltan credenciales de WooCommerce' }; return WOO_PEDIDOS_ESTADO; }
  if (wooPausado()) { WOO_PEDIDOS_ESTADO = { ...WOO_PEDIDOS_ESTADO, ultimo: new Date().toISOString(), ok:false, error:'WooCommerce pidió esperar (429); se reintenta solo' }; return WOO_PEDIDOS_ESTADO; }
  try {
    const desde = new Date(Date.now() - horas * 3600 * 1000).toISOString().substring(0, 19);
    const ordenes = [];
    for (let pag = 1; pag <= 3; pag++) {
      const url = `${WOO_URL}/wp-json/wc/v3/orders?after=${encodeURIComponent(desde)}&per_page=50&page=${pag}&orderby=date&order=desc&consumer_key=${encodeURIComponent(CK)}&consumer_secret=${encodeURIComponent(CS)}`;
      const r = await fetch(url, { headers: { 'Accept':'application/json' } });
      if (wooMarcar429(r)) throw new Error('WooCommerce pidió esperar (429); se reintenta en 15 min');
      if (!r.ok) throw new Error('WooCommerce respondió HTTP ' + r.status);
      const lista = await r.json();
      if (!Array.isArray(lista)) throw new Error('Respuesta inesperada de WooCommerce');
      ordenes.push(...lista);
      if (lista.length < 50) break;
    }
    let nuevos = 0;
    const base = { url: WOO_URL, ck: CK, cs: CS, origen: 'consulta' };
    for (const o of ordenes) { if (await guardarOrdenWoo(o, base)) nuevos++; }
    WOO_PEDIDOS_ESTADO = { ultimo: new Date().toISOString(), ok: true, nuevos, revisados: ordenes.length, error: null };
    if (nuevos) console.log(`✓ Pedidos desde WooCommerce: ${nuevos} nuevo(s) de ${ordenes.length} revisados`);
  } catch(e) {
    WOO_PEDIDOS_ESTADO = { ...WOO_PEDIDOS_ESTADO, ultimo: new Date().toISOString(), ok: false, error: e.message };
    console.error('Pedidos desde WooCommerce:', e.message);
  }
  return WOO_PEDIDOS_ESTADO;
}
// Con el webhook activo los pedidos llegan al instante; la consulta queda de respaldo
// cada 15 min. Si el webhook no ha avisado nada en la última hora, se consulta cada 3 min.
let WOO_WEBHOOK_ULTIMO = 0, WOO_CONSULTA_ULTIMA = 0;
setTimeout(() => { WOO_CONSULTA_ULTIMA = Date.now(); sincronizarPedidosDesdeWoo(24).catch(e => console.error(e)); }, 20 * 1000);
setInterval(() => {
  const webhookVivo = Date.now() - WOO_WEBHOOK_ULTIMO < 60 * 60 * 1000;
  if (webhookVivo && Date.now() - WOO_CONSULTA_ULTIMA < 15 * 60 * 1000) return;
  WOO_CONSULTA_ULTIMA = Date.now();
  sincronizarPedidosDesdeWoo(24).catch(e => console.error(e));
}, 3 * 60 * 1000);

setTimeout(() => completarPedidosDesdeWoo(5).catch(e=>console.error(e)), 90 * 1000);
setInterval(() => completarPedidosDesdeWoo(5).catch(e=>console.error(e)), 5 * 60 * 1000);

// ─── CRÉDITO DE CLIENTES (cupo y días) desde Contifico ──────────────────────
let CREDITO_CACHE = {};
// Nombre comercial de Contifico. Se llena en el mismo barrido de personas que hace
// sincronizarCreditos(), así que no cuesta ni una llamada extra a la API.
// Se guarda por cédula/RUC y también por razón social, porque hay paneles que solo
// tienen el nombre del cliente a mano.
let COMERCIAL_CACHE = {};        // digitos -> nombre comercial
let COMERCIAL_POR_NOMBRE = {};   // razón social en mayúsculas -> nombre comercial
let CREDITO_SYNC_AT = null;
let CREDITO_SYNC_LOG = { estado:'sin correr', paginas:0, personas:0, error:null };
async function sincronizarCreditos(){
  if (!API_KEY) { CREDITO_SYNC_LOG = { estado:'sin API_KEY', paginas:0, personas:0, error:'CONTIFICO_API_KEY no configurada' }; return; }
  try {
    const personas = [];
    let nextUrl = 'https://api.contifico.com/sistema/api/v2/persona/?page_size=100';
    let pag = 0;
    while (nextUrl && pag < 500) {
      const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      if (!resp.ok) { CREDITO_SYNC_LOG = { estado:'HTTP '+resp.status, paginas:pag, personas:personas.length, error:(await resp.text().catch(()=>'')).slice(0,300) }; break; }
      const data = await resp.json();
      if (Array.isArray(data)) { personas.push(...data); nextUrl = null; }
      else { personas.push(...(data.results || [])); nextUrl = data.next || null; }
      pag++;
    }
    const mapa = {};
    const comercial = {}, comercialNom = {};
    personas.forEach(p => {
      // Solo interesa cuando aporta algo distinto a la razón social
      const nc = String(p.nombre_comercial || '').trim();
      const rs = String(p.razon_social || '').trim();
      if (nc && nc.toUpperCase() !== rs.toUpperCase()) {
        [p.cedula, p.ruc].forEach(v => {
          const d = String(v || '').replace(/\D/g, '');
          if (d) { comercial[d] = nc; if (d.length === 13) comercial[d.substring(0,10)] = nc; }
        });
        if (rs) comercialNom[rs.toUpperCase()] = nc;
      }
      const info = {
        cupo: parseFloat(p.cupo_credito) || 0,
        dias: parseInt(p.dias_credito) || 0,
        aplica: String(p.aplicar_cupo) === 'True' || p.aplicar_cupo === true,
        nombre: p.razon_social || ''
      };
      [p.cedula, p.ruc].forEach(v => {
        const d = String(v || '').replace(/\D/g, '');
        if (d) { mapa[d] = info; if (d.length === 13) mapa[d.substring(0,10)] = info; }
      });
    });
    if (Object.keys(comercial).length || Object.keys(comercialNom).length) {
      COMERCIAL_CACHE = comercial;
      COMERCIAL_POR_NOMBRE = comercialNom;
      console.log(`✓ Nombres comerciales: ${Object.keys(comercialNom).length} clientes`);
    }
    if (Object.keys(mapa).length) {
      CREDITO_CACHE = mapa;
      CREDITO_SYNC_AT = new Date().toISOString();
      const conCupo = personas.filter(p => (parseFloat(p.cupo_credito)||0) > 0).length;
      CREDITO_SYNC_LOG = { estado:'ok', paginas:pag, personas:personas.length, con_cupo:conCupo, error:null };
      console.log(`✓ Créditos: ${personas.length} personas · ${conCupo} con cupo asignado`);
    } else if (CREDITO_SYNC_LOG.estado === 'sin correr') {
      CREDITO_SYNC_LOG = { estado:'respuesta vacía', paginas:pag, personas:personas.length, error:'Contifico no devolvió personas' };
    }
  } catch(e) { CREDITO_SYNC_LOG = { estado:'excepción', paginas:0, personas:0, error:e.message }; console.error('Error sincronizando créditos:', e.message); }
}
// Obliga a todo el equipo a renovar su contraseña una vez. Para repetirlo, se sube
// el número del marcador: así no se dispara en cada despliegue, solo cuando hace falta.
//   v1 — 23/09/2026: las claves estaban en texto plano y la base era descargable sin sesión.
//   v2 — 23/10/2026: incidente de Railway del 21/10. Los respaldos en Drive y Backblaze
//        anteriores al 23/09 contienen la tabla de usuarios con las contraseñas legibles,
//        y las claves de esos dos servicios estaban guardadas en Railway.
const MARCADOR_CAMBIO_CLAVE = 'forzar_cambio_clave_v2';
setTimeout(async () => {
  try {
    const hecho = await getConfigApp(MARCADOR_CAMBIO_CLAVE, null);
    if (hecho) return;
    const r = await pool.query('UPDATE usuarios SET debe_cambiar_clave = true WHERE activo = true');
    await setConfigApp(MARCADOR_CAMBIO_CLAVE, new Date().toISOString());
    console.log('🔐 Se pidió renovar la contraseña a ' + r.rowCount + ' usuarios.');
  } catch(e) { console.error('No se pudo marcar el cambio de clave:', e.message); }
}, 8 * 1000);

// El acceso a Configuración pasó de ser implícito por ser admin a ser un permiso más
// ("configuracion"), para poder tener un admin que ve toda la operación pero no entra a
// la configuración de la app. Esta migración se lo da UNA SOLA VEZ a los admin que ya
// existían, para que nadie pierda el acceso al desplegar. Va con marcador porque si
// corriera en cada arranque devolvería el permiso a quien se lo hayan quitado.
const MARCADOR_PERMISO_CONFIG = 'permiso_configuracion_v1';
setTimeout(async () => {
  try {
    if (await getConfigApp(MARCADOR_PERMISO_CONFIG, null)) return;
    const r = await pool.query(`
      UPDATE usuarios
         SET modulos = CASE WHEN COALESCE(modulos,'') = '' THEN 'configuracion'
                            ELSE modulos || ',configuracion' END
       WHERE rol = 'admin'
         AND (',' || COALESCE(modulos,'') || ',') NOT LIKE '%,configuracion,%'`);
    await setConfigApp(MARCADOR_PERMISO_CONFIG, new Date().toISOString());
    console.log('🔧 Permiso "configuracion" otorgado a ' + r.rowCount + ' admin(s) existentes.');
  } catch(e) { console.error('No se pudo migrar el permiso de configuración:', e.message); }
}, 10 * 1000);

setTimeout(() => sincronizarCreditos(), 15 * 1000);
setInterval(() => sincronizarCreditos(), 60 * 60 * 1000);

// Consulta en vivo a Contifico el crédito de una cédula/RUC puntual (con TTL corto)
const CREDITO_VIVO = {};   // digitos -> { info, ts }
const CREDITO_VIVO_TTL = 10 * 60 * 1000;
async function creditoEnVivo(digitos) {
  const d = String(digitos || '').replace(/\D/g, '');
  if (!d || !API_KEY) return null;
  const ca = CREDITO_VIVO[d];
  if (ca && (Date.now() - ca.ts) < CREDITO_VIVO_TTL) return ca.info;
  let info = null;
  for (const campo of (d.length === 13 ? ['ruc','cedula'] : ['cedula','ruc'])) {
    try {
      const rr = await fetch(`https://api.contifico.com/sistema/api/v1/persona/?${campo}=${d}&page_size=5`, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      if (!rr.ok) continue;
      const dd = await rr.json();
      const lista = Array.isArray(dd) ? dd : (dd.results || []);
      if (!lista.length) continue;
      // Si hay varias fichas de la misma persona, nos quedamos con la de mayor cupo
      const mejor = lista.slice().sort((a,b) => (parseFloat(b.cupo_credito)||0) - (parseFloat(a.cupo_credito)||0))[0];
      info = {
        cupo: parseFloat(mejor.cupo_credito) || 0,
        dias: parseInt(mejor.dias_credito) || 0,
        aplica: String(mejor.aplicar_cupo) === 'True' || mejor.aplicar_cupo === true,
        nombre: mejor.razon_social || ''
      };
      break;
    } catch(e) {}
  }
  CREDITO_VIVO[d] = { info, ts: Date.now() };
  if (info && info.cupo > 0) { CREDITO_CACHE[d] = info; if (d.length === 13) CREDITO_CACHE[d.substring(0,10)] = info; }
  return info;
}

async function sincronizarInstitutos(){
  if (!API_KEY) return { ok:false, error:'CONTIFICO_API_KEY no configurada' };
  const campo = await getConfigApp('instituto_campo', 'adicional2_cliente');
  // Leer TODAS las personas de Contifico (paginado v2, fallback v1)
  const personasApi = [];
  let nextUrl = 'https://api.contifico.com/sistema/api/v2/persona/?page_size=100';
  let paginas = 0;
  try {
    while (nextUrl && paginas < 500) {
      const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      if (!resp.ok) throw new Error('HTTP ' + resp.status);
      const data = await resp.json();
      if (Array.isArray(data)) { personasApi.push(...data); nextUrl = null; }
      else { personasApi.push(...(data.results || [])); nextUrl = data.next || null; }
      paginas++;
    }
  } catch (e) {
    try {
      const resp = await fetch('https://api.contifico.com/sistema/api/v1/persona/?es_cliente=true', { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      const data = await resp.json();
      if (Array.isArray(data)) personasApi.push(...data); else throw e;
    } catch (e2) {
      console.error('Error leyendo personas de Contifico:', e.message);
      return { ok:false, error:'No se pudo leer personas de Contifico: ' + e.message };
    }
  }
  // Diagnóstico: cuántas personas tienen valor en cada campo adicional
  const conteo = {}; const ejemplos = {};
  CAMPOS_ADICIONALES.forEach(c => {
    conteo[c] = 0; ejemplos[c] = [];
    personasApi.forEach(pa => {
      const v = String(pa[c] || '').trim();
      if (v) { conteo[c]++; if (ejemplos[c].length < 5 && !ejemplos[c].includes(v)) ejemplos[c].push(v); }
    });
  });
  const alumnas = personasApi
    .map(pa => ({
      valor: String(pa[campo] || '').trim().toUpperCase(),
      cedula: String(pa.cedula || '').replace(/\D/g, ''),
      ruc: String(pa.ruc || '').replace(/\D/g, ''),
      nombre: String(pa.razon_social || pa.nombre_comercial || '').trim()
    }))
    .filter(a => a.valor);
  // Reset y re-aplicación (sync completo = fuente de verdad es Contifico)
  await pool.query('UPDATE personas SET instituto=NULL WHERE instituto IS NOT NULL');
  let actualizadas = 0, insertadas = 0;
  for (const a of alumnas) {
    let hecho = false;
    if (a.cedula) {
      const r = await pool.query('UPDATE personas SET instituto=$1 WHERE cedula=$2', [a.valor, a.cedula]);
      if (r.rowCount > 0) { actualizadas += r.rowCount; hecho = true; }
    }
    if (!hecho && a.ruc) {
      const r = await pool.query('UPDATE personas SET instituto=$1 WHERE ruc=$2', [a.valor, a.ruc]);
      if (r.rowCount > 0) { actualizadas += r.rowCount; hecho = true; }
    }
    if (!hecho && a.nombre) {
      const r = await pool.query('UPDATE personas SET instituto=$1 WHERE LOWER(razon_social)=LOWER($2)', [a.valor, a.nombre]);
      if (r.rowCount > 0) { actualizadas += r.rowCount; hecho = true; }
    }
    if (!hecho) {
      await pool.query("INSERT INTO personas(cedula,ruc,razon_social,instituto,origen) VALUES($1,$2,$3,$4,'institutos')",
        [a.cedula || null, a.ruc || null, a.nombre || '—', a.valor]);
      insertadas++;
    }
  }
  INSTITUTOS_ULTIMA_SYNC = new Date().toISOString();
  console.log(`✓ Institutos sync: ${alumnas.length} alumnas (campo ${campo}) de ${personasApi.length} personas — ${actualizadas} actualizadas, ${insertadas} insertadas`);
  return { ok:true, alumnas: alumnas.length, actualizadas, insertadas, campo, personas_leidas: personasApi.length, conteo_por_campo: conteo, ejemplos_por_campo: ejemplos };
}
// ─── BODEGAS: stock por producto de Bodega POS y Bodega Casa ────────────────
let BODEGAS_SYNC = { enCurso: false, procesados: 0, total: 0 };

// Solo las 4 marcas propias, sin combos/armados: se excluyen las "Promo ...",
// las "Línea ..." (líneas completas = combos) y el Kit Básico de Ziaja Pro
function filtrarProductosBodega(lista){
  const MARCAS_BODEGA = ['BIOSKIN','ERAYBA','ZIAJA','ZIAJAPRO'];
  return lista.filter(pr => {
    const marcaN = String(pr.marca||'').toUpperCase().replace(/\s+/g,'');
    if (!MARCAS_BODEGA.includes(marcaN)) return false;
    const nombreN = String(pr.nombre||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().trim();
    if (nombreN.includes('PROMO')) return false;       // Promo Kit / Promo Línea Completa (todas las marcas)
    if (nombreN.startsWith('LINEA ')) return false;    // Línea Acai Berry, Línea Completa Curls, etc. (combos)
    if (/\bKITS?\b/.test(nombreN)) return false;      // Kits (Ziaja Pro, Bioskin, etc.) — no son productos en sí
    return true;
  });
}

async function sincronizarBodegas(){
  if (BODEGAS_SYNC.enCurso) return { ok:false, error:'Sincronización ya en curso' };
  if (!API_KEY) return { ok:false, error:'CONTIFICO_API_KEY no configurada' };
  const ids = Object.keys(catalogoProductos || {});
  if (ids.length === 0) return { ok:false, error:'El catálogo de productos aún no está cargado — intenta en un minuto' };
  BODEGAS_SYNC = { enCurso: true, procesados: 0, total: ids.length };
  let guardados = 0, errores = 0;
  try {
    for (const pid of ids) {
      BODEGAS_SYNC.procesados++;
      try {
        // Contifico limita las peticiones seguidas. Antes se pedía el stock de los ~200
        // productos de golpe y, en cuanto empezaba a estrangular, el resto fallaba en
        // silencio: esos productos se quedaban con la cantidad de la última vez que sí
        // respondió, a veces de semanas atrás, y la app mostraba un número inventado
        // mientras decía "sincronizado hoy". Ahora se reintenta y se respira entre uno
        // y otro, y lo que falla queda contado y a la vista en el panel.
        let bodegas = null;
        for (let intento = 0; intento < 3 && bodegas === null; intento++) {
          if (intento) await new Promise(r => setTimeout(r, [0, 1500, 4000][intento]));
          try {
            const resp = await fetch(`https://api.contifico.com/sistema/api/v1/producto/${pid}/stock/`, {
              headers: { 'Authorization': API_KEY, 'Accept': 'application/json' }
            });
            if (!resp.ok) continue;
            const j = await resp.json();
            if (Array.isArray(j)) bodegas = j;
          } catch(e) { /* se reintenta */ }
        }
        await new Promise(r => setTimeout(r, 120));   // respiro entre productos
        if (bodegas === null) { errores++; BODEGAS_SYNC.errores = errores; continue; }
        // Solo interesan Bodega POS y Bodega Casa
        const relevantes = bodegas.filter(b => /pos|casa/i.test(String(b.bodega_nombre||'')));
        const info = catalogoProductos[pid] || {};
        // Borrar lo que Contifico ya NO reporta para este producto. Sin esto, cuando un
        // producto desaparecía de una bodega (se agotaba, quedaba en negativo o dejaba de
        // listarse), la fila vieja se quedaba viva para siempre y la app seguía mostrando
        // una cantidad que ya no existía. Era el caso de BSK09.
        const nombres = relevantes.map(b => String(b.bodega_nombre||'').substring(0,190));
        await pool.query(
          `DELETE FROM stock_bodegas
            WHERE producto_id=$1
              AND (bodega ILIKE '%pos%' OR bodega ILIKE '%casa%')
              AND NOT (bodega = ANY($2::text[]))`, [pid, nombres]);
        for (const b of relevantes) {
          await pool.query(
            `INSERT INTO stock_bodegas(producto_id, codigo, nombre, marca, bodega, cantidad, actualizado_at)
             VALUES($1,$2,$3,$4,$5,$6,NOW())
             ON CONFLICT (producto_id, bodega) DO UPDATE SET
               codigo=$2, nombre=$3, marca=$4, cantidad=$6, actualizado_at=NOW()`,
            [pid, info.codigo||'', info.nombre||'', info.marca||'', String(b.bodega_nombre||'').substring(0,190), parseFloat(b.cantidad||0)]
          );
          guardados++;
        }
      } catch(e) { errores++; BODEGAS_SYNC.errores = errores; }
    }
    await setConfigApp('bodegas_ultima_sync', new Date().toISOString());
    // Se guarda también cuántos productos no se pudieron leer, para poder avisarlo en el
    // panel: una sincronización con fallos no es una sincronización buena.
    await setConfigApp('bodegas_ultimo_resultado', JSON.stringify({
      at: new Date().toISOString(), productos: ids.length, guardados, errores }));
    // La Proyección (Inventario) se alimenta de estas mismas cantidades: reconstruir
    await reconstruirInventarioDesdeBodegas();
    console.log(`✓ Bodegas sync: ${ids.length} productos, ${guardados} registros, ${errores} errores`);
    return { ok:true, productos: ids.length, guardados, errores };
  } finally {
    BODEGAS_SYNC.enCurso = false;
  }
}

// Reemplaza el antiguo Excel de saldos: el stock de la Proyección es la suma de
// Bodega POS + Bodega Casa sincronizadas desde Contifico, con corte = hoy.
async function reconstruirInventarioDesdeBodegas(){
  try {
    const r = await pool.query('SELECT producto_id, codigo, cantidad FROM stock_bodegas');
    if (r.rows.length === 0) return;
    const productos = {};
    r.rows.forEach(row => {
      if (!productos[row.producto_id]) productos[row.producto_id] = { cantidad: 0, sku: row.codigo || '' };
      productos[row.producto_id].cantidad += parseFloat(row.cantidad) || 0; // POS + Casa
    });
    const fechaCorte = new Date().toLocaleDateString('en-CA', { timeZone: 'America/Guayaquil' });
    INVENTARIO_CACHE = { fecha_corte: fechaCorte, productos };
    INVENTARIO_CACHE_TS = new Date().toISOString();
    await pool.query(
      `INSERT INTO inventario_data(id_unico, fecha_corte, datos, actualizado_at) VALUES('principal',$1,$2,NOW())
       ON CONFLICT (id_unico) DO UPDATE SET fecha_corte=$1, datos=$2, actualizado_at=NOW()`,
      [fechaCorte, JSON.stringify(INVENTARIO_CACHE)]
    );
    console.log(`✓ Proyección reconstruida desde bodegas: ${Object.keys(productos).length} productos, corte ${fechaCorte}`);
  } catch(e) { console.error('Error reconstruyendo proyección desde bodegas:', e.message); }
}

// Sync diario: al arrancar (si los datos tienen más de 20h) y chequeo cada 6 horas
async function chequearSyncBodegas(){
  try {
    const ult = await getConfigApp('bodegas_ultima_sync', null);
    if (!ult || (Date.now() - new Date(ult).getTime()) > 20*60*60*1000) {
      sincronizarBodegas().catch(e => console.error('Error sync bodegas:', e.message));
    }
  } catch(e) {}
}
setTimeout(chequearSyncBodegas, 120000);
setInterval(chequearSyncBodegas, 6 * 60 * 60 * 1000);

setTimeout(() => sincronizarInstitutos().catch(e => console.error('Error sync institutos inicial:', e.message)), 40000);
setInterval(() => sincronizarInstitutos().catch(e => console.error('Error sync institutos:', e.message)), 12 * 60 * 60 * 1000);

sincronizarHoy().catch(e => console.error('Error sync inicial:', e.message));
// Cada 5 minutos: solo consulta los documentos de HOY (una o dos páginas), así que es
// barato. Antes corría cada hora y una factura emitida en Contifico podía tardar hasta
// 60 minutos en aparecer en la app.
setInterval(() => sincronizarHoy().catch(e => console.error('Error sync:', e.message)), 5 * 60 * 1000);

// Sync de pedidos web: revisa la casilla pedidos@cosetika.com cada 10 minutos
setTimeout(() => sincronizarPedidosWeb().catch(e => console.error('Error sync pedidos inicial:', e.message)), 15000);
setInterval(() => sincronizarPedidosWeb().catch(e => console.error('Error sync pedidos:', e.message)), 30 * 1000);

// ─── FUSIÓN INCREMENTAL: ventas del MES EN CURSO dentro de DATA_CACHE (cada 15 min) ──
// Recalcula desde cero el mes actual completo (rápido: solo ese mes, no 18 meses) y
// reemplaza limpiamente esa porción en cada cliente, dejando el resto del historial intacto.
function consolidarMarcasAnio(lista){
  const mapa = {};
  lista.forEach(x=>{
    const k = x.anio+'|'+x.marca;
    if(!mapa[k]) mapa[k] = { anio:x.anio, marca:x.marca, total:0 };
    mapa[k].total += x.total;
  });
  return Object.values(mapa).map(x=>({...x, total: Math.round(x.total*100)/100}));
}
function consolidarMarcasMes(lista){
  const mapa = {};
  lista.forEach(x=>{
    const k = x.anio+'|'+x.mes+'|'+x.marca;
    if(!mapa[k]) mapa[k] = { anio:x.anio, mes:x.mes, marca:x.marca, total:0 };
    mapa[k].total += x.total;
  });
  return Object.values(mapa).map(x=>({...x, total: Math.round(x.total*100)/100}));
}

function consolidarProductosMes(lista){
  const mapa = {};
  lista.forEach(x=>{
    const k = x.anio+'|'+x.mes+'|'+(x.id||x.nombre);
    if(!mapa[k]) mapa[k] = { anio:x.anio, mes:x.mes, id:x.id, nombre:x.nombre, marca:x.marca, cantidad:0, total:0 };
    mapa[k].cantidad += x.cantidad;
    mapa[k].total += x.total;
  });
  return Object.values(mapa).map(x=>({...x, cantidad: Math.round(x.cantidad*100)/100, total: Math.round(x.total*100)/100}));
}

// Nota de crédito: la API de Contifico puede reportar el tipo como 'NC', 'NCR', 'N/C'
// o el nombre completo — reconocer TODAS las variantes (un 'NC' exacto dejaba pasar
// notas de crédito como si fueran ventas positivas)
// Documentos que NO son ventas reales: cotización, proforma y PREFACTURA (las que crea
// la app desde los pedidos web). Sin esto, las prefacturas inflaban ventas y facturas.
function noEsVenta(d) {
  const t = String((d && d.tipo_documento) || '').toUpperCase().trim();
  const tr = String((d && d.tipo_registro) || '').toUpperCase().trim();
  // DAC = documento de anticipo de cliente. NO es una venta: el propio reporte de Contifico
  // lo lista aparte, en la línea "Anticipos", y no lo suma al total de ventas. Hasta ahora
  // quedaba fuera solo porque los anticipos no llevan vendedora asignada — un accidente, no
  // una regla. Bastaba que alguien le pusiera vendedora a uno para inflar las ventas del mes.
  return t === 'COT' || t === 'PRO' || t === 'PRE' || t === 'DAC'
      || tr === 'PRE' || tr === 'PRO' || tr === 'COT' || tr === 'DAC';
}

function esNotaCredito(d) {
  const t = String((d && d.tipo_documento) || '').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
  // 'NCT' es el código real que usa Contifico; startsWith cubre NC/NCR/NCT y futuros
  return t === 'N/C' || t.startsWith('NC') || t.includes('CREDITO');
}

let regenerandoEnProceso = false;

async function fusionarMesActualEnCache() {
  if (!DATA_CACHE || Object.keys(DATA_CACHE).length === 0) return;
  if (regenerandoEnProceso) { console.log('Fusión incremental omitida: regeneración en curso'); return; }
  regenerandoEnProceso = true;
  try {
    const hoy = nowEC();
    const anioActual = hoy.getFullYear();
    const mesActual = hoy.getMonth() + 1;
    const desde = fmtDateEC(new Date(anioActual, hoy.getMonth(), 1));
    const hasta = fmtDateEC(hoy);

    // Obtener data del año completo hasta hoy desde Contifico
    const fi = `${anioActual}-01-01`;
    const dataMes = await generarDataJson(fi, hasta);

    // Reemplazar DATA_CACHE completamente con datos frescos del año actual
    // Esto evita cualquier acumulación o duplicación — siempre es la fuente de verdad
    Object.entries(dataMes).forEach(([vendNom, clientesFrescos]) => {
      DATA_CACHE[vendNom] = clientesFrescos;
    });

    // Reordenar
    Object.keys(DATA_CACHE).forEach(v => DATA_CACHE[v].sort((a,b)=>b.total-a.total));
    await guardarDataEnDB(DATA_CACHE);
    try { await setConfigApp('data_hasta', hasta); PEND_CACHE = { ts:0, clave:'', data:null }; } catch(e) {}
    console.log(`✓ Fusión completa (${fi} - ${hasta}): ${Object.keys(DATA_CACHE).length} vendedoras`);
  } catch(e) {
    console.error('Error en fusión:', e.message);
  }
  regenerandoEnProceso = false;
}
// DESACTIVADO: esta fusión cada 15 min chocaba con la regeneración nocturna (mismo candado
// regenerandoEnProceso) y hacía que la regen de las 2 AM se saltara aleatoriamente. Las ventas
// de hoy ya viven en el caché en vivo (sincronizarHoy) — este proceso era redundante.
// setInterval(() => fusionarMesActualEnCache().catch(e => console.error(e)), 15 * 60 * 1000);

// ─── FUSIÓN: AÑO EN CURSO completo dentro de DATA_CACHE (regeneración diaria 2 AM) ──
// Misma idea que fusionarMesActualEnCache, pero reemplaza el AÑO actual completo en vez de
// solo el mes en curso. Así la regeneración nocturna corrige cualquier dato retroactivo del
// año en curso (ej. una factura de marzo editada/anulada en Contifico) sin tener que volver
// a traer ni tocar años anteriores (2025 y previos), que ya están cerrados y no cambian.
async function fusionarAnioActualEnCache(anioActual, dataAnio) {
  // Paso 1: quitar de DATA_CACHE cualquier dato del año actual (será reemplazado limpio)
  Object.keys(DATA_CACHE).forEach(vendNom => {
    DATA_CACHE[vendNom].forEach(cli => {
      const freqAnioViejo = (cli.frecuencia||[]).filter(f=>f.anio===anioActual);
      const totalAnioViejo = freqAnioViejo.reduce((a,f)=>a+f.total,0);
      const subtotalAnioViejo = freqAnioViejo.reduce((a,f)=>a+f.subtotal,0);
      const comprasAnioViejo = freqAnioViejo.reduce((a,f)=>a+f.compras,0);
      cli.total = Math.round((cli.total - totalAnioViejo)*100)/100;
      cli.subtotal = Math.round((cli.subtotal - subtotalAnioViejo)*100)/100;
      cli.num_compras = Math.max(0, (cli.num_compras||0) - comprasAnioViejo);
      cli.frecuencia = (cli.frecuencia||[]).filter(f => f.anio!==anioActual);
      cli.frecuencia_dia = (cli.frecuencia_dia||[]).filter(f => f.anio!==anioActual);
      cli.marcas_anio = (cli.marcas_anio||[]).filter(ma => ma.anio!==anioActual);
      cli.marcas_mes = (cli.marcas_mes||[]).filter(x => x.anio!==anioActual);
      cli.productos_mes = (cli.productos_mes||[]).filter(x => x.anio!==anioActual);
      cli.saldo = 0; // se recalcula abajo con los datos frescos del año
    });
  });

  // Paso 2: insertar los datos frescos del año actual completo
  Object.entries(dataAnio).forEach(([vendNom, clientesAnio]) => {
    if (!DATA_CACHE[vendNom]) DATA_CACHE[vendNom] = [];
    const porId = {}; DATA_CACHE[vendNom].forEach(c => { porId[c.id] = c; });
    const nuevos = [];
    clientesAnio.forEach(cliAnio => {
      let cli = porId[cliAnio.id];
      if (!cli) { nuevos.push(cliAnio); return; }
      cli.total = Math.round((cli.total + cliAnio.total) * 100) / 100;
      cli.subtotal = Math.round((cli.subtotal + cliAnio.subtotal) * 100) / 100;
      cli.num_compras = (cli.num_compras||0) + cliAnio.num_compras;
      // La provincia también debe actualizarse aquí: generarDataJson ya la recalcula
      // correctamente con el override más reciente, pero esta función nunca la copiaba
      // de vuelta al cliente existente en DATA_CACHE (por eso un override subido después
      // de que el cliente ya existiera en caché nunca se reflejaba, aun regenerando).
      if(cliAnio.provincia) cli.provincia = cliAnio.provincia;
      if(cliAnio.telefono) cli.telefono = cliAnio.telefono;
      if(cliAnio.direccion) cli.direccion = cliAnio.direccion;
      cli.saldo = Math.round((parseFloat(cliAnio.saldo)||0)*100)/100;
      cli.frecuencia = (cli.frecuencia||[]).concat(cliAnio.frecuencia);
      cli.frecuencia_dia = (cli.frecuencia_dia||[]).concat(cliAnio.frecuencia_dia||[]);
      cli.marcas_anio = (cli.marcas_anio||[]).concat(cliAnio.marcas_anio);
      cli.marcas_mes = (cli.marcas_mes||[]).concat(cliAnio.marcas_mes);
      cli.productos_mes = consolidarProductosMes((cli.productos_mes||[]).concat(cliAnio.productos_mes||[]));
      // cli.marcas: reconstruir COMPLETO desde marcas_anio (ya correctamente filtrado/
      // reinsertado arriba), nunca acumular sobre el cli.marcas anterior.
      cli.marcas = consolidarMarcasAnio((cli.marcas_anio||[]).map(ma=>({anio:0,marca:ma.marca,total:ma.total})))
        .map(m=>({marca:m.marca,total:m.total})).sort((a,b)=>b.total-a.total);
      // Productos: reconstruir desde productos_mes (ya filtrado/concatenado arriba con los años
      // anteriores intactos + el año actual fresco) en vez de sumar incrementalmente sobre
      // cli.productos — así se evita cualquier riesgo de doble conteo, sin depender de un
      // campo "histórico" separado que podría quedar desincronizado entre regeneraciones.
      const prodMap = {};
      (cli.productos_mes||[]).forEach(pm=>{
        const k = pm.id||pm.nombre;
        if(!prodMap[k]) prodMap[k] = { id: pm.id, nombre: pm.nombre, codigo: '', marca: pm.marca, cantidad: 0, total: 0 };
        prodMap[k].cantidad += pm.cantidad;
        prodMap[k].total = Math.round((prodMap[k].total + pm.total)*100)/100;
      });
      // Conservar el "codigo" si ya existía en cli.productos (productos_mes no lo guarda)
      (cli.productos||[]).forEach(p=>{ const k=p.id||p.nombre; if(prodMap[k] && p.codigo) prodMap[k].codigo = p.codigo; });
      cli.productos = Object.values(prodMap).map(p=>({...p, cantidad: Math.round(p.cantidad)})).sort((a,b)=>b.cantidad-a.cantidad);
      // Reset de los acumuladores de la fusión mensual (15 min): tras una fusión anual,
      // el "histórico" para la próxima fusión mensual debe ser este productos recién calculado.
      cli.productos_historico = null;
      cli.productos_historico_anio = null;
      cli.productos_historico_mes = null;
    });
    DATA_CACHE[vendNom] = Object.values(porId).concat(nuevos);
  });

  Object.keys(DATA_CACHE).forEach(v => DATA_CACHE[v].sort((a,b)=>b.total-a.total));
}
setTimeout(() => fusionarMesActualEnCache().catch(e => console.error(e)), 20 * 1000);

// ─── DB ───────────────────────────────────────────────────────
// ─── CACHÉ DE DATA EN MEMORIA (cargada desde PostgreSQL al arrancar) ─────────
let DATA_CACHE = null;
// Compras del año en curso por clienta de Contifico (sin IVA) y su calificación de 1 a 5
// estrellas por ranking: entre las que compraron este año, el 20 % que más compra tiene 5,
// el siguiente 20 % tiene 4, y así hasta 1. Sin compras este año = 0 estrellas.
// Se recalcula solo cuando cambia DATA_CACHE.
let _comprasAnio = { ref: null, anio: 0, mapa: {}, estrellas: {} };
function comprasAnioPorPersona(){
  const anio = new Date().getFullYear();
  if (_comprasAnio.ref === DATA_CACHE && _comprasAnio.anio === anio) return _comprasAnio.mapa;
  const mapa = {};
  Object.values(DATA_CACHE || {}).forEach(lista => (Array.isArray(lista) ? lista : []).forEach(c => {
    if (!c || !c.id) return;
    const t = (c.marcas_anio || []).filter(m => m.anio === anio).reduce((s, m) => s + (+m.total || 0), 0);
    mapa[c.id] = (mapa[c.id] || 0) + t;
  }));
  const compradoras = Object.entries(mapa).filter(([, t]) => t > 0).sort((a, b) => b[1] - a[1]);
  const estrellas = {};
  compradoras.forEach(([id], i) => { estrellas[id] = 5 - Math.floor(i * 5 / compradoras.length); });
  _comprasAnio = { ref: DATA_CACHE, anio, mapa, estrellas };
  return mapa;
}
function calificacionCliente(ctfId){
  if (!ctfId) return { compras_anio: 0, calificacion: 0 };   // clienta sin ficha en Contifico: nunca compró
  const t = comprasAnioPorPersona()[ctfId] || 0;
  return { compras_anio: Math.round(t * 100) / 100, calificacion: _comprasAnio.estrellas[ctfId] || 0 };
}
let DATA_CACHE_TS = null;

// ─── CACHÉ DE INVENTARIO (snapshot de bodega, subido manualmente por Fernando) ──
// Estructura: { fecha_corte: 'YYYY-MM-DD', productos: { [producto_id]: cantidad } }
// productos_id es el mismo id que usa catalogoProductos (no el SKU corto del Excel,
// que solo se usa para hacer el match en el momento de la carga).
let INVENTARIO_CACHE = null;
let INVENTARIO_CACHE_TS = null;

// ─── OVERRIDE DE PROVINCIAS POR CLIENTE (subido manualmente por Fernando) ───
// Estructura: { [rucOCedula]: 'NOMBRE_PROVINCIA' }. Tiene prioridad máxima sobre
// provinciaDesdeDir (inferencia por palabras clave en la dirección, que se usa
// solo como respaldo cuando el cliente no aparece en el Excel) — ver resolverProvinciaCliente().
let PROVINCIAS_OVERRIDE = {};
let PROVINCIAS_OVERRIDE_TS = null;

async function cargarProvinciasOverrideDesdeDB() {
  try {
    const r = await pool.query("SELECT datos FROM provincias_override ORDER BY actualizado_at DESC LIMIT 1");
    if (r.rows.length > 0) {
      PROVINCIAS_OVERRIDE = JSON.parse(r.rows[0].datos);
      PROVINCIAS_OVERRIDE_TS = new Date().toISOString();
      console.log('✓ Override de provincias cargado desde PostgreSQL: ' + Object.keys(PROVINCIAS_OVERRIDE).length + ' clientes');
    } else {
      PROVINCIAS_OVERRIDE = {};
      console.log('Sin override de provincias todavía (esperando primera carga de Excel)');
    }
  } catch(e) { console.error('Error cargando override de provincias:', e.message); PROVINCIAS_OVERRIDE = {}; }
}

async function guardarProvinciasOverrideEnDB(data) {
  try {
    const json = JSON.stringify(data);
    await pool.query(`
      INSERT INTO provincias_override (datos, actualizado_at) VALUES ($1, NOW())
      ON CONFLICT (id_unico) DO UPDATE SET datos = $1, actualizado_at = NOW()
    `, [json]);
    PROVINCIAS_OVERRIDE = data;
    PROVINCIAS_OVERRIDE_TS = new Date().toISOString();
    console.log('✓ Override de provincias guardado en PostgreSQL: ' + Object.keys(data).length + ' clientes');
  } catch(e) { console.error('Error guardando override de provincias:', e.message); }
}

// ─── CANTIDAD DE SKU POR MARCA (configurado manualmente por Fernando) ──────
// Estructura: { 'BIOSKIN': 39, 'ERAYBA': 23, 'ZIAJA': 39, 'ZIAJA PRO': N }.
// Guardado en el servidor (no localStorage) para que sea el mismo valor sin
// importar desde qué navegador/dispositivo se entre al dashboard.
let SKU_POR_MARCA = { 'BIOSKIN': 0, 'ERAYBA': 0, 'ZIAJA': 0, 'ZIAJA PRO': 0 };
let SKU_POR_MARCA_TS = null;

async function cargarSkuPorMarcaDesdeDB() {
  try {
    const r = await pool.query("SELECT datos FROM sku_por_marca ORDER BY actualizado_at DESC LIMIT 1");
    if (r.rows.length > 0) {
      SKU_POR_MARCA = { ...SKU_POR_MARCA, ...JSON.parse(r.rows[0].datos) };
      SKU_POR_MARCA_TS = new Date().toISOString();
      console.log('✓ SKU por marca cargado desde PostgreSQL:', SKU_POR_MARCA);
    }
  } catch(e) { console.error('Error cargando SKU por marca:', e.message); }
}

async function guardarSkuPorMarcaEnDB(data) {
  try {
    const json = JSON.stringify(data);
    await pool.query(`
      INSERT INTO sku_por_marca (datos, actualizado_at) VALUES ($1, NOW())
      ON CONFLICT (id_unico) DO UPDATE SET datos = $1, actualizado_at = NOW()
    `, [json]);
    SKU_POR_MARCA = data;
    SKU_POR_MARCA_TS = new Date().toISOString();
    console.log('✓ SKU por marca guardado en PostgreSQL:', data);
  } catch(e) { console.error('Error guardando SKU por marca:', e.message); }
}

// ─── MERCATELY: sincronización de clientas ─────────────────────────────────────
// Se trae TODA la base de clientas de Mercately (≈15.000, 150 páginas de 100) a la tabla
// mercately_clientes. Lo que la app agrega por su cuenta (ciudad, sector, etiquetas) vive
// en otra tabla, así que sincronizar nunca pisa el trabajo de las asesoras.
// De quién es cada clienta: el AGENTE asignado en Mercately, traducido a una asesora de
// la app con el mapa app_config.mercately_agentes ({ idAgente: "Nombre asesora" }).
let MCY_SYNC = { enCurso:false, pagina:0, paginas:0, guardadas:0, inicio:null, fin:null, error:null };
const MCY_BASE = 'https://app.mercately.com/retailers/api/v1';
async function mcyPedir(ruta){
  const KEY = String(process.env.MERCATELY_API_KEY || '').trim();
  if (!KEY) throw new Error('Falta MERCATELY_API_KEY en Railway');
  let r = null, err = null;
  for (let i = 0; i < 3; i++) {
    if (i) await new Promise(x => setTimeout(x, [0, 2000, 6000][i]));
    try {
      r = await fetch(MCY_BASE + ruta, { headers: { 'api-key': KEY, 'Accept': 'application/json' } });
      if (r.ok) return await r.json();
      if (r.status === 401 || r.status === 403) break;
    } catch(e) { err = e; r = null; }
  }
  throw new Error('Mercately no respondió' + (r ? ' (HTTP ' + r.status + ')' : (err ? ' (' + err.message + ')' : '')));
}
// Crear en Mercately (POST). UN solo intento: reintentar podría crear la clienta dos veces.
async function mcyCrear(ruta, cuerpo){
  const KEY = String(process.env.MERCATELY_API_KEY || '').trim();
  if (!KEY) throw new Error('Falta MERCATELY_API_KEY en Railway');
  const r = await fetch(MCY_BASE + ruta, { method:'POST', headers: { 'api-key': KEY, 'Accept':'application/json', 'Content-Type':'application/json' }, body: JSON.stringify(cuerpo) });
  let j = null; try { j = await r.json(); } catch(e) {}
  if (!r.ok) throw new Error('Mercately rechazó la creación (HTTP ' + r.status + ')' + (j ? ': ' + JSON.stringify(j.message || j.error || j.errors || j).substring(0, 200) : ''));
  return j || {};
}
// Teléfono a una sola forma: los 9 dígitos del celular. Mercately los guarda como
// "+5930999824375" (con un 0 de más tras el 593) y Contifico como "0999824375".
function telNorm(t){
  let d = String(t||'').replace(/\D/g,'');
  if (d.startsWith('593')) d = d.substring(3);
  d = d.replace(/^0+/, '');
  return d.length >= 7 ? d.slice(-9) : '';
}
// Provincia de una clienta de Mercately, de lo más fiable a lo menos:
// 1) la etiqueta de provincia que ponen las asesoras, 2) la ciudad, 3) el campo "state"
// (en las pruebas venía "Quito / Guayas": no es fiable), 4) la dirección.
function provinciaMcy(c){
  const nz = x => String(x||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().trim();
  const nombresTag = (c.tags||[]).map(t => typeof t === 'string' ? t : (t && (t.name || t.tag || t.value)) || '');
  for (const t of nombresTag) {
    const p = PROVINCIAS_NOMBRE.find(x => nz(x) === nz(t) || nz(t).includes(nz(x)));
    if (p) return { provincia: p, fuente: 'etiqueta' };
  }
  const desdeCiudad = provinciaDesdeDir(String(c.city||''));
  if (desdeCiudad) return { provincia: desdeCiudad, fuente: 'ciudad' };
  if (c.state) { const p = normalizarNombreProvincia(c.state); if (PROVINCIAS_NOMBRE.includes(p)) return { provincia: p, fuente: 'state' }; }
  const desdeDir = provinciaDesdeDir(String(c.address||''));
  if (desdeDir) return { provincia: desdeDir, fuente: 'direccion' };
  return { provincia: null, fuente: null };
}
async function sincronizarMercately(){
  if (MCY_SYNC.enCurso) return;
  MCY_SYNC = { enCurso:true, pagina:0, paginas:0, guardadas:0, descartadas:0, inicio:new Date().toISOString(), fin:null, error:null };
  try {
    // Agentes: se guarda la lista y se proponen solos los que coinciden por nombre
    try {
      const ag = await mcyPedir('/agents');
      const lista = (ag && ag.agents) || [];
      await setConfigApp('mercately_agentes_lista', JSON.stringify(lista.map(a => ({
        id: String(a.id), nombre: (String(a.first_name||'') + ' ' + String(a.last_name||'')).replace(/\s+/g,' ').trim(),
        email: a.email, activo: a.active }))));
    } catch(e) { console.log('Mercately agentes:', e.message); }

    let pagina = 1, total = 1;
    while (pagina <= total && pagina <= 400) {
      const d = await mcyPedir('/customers?page=' + pagina);
      total = parseInt(d.total_pages) || 1;
      MCY_SYNC.pagina = pagina; MCY_SYNC.paginas = total;
      const lista = d.customers || [];
      for (const c of lista) {
        if (!c || !c.id) continue;
        // Sin agente asignado en Mercately = registro basura (no se puede borrar allá):
        // no se trae a la app.
        if (!c.agent || c.agent.id == null || String(c.agent.id).trim() === '') { MCY_SYNC.descartadas++; continue; }
        const pv = provinciaMcy(c);
        const nombre = (String(c.first_name||'') + ' ' + String(c.last_name||'')).replace(/\s+/g,' ').trim() || c.whatsapp_name || '—';
        await pool.query(`
          INSERT INTO mercately_clientes (id, nombre, telefono, tel_norm, email, id_number, ciudad, estado, direccion,
            provincia, prov_fuente, etiquetas, agent_id, creado_mcy, ultima_interaccion, sincronizado_at)
          VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,NOW())
          ON CONFLICT (id) DO UPDATE SET nombre=$2, telefono=$3, tel_norm=$4, email=$5, id_number=$6, ciudad=$7,
            estado=$8, direccion=$9, provincia=$10, prov_fuente=$11, etiquetas=$12, agent_id=$13, creado_mcy=$14,
            ultima_interaccion=$15, sincronizado_at=NOW()`,
          [String(c.id).substring(0,40), nombre.substring(0,300), String(c.phone||'').substring(0,40), telNorm(c.phone),
           String(c.email||'').substring(0,200), String(c.id_number||'').substring(0,30),
           String(c.city||'').substring(0,120), String(c.state||'').substring(0,120), c.address || null,
           pv.provincia, pv.fuente, JSON.stringify(c.tags || []), c.agent && c.agent.id != null ? String(c.agent.id) : null,
           c.creation_date || null, c.last_chat_interaction || null]);
        MCY_SYNC.guardadas++;
      }
      pagina++;
      await new Promise(x => setTimeout(x, 250));     // respiro entre páginas
    }
    // Sync completa: se quitan de la app las que quedaron sin agente (de antes, o a las
    // que les sacaron el agente en Mercately). En Mercately no se toca nada.
    const del = await pool.query(`DELETE FROM mercately_clientes WHERE agent_id IS NULL OR TRIM(agent_id) = ''`);
    MCY_SYNC.borradas = del.rowCount || 0;
    await setConfigApp('mercately_ultima_sync', new Date().toISOString());
    console.log(`✓ Mercately: ${MCY_SYNC.guardadas} clientas en ${MCY_SYNC.paginas} páginas · ${MCY_SYNC.descartadas} sin agente ignoradas · ${MCY_SYNC.borradas} quitadas`);
  } catch(e) {
    // Lo ya guardado se queda (son las mismas clientas, actualizadas); nada se borra
    MCY_SYNC.error = e.message; console.error('Mercately sync:', e.message);
  } finally { MCY_SYNC.enCurso = false; MCY_SYNC.fin = new Date().toISOString(); }
}
// ─── CONTIFICO: fichas de clientas por API, para cruzar con Mercately ─────────────
// Mercately tiene la asignación desactualizada; Contifico, la buena. Se leen todas las
// fichas de Contifico (nombre, teléfonos, categoría) y se cruzan por TELÉFONO con las de
// Mercately. La asesora sale de la categoría ("Ase. DanielaV" → Daniela), con el mismo
// mapa que usan CXC y Asignación. La API de Contifico NO entrega la vendedora de la
// ficha, así que la categoría es la única fuente posible (y es la que se actualizó).
let CTF_PERS_SYNC = { enCurso:false, paginas:0, guardadas:0, inicio:null, fin:null, error:null };
// Todos los teléfonos que haya en un texto libre ("0991234567 / 022345678 - 0987…")
function telefonosDe(texto){
  const out = new Set();
  String(texto||'').split(/[\/,;|]|\s+-\s+|\s+y\s+|\s{2,}/i).forEach(trozo => {
    const dig = trozo.replace(/\D/g,'');
    if (!dig) return;
    // Un solo número (hasta +593 + 9 dígitos): normalizar entero
    if (dig.length <= 13) { const n = telNorm(trozo); if (n) out.add(n); return; }
    // Varios números separados solo por espacios: cada pedazo por separado
    trozo.split(/\s+/).forEach(p => { const n = telNorm(p); if (n) out.add(n); });
  });
  return [...out];
}
async function sincronizarPersonasContifico(){
  if (CTF_PERS_SYNC.enCurso) return;
  CTF_PERS_SYNC = { enCurso:true, paginas:0, guardadas:0, inicio:new Date().toISOString(), fin:null, error:null };
  try {
    let url = 'https://api.contifico.com/sistema/api/v2/persona/?page_size=100';
    const vistas = [];
    while (url && CTF_PERS_SYNC.paginas < 600) {
      const d = await paginaContifico(url);            // reintenta; si cae, error (no a medias)
      const lista = Array.isArray(d) ? d : (d.results || []);
      for (const p of lista) {
        if (!p || !p.id) continue;
        if (p.es_cliente === false) continue;
        const ident = String(p.ruc || p.cedula || '').replace(/\D/g,'').substring(0,20);
        await pool.query(`INSERT INTO contifico_personas (id, ident, nombre, telefonos, categoria, direccion, sincronizado_at)
          VALUES ($1,$2,$3,$4,$5,$6,NOW()) ON CONFLICT (id) DO UPDATE SET ident=$2, nombre=$3, telefonos=$4, categoria=$5, direccion=$6, sincronizado_at=NOW()`,
          [String(p.id).substring(0,40), ident, String(p.razon_social || p.nombre_comercial || '').substring(0,300),
           String(p.telefonos || '').substring(0,300),
           String(p.categoria_nombre || (p.categoria && typeof p.categoria === 'object' ? p.categoria.nombre : '') ||
                  (p.categoria_id && categoriasContifico[p.categoria_id]) || '').trim().substring(0,120) || null,
           p.direccion ? String(p.direccion).substring(0,1000) : null]);
        await pool.query('DELETE FROM contifico_tel WHERE persona_id=$1', [String(p.id)]);
        for (const t of telefonosDe(p.telefonos)) {
          await pool.query('INSERT INTO contifico_tel (tel_norm, persona_id) VALUES ($1,$2) ON CONFLICT DO NOTHING', [t, String(p.id)]);
        }
        vistas.push(String(p.id));
        CTF_PERS_SYNC.guardadas++;
      }
      url = Array.isArray(d) ? null : (d.next || null);
      CTF_PERS_SYNC.paginas++;
    }
    await setConfigApp('contifico_personas_ultima_sync', new Date().toISOString());
    console.log(`✓ Contifico personas: ${CTF_PERS_SYNC.guardadas} fichas`);
  } catch(e) { CTF_PERS_SYNC.error = e.message; console.error('Contifico personas:', e.message); }
  finally { CTF_PERS_SYNC.enCurso = false; CTF_PERS_SYNC.fin = new Date().toISOString(); }
}

// Dos veces al día, 08:00 y 13:00 Ecuador: primero Contifico (asignación buena), luego
// Mercately. Se revisa cada 5 minutos; cada horario corre una sola vez por día.
const CLIENTES_SYNC_HORAS = [8, 13];
const CLIENTES_SYNC_HECHO = {};   // "fecha|hora" ya ejecutado
setInterval(() => {
  const n = nowEC(); const dia = n.toDateString(); const h = n.getHours();
  if (!CLIENTES_SYNC_HORAS.includes(h)) return;
  const clave = dia + '|' + h;
  if (CLIENTES_SYNC_HECHO[clave]) return;
  CLIENTES_SYNC_HECHO[clave] = true;
  Object.keys(CLIENTES_SYNC_HECHO).forEach(k => { if (!k.startsWith(dia + '|')) delete CLIENTES_SYNC_HECHO[k]; });
  console.log(`⏰ Clientes: sincronización automática de las ${h}:00 (Contifico → Mercately)`);
  sincronizarPersonasContifico().catch(e => console.error(e))
    .then(() => process.env.MERCATELY_API_KEY ? sincronizarMercately() : null).catch(e => console.error(e));
}, 5 * 60 * 1000);

// ─── METAS DE INGRESO DE CLIENTES A MERCATELY (KPI manual, por asesora) ────
// MERCATELY_METAS: { 'Nombre completo asesora': metaMensual }. Editable en
// cualquier momento desde Configuración. Los registros mensuales reales (cuántos
// clientes entraron cada mes) viven en la tabla mercately_registros, separada,
// para mantener historial completo sin sobrescribir meses anteriores.
let MERCATELY_METAS = {};
let MERCATELY_METAS_TS = null;

async function cargarMercatelyMetasDesdeDB() {
  try {
    const r = await pool.query("SELECT datos FROM mercately_metas ORDER BY actualizado_at DESC LIMIT 1");
    if (r.rows.length > 0) {
      MERCATELY_METAS = JSON.parse(r.rows[0].datos);
      MERCATELY_METAS_TS = new Date().toISOString();
      console.log('✓ Metas Mercately cargadas desde PostgreSQL:', MERCATELY_METAS);
    } else {
      // Valores iniciales solicitados por Fernando, solo la primera vez (tabla vacía)
      MERCATELY_METAS = {
        'Giovanna Portilla': 0,
        'Liseth Gavilanes': 120,
        'Daniela Villegas Chamorro': 120,
        'María Caridad Zea Larrea': 120,
        'Karen Rebeca Mora Cedeño': 200,
        'Nicole Yanira Leon Marquez': 200
      };
      await guardarMercatelyMetasEnDB(MERCATELY_METAS);
      console.log('✓ Metas Mercately inicializadas con valores por defecto');
    }
  } catch(e) { console.error('Error cargando metas Mercately:', e.message); }
}

async function guardarMercatelyMetasEnDB(data) {
  try {
    const json = JSON.stringify(data);
    await pool.query(`
      INSERT INTO mercately_metas (datos, actualizado_at) VALUES ($1, NOW())
      ON CONFLICT (id_unico) DO UPDATE SET datos = $1, actualizado_at = NOW()
    `, [json]);
    MERCATELY_METAS = data;
    MERCATELY_METAS_TS = new Date().toISOString();
    console.log('✓ Metas Mercately guardadas en PostgreSQL:', data);
  } catch(e) { console.error('Error guardando metas Mercately:', e.message); }
}

// ─── METAS DE CLIENTES NUEVOS EN CONTIFICO (KPI que reemplaza al "Clientes Nuevos"
// manual anterior). Se cuenta automáticamente al subir el Excel de Personas/Provincias
// — ver parsearExcelProvincias() y el endpoint /api/provincias/subir.
let CONTIFICO_CLIENTES_METAS = {};
let CONTIFICO_CLIENTES_METAS_TS = null;

async function cargarContificoClientesMetasDesdeDB() {
  try {
    const r = await pool.query("SELECT datos FROM contifico_clientes_metas ORDER BY actualizado_at DESC LIMIT 1");
    if (r.rows.length > 0) {
      CONTIFICO_CLIENTES_METAS = JSON.parse(r.rows[0].datos);
      CONTIFICO_CLIENTES_METAS_TS = new Date().toISOString();
      console.log('✓ Metas clientes Contifico cargadas desde PostgreSQL:', CONTIFICO_CLIENTES_METAS);
    } else {
      // Valores iniciales solicitados por Fernando, solo la primera vez (tabla vacía)
      CONTIFICO_CLIENTES_METAS = {
        'Giovanna Portilla': 0,
        'Liseth Gavilanes': 12,
        'Daniela Villegas Chamorro': 12,
        'María Caridad Zea Larrea': 8,
        'Karen Rebeca Mora Cedeño': 16,
        'Nicole Yanira Leon Marquez': 16
      };
      await guardarContificoClientesMetasEnDB(CONTIFICO_CLIENTES_METAS);
      console.log('✓ Metas clientes Contifico inicializadas con valores por defecto');
    }
  } catch(e) { console.error('Error cargando metas clientes Contifico:', e.message); }
}

async function guardarContificoClientesMetasEnDB(data) {
  try {
    const json = JSON.stringify(data);
    await pool.query(`
      INSERT INTO contifico_clientes_metas (datos, actualizado_at) VALUES ($1, NOW())
      ON CONFLICT (id_unico) DO UPDATE SET datos = $1, actualizado_at = NOW()
    `, [json]);
    CONTIFICO_CLIENTES_METAS = data;
    CONTIFICO_CLIENTES_METAS_TS = new Date().toISOString();
    console.log('✓ Metas clientes Contifico guardadas en PostgreSQL:', data);
  } catch(e) { console.error('Error guardando metas clientes Contifico:', e.message); }
}

// Resuelve la provincia de un cliente con la prioridad: override por RUC/Cédula (Excel,
// subido manualmente por Fernando) > inferencia por palabras clave en la dirección
// (Contifico no expone un campo "provincia" directo en la API, solo dirección de texto).
function resolverProvinciaCliente(ruc, personaId, direccion){
  const rucLimpio = (ruc||'').trim();
  if(rucLimpio && PROVINCIAS_OVERRIDE[rucLimpio]) return PROVINCIAS_OVERRIDE[rucLimpio];
  return provinciaDesdeDir(direccion || '');
}

// Parsea el Excel de Personas/Clientes de Contifico (formato .xls o .xlsx), extrayendo
// RUC/Cédula + Provincia. Encabezados en la fila que contiene 'RUC' y 'Provincia'.
// Normaliza el texto de provincia que viene del Excel para que coincida exactamente
// con el nombre oficial usado en PROVINCIAS_NOMBRE (ej. "MANABI" sin tilde del Excel
// → "MANABÍ" con tilde, que es el estándar del resto del sistema). Si no encuentra
// coincidencia, devuelve el texto tal cual vino (mejor mostrar algo que perderlo).
function normalizarNombreProvincia(textoProvincia){
  if(!textoProvincia) return '';
  const sinTildes = s => (s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().trim();
  const buscado = sinTildes(textoProvincia);
  // 1) coincidencia exacta
  let match = PROVINCIAS_NOMBRE.find(p => sinTildes(p) === buscado);
  if(match) return match;
  // 2) una contiene a la otra (ej. Excel trae "SANTO DOMINGO DE LOS TSÁCHILAS",
  // el sistema usa solo "SANTO DOMINGO")
  match = PROVINCIAS_NOMBRE.find(p => { const pn=sinTildes(p); return buscado.includes(pn) || pn.includes(buscado); });
  return match || textoProvincia;
}

function parsearExcelProvincias(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const filas = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  let filaEncabezado = -1;
  for (let i = 0; i < Math.min(10, filas.length); i++) {
    const fila = filas[i] || [];
    if (fila.includes('RUC') && fila.includes('Provincia')) { filaEncabezado = i; break; }
  }
  if (filaEncabezado === -1) throw new Error('No se encontró la fila de encabezados (RUC/Provincia) en el Excel');

  const encabezados = filas[filaEncabezado];
  const idxRuc = encabezados.indexOf('RUC');
  const idxCedula = encabezados.indexOf('Cédula');
  const idxRazonSocial = encabezados.indexOf('Razón Social');
  const idxProvincia = encabezados.indexOf('Provincia');
  const idxVendedor = encabezados.indexOf('Vendedor Asignado');
  const idxEsCliente = encabezados.indexOf('Es Cliente');
  if (idxProvincia === -1) throw new Error('No se encontró la columna Provincia');

  const overrides = {};
  const clientesPorVendedor = {}; // { 'Nombre Vendedor': cantidadDeClientes }
  let filasConProvincia = 0, filasSinIdentificador = 0;
  for (let i = filaEncabezado + 1; i < filas.length; i++) {
    const fila = filas[i];
    if (!fila) continue;
    const razonSocial = idxRazonSocial !== -1 ? (fila[idxRazonSocial]||'').toString().trim() : '';
    if (!razonSocial) continue; // fila vacía o de otro tipo
    const ruc = idxRuc !== -1 ? (fila[idxRuc]||'').toString().trim() : '';
    const cedula = idxCedula !== -1 ? (fila[idxCedula]||'').toString().trim() : '';
    const identificador = ruc || cedula;
    const provinciaCruda = (fila[idxProvincia]||'').toString().trim().toUpperCase();
    const provincia = normalizarNombreProvincia(provinciaCruda);
    if (identificador && provincia) { overrides[identificador] = provincia; filasConProvincia++; }
    if (!identificador) filasSinIdentificador++;

    // Conteo de clientes por vendedor asignado, solo filas marcadas "Es Cliente" = Si/Sí
    // (si esa columna no existe en el Excel, se cuenta cualquier fila con vendedor asignado).
    const esCliente = idxEsCliente !== -1 ? (fila[idxEsCliente]||'').toString().trim().toUpperCase() : '';
    const cuentaComoCliente = idxEsCliente === -1 || esCliente === 'SI' || esCliente === 'SÍ' || esCliente === 'YES';
    if (cuentaComoCliente && idxVendedor !== -1) {
      const vendedor = (fila[idxVendedor]||'').toString().trim();
      if (vendedor && vendedor!=='N/A' && !vendedor.includes('Espíndola') && !vendedor.includes('Espindola')) {
        clientesPorVendedor[vendedor] = (clientesPorVendedor[vendedor]||0) + 1;
      }
    }
  }
  return { overrides, filasConProvincia, filasSinIdentificador, totalFilas: filas.length - filaEncabezado - 1, clientesPorVendedor };
}

// Parsea el Excel de testers (formato Cosétika: cada hoja = un cliente).
// Por cada hoja extrae el nombre real del cliente (fila CLIENTE si no es NUEVO),
// y por cada producto con fecha registrada genera un registro.
// Soporta hasta 3 columnas de fecha por producto (entregas repetidas).
function parsearExcelTesters(buffer, asesora) {
  const wb = XLSX.read(buffer, { type: 'buffer', cellDates: true });
  const registros = [];

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const filas = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: false, dateNF: 'yyyy-mm-dd' });

    let nombreReal = null;
    let datosInicio = null;

    for (let i = 0; i < filas.length; i++) {
      const fila = filas[i] || [];
      const celda0 = String(fila[0] || '').trim().toUpperCase();

      if (celda0 === 'CLIENTE') {
        const val = String(fila[1] || '').trim().replace(/^:/, '').trim();
        if (val.toUpperCase() !== 'NUEVO' && val !== '') {
          nombreReal = val;
        }
      }
      if (celda0 === 'CATEGORIA') {
        datosInicio = i + 1;
        break;
      }
    }

    if (datosInicio === null) continue;

    for (let i = datosInicio; i < filas.length; i++) {
      const fila = filas[i] || [];
      if (!fila[0]) continue;
      const categoria = String(fila[0] || '').trim();
      const producto  = String(fila[1] || '').trim();
      if (!categoria || !producto) continue;

      // Columnas 2, 3, 4 = hasta 3 fechas de entrega
      for (const colIdx of [2, 3, 4]) {
        const valFecha = fila[colIdx];
        if (!valFecha) continue;
        let fechaStr = null;
        if (typeof valFecha === 'string' && valFecha.match(/^\d{4}-\d{2}-\d{2}/)) {
          fechaStr = valFecha.substring(0, 10);
        } else if (typeof valFecha === 'string' && valFecha.trim()) {
          // Texto como "MAR" — guardamos null para la fecha pero sí registramos el tester
          fechaStr = null;
        }
        // Si hay algo en esa columna (incluye texto), registrar el tester
        registros.push({
          tab: sheetName.trim(),
          cliente: nombreReal || null,
          categoria,
          producto,
          fecha: fechaStr
        });
      }
    }
  }

  return registros;
}


async function cargarInventarioDesdeDB() {
  try {
    const r = await pool.query("SELECT datos, fecha_corte FROM inventario_data ORDER BY actualizado_at DESC LIMIT 1");
    if (r.rows.length > 0) {
      INVENTARIO_CACHE = JSON.parse(r.rows[0].datos);
      INVENTARIO_CACHE_TS = new Date().toISOString();
      console.log('✓ Inventario cargado desde PostgreSQL: ' + Object.keys(INVENTARIO_CACHE.productos||{}).length + ' productos, corte ' + INVENTARIO_CACHE.fecha_corte);
    } else {
      INVENTARIO_CACHE = null;
      console.log('Sin inventario cargado todavía (esperando primera carga de Excel)');
    }
  } catch(e) { console.error('Error cargando inventario:', e.message); INVENTARIO_CACHE = null; }
}

async function guardarInventarioEnDB(data) {
  try {
    const json = JSON.stringify(data);
    await pool.query(`
      INSERT INTO inventario_data (datos, fecha_corte, actualizado_at) VALUES ($1, $2, NOW())
      ON CONFLICT (id_unico) DO UPDATE SET datos = $1, fecha_corte = $2, actualizado_at = NOW()
    `, [json, data.fecha_corte || null]);
    INVENTARIO_CACHE = data;
    INVENTARIO_CACHE_TS = new Date().toISOString();
    console.log('✓ Inventario guardado en PostgreSQL: ' + Object.keys(data.productos||{}).length + ' productos');
  } catch(e) { console.error('Error guardando inventario:', e.message); }
}

// ─── BACKUP SEMANAL DE BASE DE DATOS (descarga manual) ──────────────────────
// Exporta las tablas operativas que NO tienen respaldo en otro lugar (Contifico
// no las tiene): inventario, usuarios, visitas, planificación, zonas/provincias
// por asesora. ventas_data se incluye también por completitud, aunque en
// principio es recuperable regenerando desde Contifico si se perdiera.
// NOTA: el envío automático por correo (SMTP) no es posible en el plan actual
// de Railway, que bloquea todo tráfico SMTP saliente (puertos 25/465/587/2525)
// salvo en el plan Pro o superior. Por eso el backup es una descarga manual
// directa desde el dashboard, con un recordatorio visual si pasa de una semana.
// Lista de respaldo por si falla la consulta dinámica de tablas
const TABLAS_BACKUP = ['inventario_data', 'usuarios', 'visitas', 'planificacion', 'asesor_zonas', 'asesor_provincias', 'ventas_data'];

// ─── BACKUP AUTOMÁTICO A GOOGLE DRIVE ─────────────────────────────────────────────
// Railway no ofrece copias de la base en el plan actual y bloquea el SMTP saliente, así
// que la app se respalda sola: genera el volcado, lo comprime y lo sube a una carpeta de
// Drive. Se usa OAuth con refresh token — no caduca mientras no se revoque el permiso.
const GD_CLIENT_ID = process.env.GOOGLE_CLIENT_ID || '';
const GD_CLIENT_SECRET = process.env.GOOGLE_CLIENT_SECRET || '';
const GD_REFRESH_TOKEN = process.env.GOOGLE_REFRESH_TOKEN || '';
const GD_CARPETA = process.env.GOOGLE_DRIVE_CARPETA || 'Backups Cosétika App';
const GD_CONSERVAR = parseInt(process.env.GOOGLE_DRIVE_CONSERVAR || '12');   // cuántos backups guardar
let GD_TOKEN = { valor: null, expira: 0 };
let BACKUP_ESTADO = { ultimo: null, archivo: null, bytes: 0, error: null, subiendo: false };

function driveConfigurado(){ return !!(GD_CLIENT_ID && GD_CLIENT_SECRET && GD_REFRESH_TOKEN); }

async function driveToken(){
  if (GD_TOKEN.valor && Date.now() < GD_TOKEN.expira - 60000) return GD_TOKEN.valor;
  const body = new URLSearchParams({
    client_id: GD_CLIENT_ID, client_secret: GD_CLIENT_SECRET,
    refresh_token: GD_REFRESH_TOKEN, grant_type: 'refresh_token'
  });
  const r = await fetch('https://oauth2.googleapis.com/token', {
    method:'POST', headers:{'Content-Type':'application/x-www-form-urlencoded'}, body
  });
  const d = await r.json();
  if (!r.ok || !d.access_token) throw new Error('Google rechazó el refresh token: ' + (d.error_description || d.error || r.status));
  GD_TOKEN = { valor: d.access_token, expira: Date.now() + (d.expires_in||3600)*1000 };
  return GD_TOKEN.valor;
}

// Carpeta de destino: se crea una vez y su id queda guardado. Con el permiso drive.file
// la app solo ve lo que ella misma crea, así que no puede tocar el resto de tu Drive.
async function driveCarpeta(token){
  const guardada = await getConfigApp('drive_carpeta_id', null);
  if (guardada) {
    const chk = await fetch('https://www.googleapis.com/drive/v3/files/'+guardada+'?fields=id,trashed',
      { headers:{ Authorization:'Bearer '+token } });
    if (chk.ok) { const j = await chk.json(); if (!j.trashed) return guardada; }
  }
  const crear = await fetch('https://www.googleapis.com/drive/v3/files?fields=id', {
    method:'POST', headers:{ Authorization:'Bearer '+token, 'Content-Type':'application/json' },
    body: JSON.stringify({ name: GD_CARPETA, mimeType: 'application/vnd.google-apps.folder' })
  });
  const j = await crear.json();
  if (!crear.ok || !j.id) throw new Error('No se pudo crear la carpeta en Drive: ' + JSON.stringify(j).substring(0,200));
  await setConfigApp('drive_carpeta_id', j.id);
  console.log('✓ Carpeta de backups creada en Drive: ' + GD_CARPETA);
  return j.id;
}

async function subirBackupADrive(){
  if (!driveConfigurado()) { BACKUP_ESTADO.error = 'Faltan las credenciales de Google Drive'; return BACKUP_ESTADO; }
  if (BACKUP_ESTADO.subiendo) return BACKUP_ESTADO;
  BACKUP_ESTADO.subiendo = true;
  try {
    const token = await driveToken();
    const carpeta = await driveCarpeta(token);
    const backup = await generarBackupCompleto();
    const crudo = Buffer.from(JSON.stringify(backup), 'utf8');
    // Comprimir: el volcado en JSON pesa decenas de MB y en gzip baja alrededor de diez veces
    const comprimido = await new Promise((ok, err) => zlib.gzip(crudo, { level: 9 }, (e, b) => e ? err(e) : ok(b)));
    const fecha = fmtDateEC(nowEC()).split('/').reverse().join('-');
    const nombre = `backup_cosetika_${fecha}.json.gz`;

    const limite = '-----cosetika' + Date.now();
    const meta = JSON.stringify({ name: nombre, parents: [carpeta],
      description: 'Backup automático · ' + Object.keys(backup.tablas||{}).length + ' tablas · ' + new Date().toISOString() });
    const cuerpo = Buffer.concat([
      Buffer.from('--'+limite+'\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n'+meta+'\r\n'),
      Buffer.from('--'+limite+'\r\nContent-Type: application/gzip\r\n\r\n'),
      comprimido,
      Buffer.from('\r\n--'+limite+'--')
    ]);
    const up = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,size', {
      method:'POST',
      headers:{ Authorization:'Bearer '+token, 'Content-Type':'multipart/related; boundary='+limite },
      body: cuerpo
    });
    const res = await up.json();
    if (!up.ok || !res.id) throw new Error('Drive rechazó la subida: ' + JSON.stringify(res).substring(0,220));

    await registrarDescargaBackup();
    BACKUP_ESTADO = { ultimo: new Date().toISOString(), archivo: nombre, bytes: comprimido.length,
      crudo_bytes: crudo.length, error: null, subiendo: false, carpeta };
    console.log(`✓ Backup en Drive: ${nombre} (${(comprimido.length/1048576).toFixed(1)} MB comprimidos, ${(crudo.length/1048576).toFixed(1)} MB en crudo)`);
    await limpiarBackupsViejos(token, carpeta);
    return BACKUP_ESTADO;
  } catch(e) {
    BACKUP_ESTADO.error = e.message; BACKUP_ESTADO.subiendo = false;
    console.error('✗ Backup a Drive:', e.message);
    return BACKUP_ESTADO;
  }
}

// Deja solo los últimos N backups: sin esto la carpeta crece sin control
async function limpiarBackupsViejos(token, carpeta){
  try {
    const q = encodeURIComponent(`'${carpeta}' in parents and trashed=false`);
    const r = await fetch(`https://www.googleapis.com/drive/v3/files?q=${q}&orderBy=createdTime desc&fields=files(id,name,createdTime)&pageSize=100`,
      { headers:{ Authorization:'Bearer '+token } });
    const d = await r.json();
    const files = (d.files||[]);
    if (files.length <= GD_CONSERVAR) return;
    for (const f of files.slice(GD_CONSERVAR)) {
      await fetch('https://www.googleapis.com/drive/v3/files/'+f.id, { method:'DELETE', headers:{ Authorization:'Bearer '+token } });
      console.log('🗑️ Backup antiguo eliminado de Drive: ' + f.name);
    }
  } catch(e) { console.error('Limpieza de backups:', e.message); }
}

// ─── BACKUP A BACKBLAZE B2 ────────────────────────────────────────────────────────
// Alternativa a Drive sin OAuth: dos claves y listo. No hay pantalla de consentimiento
// ni permisos que caduquen, así que el respaldo no se rompe solo con el tiempo.
const B2_KEY_ID = process.env.B2_KEY_ID || '';
const B2_APP_KEY = process.env.B2_APP_KEY || '';
const B2_BUCKET = process.env.B2_BUCKET || '';           // nombre del bucket
const B2_CONSERVAR = parseInt(process.env.B2_CONSERVAR || '12');
function b2Configurado(){ return !!(B2_KEY_ID && B2_APP_KEY); }

async function b2Auth(){
  const basico = Buffer.from(B2_KEY_ID + ':' + B2_APP_KEY).toString('base64');
  const r = await fetch('https://api.backblazeb2.com/b2api/v3/b2_authorize_account', {
    headers: { Authorization: 'Basic ' + basico }
  });
  const d = await r.json();
  if (!r.ok || !d.authorizationToken) throw new Error('B2 rechazó las claves: ' + (d.message || r.status));
  const api = (d.apiInfo && d.apiInfo.storageApi) || d;
  return {
    token: d.authorizationToken,
    apiUrl: api.apiUrl,
    // Si la clave está restringida a un bucket, B2 ya lo indica y no hay que buscarlo
    bucketId: (api.bucketId || (d.allowed && d.allowed.bucketId)) || null,
    bucketName: (api.bucketName || (d.allowed && d.allowed.bucketName)) || null,
    accountId: d.accountId
  };
}

async function b2BucketId(a){
  if (a.bucketId) return a.bucketId;
  if (!B2_BUCKET) throw new Error('Falta B2_BUCKET (nombre del bucket) o una clave restringida a un bucket');
  const r = await fetch(a.apiUrl + '/b2api/v3/b2_list_buckets', {
    method:'POST', headers:{ Authorization: a.token, 'Content-Type':'application/json' },
    body: JSON.stringify({ accountId: a.accountId, bucketName: B2_BUCKET })
  });
  const d = await r.json();
  const b = (d.buckets || [])[0];
  if (!b) throw new Error('No se encontró el bucket "' + B2_BUCKET + '"');
  return b.bucketId;
}

async function subirBackupB2(){
  if (!b2Configurado()) { BACKUP_ESTADO.error = 'Faltan las claves de Backblaze'; return BACKUP_ESTADO; }
  if (BACKUP_ESTADO.subiendo) return BACKUP_ESTADO;
  BACKUP_ESTADO.subiendo = true;
  try {
    const a = await b2Auth();
    const bucketId = await b2BucketId(a);

    const backup = await generarBackupCompleto();
    const crudo = Buffer.from(JSON.stringify(backup), 'utf8');
    const comprimido = await new Promise((ok, err) => zlib.gzip(crudo, { level: 9 }, (e, b) => e ? err(e) : ok(b)));
    const fecha = fmtDateEC(nowEC()).split('/').reverse().join('-');
    const nombre = `backup_cosetika_${fecha}.json.gz`;
    const sha1 = crypto.createHash('sha1').update(comprimido).digest('hex');

    const ru = await fetch(a.apiUrl + '/b2api/v3/b2_get_upload_url', {
      method:'POST', headers:{ Authorization: a.token, 'Content-Type':'application/json' },
      body: JSON.stringify({ bucketId })
    });
    const du = await ru.json();
    if (!ru.ok || !du.uploadUrl) throw new Error('B2 no dio URL de subida: ' + (du.message || ru.status));

    const up = await fetch(du.uploadUrl, {
      method:'POST',
      headers:{
        Authorization: du.authorizationToken,
        'X-Bz-File-Name': encodeURIComponent(nombre),
        'Content-Type': 'application/gzip',
        'Content-Length': String(comprimido.length),
        'X-Bz-Content-Sha1': sha1
      },
      body: comprimido
    });
    const res = await up.json();
    if (!up.ok || !res.fileId) throw new Error('B2 rechazó el archivo: ' + (res.message || up.status));

    await registrarDescargaBackup();
    BACKUP_ESTADO = { destino:'Backblaze B2', ultimo: new Date().toISOString(), archivo: nombre,
      bytes: comprimido.length, crudo_bytes: crudo.length, error: null, subiendo: false };
    console.log(`✓ Backup en B2: ${nombre} (${(comprimido.length/1048576).toFixed(1)} MB de ${(crudo.length/1048576).toFixed(1)} MB)`);
    await limpiarBackupsB2(a, bucketId);
    return BACKUP_ESTADO;
  } catch(e) {
    BACKUP_ESTADO.error = e.message; BACKUP_ESTADO.subiendo = false;
    console.error('✗ Backup a B2:', e.message);
    return BACKUP_ESTADO;
  }
}

async function limpiarBackupsB2(a, bucketId){
  try {
    const r = await fetch(a.apiUrl + '/b2api/v3/b2_list_file_versions', {
      method:'POST', headers:{ Authorization: a.token, 'Content-Type':'application/json' },
      body: JSON.stringify({ bucketId, prefix: 'backup_cosetika_', maxFileCount: 200 })
    });
    const d = await r.json();
    const files = (d.files || []).sort((x,y) => String(y.fileName).localeCompare(String(x.fileName)));
    for (const f of files.slice(B2_CONSERVAR)) {
      await fetch(a.apiUrl + '/b2api/v3/b2_delete_file_version', {
        method:'POST', headers:{ Authorization: a.token, 'Content-Type':'application/json' },
        body: JSON.stringify({ fileName: f.fileName, fileId: f.fileId })
      });
      console.log('🗑️ Backup antiguo eliminado de B2: ' + f.fileName);
    }
  } catch(e) { console.error('Limpieza B2:', e.message); }
}

// Usa el destino que esté configurado: Backblaze si hay claves, si no Drive
async function respaldarAutomatico(){
  if (b2Configurado()) return subirBackupB2();
  if (driveConfigurado()) return subirBackupADrive();
  console.log('⚠️ Backup automático inactivo: no hay destino configurado');
  return { error: 'Sin destino configurado' };
}

// Respaldo semanal. No se ata a una hora exacta: si el servidor estaba reiniciándose
// justo a las 4 del domingo, esa ventana se perdería y habría que esperar otra semana.
// En vez de eso se comprueba cada hora si ya pasaron 7 días desde el último respaldo,
// leyendo la fecha de la BASE DE DATOS — así sobrevive a los redespliegues.
async function tocaRespaldar(){
  try {
    const r = await pool.query('SELECT ultima_descarga FROM backup_registro LIMIT 1');
    if (!r.rows.length || !r.rows[0].ultima_descarga) return true;   // nunca se hizo
    const dias = (Date.now() - new Date(r.rows[0].ultima_descarga).getTime()) / 86400000;
    return dias >= 7;
  } catch(e) { return false; }
}
setInterval(async () => {
  try {
    const h = nowEC();
    if (h.getHours() < 4) return;              // de madrugada en adelante, no a medianoche
    if (BACKUP_ESTADO.subiendo) return;
    if (!b2Configurado() && !driveConfigurado()) return;
    if (!(await tocaRespaldar())) return;
    console.log('🗄️ Respaldo semanal: han pasado 7 días o más desde el último');
    respaldarAutomatico().catch(e => console.error(e));
  } catch(e) { console.error('Programador de respaldo:', e.message); }
}, 60 * 60 * 1000);

// ─── RESTAURACIÓN DESDE UN BACKUP ─────────────────────────────────────────────────
// Devuelve la base al estado de un archivo de respaldo. Es una operación destructiva, así
// que está protegida por tres cosas: exige rol admin, exige escribir la palabra RESTAURAR,
// y saca un respaldo de seguridad ANTES de tocar nada, por si la restauración era un error.
//
// Reglas de compatibilidad, para que un backup viejo siga sirviendo aunque la app haya
// cambiado desde entonces:
//   · Una tabla del backup que ya no existe en la base se ignora.
//   · Una columna que ya no existe se ignora; una columna nueva queda con su valor por defecto.
//   · Los contadores (id automáticos) se reajustan al final para que no choquen los siguientes.
async function restaurarBackup(datos, opciones){
  opciones = opciones || {};
  const soloTablas = Array.isArray(opciones.tablas) && opciones.tablas.length ? opciones.tablas : null;
  const informe = { restauradas: [], ignoradas: [], errores: [], filas: 0 };

  const tablasBackup = Object.keys(datos.tablas || {});
  if (!tablasBackup.length) throw new Error('El archivo no contiene tablas');

  // Qué tablas y columnas existen HOY en la base
  const rT = await pool.query("SELECT tablename FROM pg_tables WHERE schemaname='public'");
  const existentes = new Set(rT.rows.map(x => x.tablename));
  const rC = await pool.query("SELECT table_name, column_name FROM information_schema.columns WHERE table_schema='public'");
  const columnasDe = {};
  rC.rows.forEach(x => { (columnasDe[x.table_name] = columnasDe[x.table_name] || new Set()).add(x.column_name); });

  const objetivo = tablasBackup.filter(t => {
    if (soloTablas && !soloTablas.includes(t)) return false;
    if (!existentes.has(t)) { informe.ignoradas.push({ tabla: t, motivo: 'ya no existe en la base' }); return false; }
    if (!Array.isArray(datos.tablas[t])) { informe.ignoradas.push({ tabla: t, motivo: 'el backup guardó un error para esta tabla' }); return false; }
    return true;
  });
  if (!objetivo.length) throw new Error('Ninguna tabla del archivo se puede restaurar');

  const cli = await pool.connect();
  try {
    await cli.query('BEGIN');
    // Vaciar primero TODAS las tablas objetivo: así no importa el orden ni las relaciones
    await cli.query('TRUNCATE ' + objetivo.map(t => '"'+t+'"').join(', ') + ' RESTART IDENTITY CASCADE');

    for (const tabla of objetivo) {
      const filas = datos.tablas[tabla];
      if (!filas.length) { informe.restauradas.push({ tabla, filas: 0 }); continue; }
      const cols = Object.keys(filas[0]).filter(c => columnasDe[tabla] && columnasDe[tabla].has(c));
      if (!cols.length) { informe.ignoradas.push({ tabla, motivo: 'ninguna columna coincide' }); continue; }

      const LOTE = 200;
      for (let i = 0; i < filas.length; i += LOTE) {
        const trozo = filas.slice(i, i + LOTE);
        const valores = [];
        const marcadores = trozo.map((f, fi) => '(' + cols.map((c, ci) => {
          let v = f[c];
          if (v && typeof v === 'object') v = JSON.stringify(v);   // json/jsonb y arrays
          valores.push(v === undefined ? null : v);
          return '$' + (fi*cols.length + ci + 1);
        }).join(',') + ')').join(',');
        await cli.query(
          'INSERT INTO "'+tabla+'" (' + cols.map(c => '"'+c+'"').join(',') + ') VALUES ' + marcadores,
          valores
        );
      }
      informe.restauradas.push({ tabla, filas: filas.length });
      informe.filas += filas.length;
    }

    // Reajustar los contadores automáticos para que los próximos ids no choquen
    for (const tabla of objetivo) {
      try {
        await cli.query(`SELECT setval(pg_get_serial_sequence('"${tabla}"','id'),
          GREATEST((SELECT COALESCE(MAX(id),0) FROM "${tabla}"), 1))
          WHERE pg_get_serial_sequence('"${tabla}"','id') IS NOT NULL`);
      } catch(e) { /* la tabla no tiene id serial */ }
    }

    await cli.query('COMMIT');
  } catch(e) {
    try { await cli.query('ROLLBACK'); } catch(e2) {}
    throw e;
  } finally { cli.release(); }

  // Recargar en memoria lo que la app mantiene cacheado
  try {
    const rd = await pool.query("SELECT datos FROM ventas_data WHERE id_unico='principal'");
    if (rd.rows.length) { DATA_CACHE = JSON.parse(rd.rows[0].datos); DATA_SERVIDA = { clave:'', ts:0, data:null }; }
  } catch(e) {}

  return informe;
}

async function generarBackupCompleto() {
  const backup = { generado_en: new Date().toISOString(), version: 2, tablas: {} };
  // Lista DINÁMICA: todas las tablas públicas de la BD — así el backup nunca se
  // queda desactualizado cuando se agregan módulos nuevos
  let tablas = [];
  try {
    const rt = await pool.query("SELECT tablename FROM pg_tables WHERE schemaname='public' ORDER BY tablename");
    tablas = rt.rows.map(x => x.tablename);
  } catch(e) { tablas = TABLAS_BACKUP; }
  for (const tabla of tablas) {
    try {
      let r;
      if (tabla === 'documentos') {
        // Los PDF (BYTEA) van en base64: restaurables y mucho más compactos que el
        // formato Buffer que produciría JSON.stringify sobre el binario crudo
        r = await pool.query("SELECT id, nombre, tamano, subido_por, created_at, encode(archivo,'base64') AS archivo_base64 FROM documentos");
      } else {
        r = await pool.query(`SELECT * FROM ${tabla}`);
      }
      backup.tablas[tabla] = r.rows;
    } catch(e) {
      backup.tablas[tabla] = { error: e.message };
    }
  }
  // Resumen de conteos para verificar el backup de un vistazo
  backup.resumen = {};
  Object.entries(backup.tablas).forEach(([t, rows]) => {
    backup.resumen[t] = Array.isArray(rows) ? rows.length : 'ERROR';
  });
  return backup;
}

async function registrarDescargaBackup() {
  try {
    await pool.query(`
      INSERT INTO backup_registro (ultima_descarga) VALUES (NOW())
      ON CONFLICT (id_unico) DO UPDATE SET ultima_descarga = NOW()
    `);
  } catch(e) { console.error('Error registrando fecha de backup:', e.message); }
}

async function obtenerEstadoBackup() {
  try {
    const r = await pool.query('SELECT ultima_descarga FROM backup_registro LIMIT 1');
    const ultima = r.rows.length > 0 ? r.rows[0].ultima_descarga : null;
    const diasDesde = ultima ? Math.floor((Date.now() - new Date(ultima).getTime()) / (1000*60*60*24)) : null;
    return {
      ultima_descarga: ultima,
      dias_desde_ultima_descarga: diasDesde,
      necesita_backup: diasDesde === null || diasDesde >= 7
    };
  } catch(e) {
    return { ultima_descarga: null, dias_desde_ultima_descarga: null, necesita_backup: true, error: e.message };
  }
}


async function cargarDataDesdeDB() {
  try {
    const r = await pool.query("SELECT datos FROM ventas_data ORDER BY actualizado_at DESC LIMIT 1");
    if (r.rows.length > 0) {
      DATA_CACHE = JSON.parse(r.rows[0].datos);
      DATA_CACHE_TS = new Date().toISOString();
      // Consolidar productos_mes al cargar para eliminar duplicados acumulados
      // (bug histórico donde fusionarAnioActualEnCache concatenaba sin consolidar)
      Object.values(DATA_CACHE).forEach(clientes => {
        (clientes||[]).forEach(cli => {
          if(cli.productos_mes && cli.productos_mes.length > 0) {
            cli.productos_mes = consolidarProductosMes(cli.productos_mes);
          }
        });
      });
      console.log(`✓ DATA cargada desde PostgreSQL: ` + Object.keys(DATA_CACHE).length + ` vendedoras`);
    // Auto-fix: asegurar que Giovanna y Ana tengan editar_planificacion
    pool.query(
      `UPDATE usuarios SET modulos = CASE
         WHEN modulos IS NULL OR modulos = '' THEN 'editar_planificacion'
         WHEN modulos NOT LIKE '%editar_planificacion%' THEN modulos || ',editar_planificacion'
         ELSE modulos
       END WHERE nombre ILIKE '%giovanna%' OR nombre ILIKE '%ana%'`
    ).catch(()=>{});
      // Disparar regeneración del año actual en background para limpiar datos desde Contifico
      setTimeout(() => regenerarDataAutomatico(), 5000);
    } else {
      try {
        const raw = fs.readFileSync(path.join(__dirname, 'data.json'), 'utf8');
        DATA_CACHE = JSON.parse(raw);
        DATA_CACHE_TS = new Date().toISOString();
        console.log('✓ DATA cargada desde data.json: ' + Object.keys(DATA_CACHE).length + ' vendedoras');
      } catch(e) { console.log('Sin data.json, esperando regeneración'); DATA_CACHE = {}; }
    }
  } catch(e) { console.error('Error cargando DATA:', e.message); DATA_CACHE = {}; }
}

async function guardarDataEnDB(data) {
  try {
    const json = JSON.stringify(data);
    await pool.query(`
      INSERT INTO ventas_data (datos, actualizado_at) VALUES ($1, NOW())
      ON CONFLICT (id_unico) DO UPDATE SET datos = $1, actualizado_at = NOW()
    `, [json]);
    DATA_CACHE = data;
    DATA_CACHE_TS = new Date().toISOString();
    console.log('✓ DATA guardada en PostgreSQL');
  } catch(e) { console.error('Error guardando DATA en DB:', e.message); }
}

// ─── REGENERACIÓN AUTOMÁTICA DIARIA (madrugada, hora Ecuador) ───────────────
// Trae desde el 1 de enero del año EN CURSO hasta hoy (no años anteriores: esos ya están
// cerrados contablemente y no cambian, así que regenerarlos cada noche sería trabajo
// desperdiciado — solo agrega tiempo de ejecución y carga sobre Contifico sin beneficio).
// Si en algún momento se necesita corregir datos de años anteriores, usar el botón manual
// de Configuración indicando el rango de fechas que corresponda.
// ─── VENTAS POR DÍA POR MARCA: cálculo y caché en segundo plano ─────────────
global._vdmCache = global._vdmCache || {};
global._vdmCalculando = global._vdmCalculando || {};
async function calcularVentasDiaMarca(anio, mes) {
  const cacheKey = anio + '-' + mes;
  if (global._vdmCalculando[cacheKey]) return;
  global._vdmCalculando[cacheKey] = true;
  try {
    const mm = String(mes).padStart(2,'0');
    const ultimoDia = new Date(anio, mes, 0).getDate();
    const MARCAS_VDM = ['ZIAJA','BIOSKIN','ZIAJA PRO','ERAYBA'];
    const porMarca = {}; MARCAS_VDM.forEach(m => porMarca[m] = {});
    const vistos = new Set();
    let nextU = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=01/${mm}/${anio}&fecha_final=${String(ultimoDia).padStart(2,'0')}/${mm}/${anio}&page_size=100`;
    let pags = 0;
    while (nextU && pags < 60) {
      const data = await paginaContifico(nextU);   // si Contifico cae, error: no un mes a medias
      (data.results || []).forEach(d => {
        if (d.tipo_registro !== 'CLI' || d.anulado) return;
        if (noEsVenta(d)) return;
        if (String(d.cliente?.ruc || d.cliente?.cedula || '').trim() === '1793143660001') return;
        const dk = d.id || d.documento;
        if (vistos.has(dk)) return; vistos.add(dk);
        const signo = esNotaCredito(d) ? -1 : 1;
        const dia = parseInt(String(d.fecha_emision||'').split('/')[0]) || 0;
        if (!dia) return;
        (d.detalles || []).forEach(det => {
          const info = catalogoProductos[det.producto_id];
          if (!info) return;
          let mN = String(info.marca||'').toUpperCase().trim();
          if (mN.replace(/\s+/g,'') === 'ZIAJAPRO') mN = 'ZIAJA PRO';
          if (!porMarca[mN]) return;
          const base = signo * parseFloat(det.base_gravable || det.base_cero || 0);
          porMarca[mN][dia] = (porMarca[mN][dia] || 0) + base;
        });
      });
      nextU = data.next || null;
      pags++;
    }
    const totales = {};
    MARCAS_VDM.forEach(m => {
      Object.keys(porMarca[m]).forEach(dv => { porMarca[m][dv] = Math.round(porMarca[m][dv]*100)/100; });
      totales[m] = Math.round(Object.values(porMarca[m]).reduce((a,b)=>a+b,0)*100)/100;
    });
    global._vdmCache[cacheKey] = { ts: Date.now(), data: { ok:true, anio, mes, marcas: porMarca, totales } };
    console.log(`✓ Ventas día×marca ${cacheKey} calculadas (${pags} páginas)`);
  } catch(e) { console.error('Error calculando ventas día×marca:', e.message); }
  global._vdmCalculando[cacheKey] = false;
}
// Mantener SIEMPRE caliente el mes actual: al arrancar y cada 10 minutos
setTimeout(() => { const h = nowEC(); calcularVentasDiaMarca(h.getFullYear(), h.getMonth()+1); }, 90 * 1000);
setInterval(() => { const h = nowEC(); calcularVentasDiaMarca(h.getFullYear(), h.getMonth()+1); }, 10 * 60 * 1000);

async function regenerarDataAutomatico() {
  if (regenerandoEnProceso) {
    console.log('Regeneración automática diaria pospuesta: otra regeneración en curso — reintento en 20 min');
    setTimeout(regenerarDataAutomatico, 20 * 60 * 1000);
    return;
  }
  regenerandoEnProceso = true;
  try {
    const hoy = nowEC();
    // RECONSTRUCCIÓN COMPLETA desde 2022: la antigua "fusión" del año actual sobre el caché
    // duplicaba datos sutilmente (el fantasma de +$725 de Liseth). Reconstruir todo desde
    // cero tarda unos minutos más pero es matemáticamente incapaz de duplicar.
    const fi = '01/01/2022';
    // Hasta AYER: lo de hoy vive en el caché en vivo y el frontend lo suma aparte
    const ayerR = new Date(hoy); ayerR.setDate(hoy.getDate()-1);
    const ff = fmtDateEC(ayerR);
    console.log(`⏰ Regeneración automática diaria (histórico completo): ${fi} al ${ff}`);
    const dataAnio = await generarDataJson(fi, ff);
    if (!Object.keys(dataAnio||{}).length && DATA_CACHE && Object.keys(DATA_CACHE).length)
      throw new Error('la regeneración devolvió vacío; se conserva el histórico guardado');
    await guardarDataEnDB(dataAnio);
    // Marca hasta qué día llega el caché. Todo lo posterior lo completa /api/ventas-pendientes,
    // así ningún día puede quedar en tierra de nadie si la regeneración se atrasa o falla.
    try { await setConfigApp('data_hasta', ff); PEND_CACHE = { ts:0, clave:'', data:null }; } catch(e) {}
    try { fs.writeFileSync(path.join(__dirname, 'data.json'), JSON.stringify(dataAnio, null, 2)); } catch(e) {}
    console.log('✓ Regeneración automática completada (histórico completo reconstruido)');
  } catch(e) { console.error('Error en regeneración automática:', e.message); }
  regenerandoEnProceso = false;
}
// Programar para correr a las 2:00 AM hora Ecuador (UTC-5) cada día
// SEGURO: si un deploy/reinicio se comió la regeneración de las 2 AM, el data.json
// amanece sin el día anterior. Al arrancar (y cada 2 horas) se verifica la frescura:
// si la última regeneración tiene más de 26 horas, se regenera automáticamente.
async function verificarFrescuraData(){
  try {
    if (regenerandoEnProceso) return;
    const r = await pool.query("SELECT actualizado_at FROM ventas_data WHERE id_unico='principal'");
    const ts = r.rows.length ? new Date(r.rows[0].actualizado_at).getTime() : 0;
    const horas = (Date.now() - ts) / 3600000;
    // Además del umbral de 26h: si HOY (Ecuador) aún no ha corrido ninguna regeneración
    // y ya pasaron las 2:30 AM, regenerar — garantiza que cada mañana esté el día anterior
    const fechaUltEC = ts ? new Date(ts).toLocaleDateString('en-CA', { timeZone: 'America/Guayaquil' }) : '';
    const ahoraEC = nowEC();
    const hoyEC = ahoraEC.toLocaleDateString('en-CA');
    const noCorrioHoy = fechaUltEC !== hoyEC && (ahoraEC.getHours() > 2 || (ahoraEC.getHours() === 2 && ahoraEC.getMinutes() >= 30));
    // Tercer chequeo, el más confiable: si el último día CON VENTAS del caché quedó a más
    // de 2 días de ayer, el caché está rezagado sin importar qué diga el timestamp.
    let rezagado = false;
    try {
      const ult = ultimoDiaEnCache();
      if (ult) {
        const ayer = new Date(ahoraEC); ayer.setDate(ayer.getDate() - 1);
        const diasAtras = Math.floor((ayer - ult) / 86400000);
        if (diasAtras > 2) { rezagado = true; console.log(`⚠️ Caché rezagado: último día con ventas ${fmtDateEC(ult)} (${diasAtras} días atrás)`); }
      }
    } catch(e) {}
    if (horas > 26 || noCorrioHoy || rezagado) {
      console.log(`⚠️ data.json desactualizado (última regen: ${fechaUltEC || 'nunca'} · hace ${Math.round(horas)}h) — regenerando ahora...`);
      regenerarDataAutomatico();
    }
  } catch(e) { console.error('Error verificando frescura de data:', e.message); }
}
setTimeout(verificarFrescuraData, 4 * 60 * 1000);       // al arrancar (tras cargar el catálogo)
setInterval(verificarFrescuraData, 60 * 60 * 1000); // y cada hora como respaldo

function programarRegeneracionDiaria() {
  const ahora = new Date();
  const proxima = new Date(ahora);
  proxima.setUTCHours(7, 0, 0, 0); // 2:00 AM Ecuador = 7:00 AM UTC
  if (proxima <= ahora) proxima.setUTCDate(proxima.getUTCDate() + 1);
  const msHastaProxima = proxima - ahora;
  setTimeout(() => {
    regenerarDataAutomatico();
    setInterval(regenerarDataAutomatico, 24 * 60 * 60 * 1000);
  }, msHastaProxima);
  console.log(`⏰ Próxima regeneración automática programada: ${proxima.toISOString()}`);
}

async function initDB() {
  try {
    await pool.query(`
      CREATE TABLE IF NOT EXISTS ventas_data (
        id SERIAL PRIMARY KEY,
        id_unico VARCHAR(10) DEFAULT 'principal' UNIQUE,
        datos TEXT NOT NULL,
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS inventario_data (
        id SERIAL PRIMARY KEY,
        id_unico VARCHAR(10) DEFAULT 'principal' UNIQUE,
        fecha_corte DATE,
        datos TEXT NOT NULL,
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS backup_registro (
        id SERIAL PRIMARY KEY,
        id_unico VARCHAR(10) DEFAULT 'principal' UNIQUE,
        ultima_descarga TIMESTAMP
      );
      CREATE TABLE IF NOT EXISTS provincias_override (
        id SERIAL PRIMARY KEY,
        id_unico VARCHAR(10) DEFAULT 'principal' UNIQUE,
        datos TEXT NOT NULL,
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS sku_por_marca (
        id SERIAL PRIMARY KEY,
        id_unico VARCHAR(10) DEFAULT 'principal' UNIQUE,
        datos TEXT NOT NULL,
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS mercately_metas (
        id SERIAL PRIMARY KEY,
        id_unico VARCHAR(10) DEFAULT 'principal' UNIQUE,
        datos TEXT NOT NULL,
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS mercately_registros (
        id SERIAL PRIMARY KEY,
        asesora VARCHAR(255) NOT NULL,
        anio INTEGER NOT NULL,
        mes INTEGER NOT NULL,
        cantidad INTEGER NOT NULL DEFAULT 0, -- ACUMULADO TOTAL de clientes en Mercately a fin de ese mes (no el "++" mensual, que se calcula restando el acumulado del mes anterior)
        actualizado_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(asesora, anio, mes)
      );
      CREATE TABLE IF NOT EXISTS contifico_clientes_metas (
        id SERIAL PRIMARY KEY,
        id_unico VARCHAR(10) DEFAULT 'principal' UNIQUE,
        datos TEXT NOT NULL,
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS contifico_clientes_registros (
        id SERIAL PRIMARY KEY,
        asesora VARCHAR(255) NOT NULL,
        anio INTEGER NOT NULL,
        mes INTEGER NOT NULL,
        cantidad INTEGER NOT NULL DEFAULT 0, -- ACUMULADO TOTAL de clientes asignados en Contifico a fin de ese mes (contado automáticamente al subir el Excel de Personas)
        actualizado_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(asesora, anio, mes)
      );
      CREATE TABLE IF NOT EXISTS casa_abierta_registros (
        id SERIAL PRIMARY KEY,
        asesora VARCHAR(255) NOT NULL,
        anio INTEGER NOT NULL,
        mes INTEGER NOT NULL,
        nombre_estetica VARCHAR(500) NOT NULL,
        actualizado_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(asesora, anio, mes)
      );
      CREATE TABLE IF NOT EXISTS visitas (
        id SERIAL PRIMARY KEY, lugar VARCHAR(255) NOT NULL,
        tipo VARCHAR(50) NOT NULL, asesora VARCHAR(255) NOT NULL,
        fecha TIMESTAMP DEFAULT NOW(), notas TEXT,
        inversion NUMERIC(10,2) DEFAULT 0
      );
      ALTER TABLE visitas ADD COLUMN IF NOT EXISTS inversion NUMERIC(10,2) DEFAULT 0;
      CREATE TABLE IF NOT EXISTS usuarios (
        id SERIAL PRIMARY KEY, nombre VARCHAR(255) NOT NULL,
        usuario VARCHAR(100) UNIQUE NOT NULL, password VARCHAR(255) NOT NULL,
        rol VARCHAR(50) DEFAULT 'asesora', modulos TEXT DEFAULT 'ventas,visitas,kpis,inventario',
        activo BOOLEAN DEFAULT true, created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS planificacion (
        id SERIAL PRIMARY KEY, asesora VARCHAR(255) NOT NULL,
        semana DATE NOT NULL, dia VARCHAR(20), sector VARCHAR(255),
        cliente VARCHAR(255), coordinado BOOLEAN DEFAULT false,
        visitado_at VARCHAR(20),
        created_at TIMESTAMP DEFAULT NOW()
      );
      ALTER TABLE planificacion ADD COLUMN IF NOT EXISTS visitado_at VARCHAR(20);
      ALTER TABLE planificacion ADD COLUMN IF NOT EXISTS primera_compra_at VARCHAR(20);
      ALTER TABLE planificacion ADD COLUMN IF NOT EXISTS recompra_at VARCHAR(20);
      ALTER TABLE planificacion ADD COLUMN IF NOT EXISTS observaciones TEXT;
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS facturado_ayer BOOLEAN DEFAULT false;
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS fecha_control DATE;
      -- Migración única: pedidos movidos antes (cambiaban fecha) → restaurar fecha original
      UPDATE pedidos_web SET fecha_control = fecha, fecha = fecha - INTERVAL '1 day'
        WHERE facturado_ayer = true AND fecha_control IS NULL;
      CREATE TABLE IF NOT EXISTS capacitaciones (
        id SERIAL PRIMARY KEY,
        fecha DATE NOT NULL,
        ciudad VARCHAR(255),
        tema VARCHAR(500),
        direccion TEXT,
        horario VARCHAR(100),
        valor NUMERIC(10,2),
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_cap_fecha ON capacitaciones(fecha);
      CREATE TABLE IF NOT EXISTS institutos (
        id SERIAL PRIMARY KEY,
        fecha DATE NOT NULL,
        nombre_instituto VARCHAR(500),
        actividad VARCHAR(100),
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_inst_fecha ON institutos(fecha);
      CREATE TABLE IF NOT EXISTS giras (
        id SERIAL PRIMARY KEY,
        asesora VARCHAR(255),
        fecha DATE NOT NULL,
        ciudad VARCHAR(255),
        valor_viaticos NUMERIC(10,2),
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_giras_fecha ON giras(fecha);
      ALTER TABLE giras ADD COLUMN IF NOT EXISTS valor_hotel NUMERIC(10,2) DEFAULT 0;
      ALTER TABLE giras ADD COLUMN IF NOT EXISTS valor_mercately NUMERIC(10,2) DEFAULT 0;
      CREATE TABLE IF NOT EXISTS casas_abiertas (
        id SERIAL PRIMARY KEY,
        asesora VARCHAR(255),
        fecha DATE NOT NULL,
        cliente VARCHAR(500),
        consignacion TEXT,
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_casas_fecha ON casas_abiertas(fecha);
      CREATE TABLE IF NOT EXISTS asesor_zonas (
        id SERIAL PRIMARY KEY, asesora VARCHAR(255) NOT NULL,
        zona VARCHAR(255) NOT NULL, sector VARCHAR(255) NOT NULL,
        created_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(asesora, zona, sector)
      );
      CREATE TABLE IF NOT EXISTS asesor_provincias (
        id SERIAL PRIMARY KEY, asesora VARCHAR(255) NOT NULL,
        provincia VARCHAR(255) NOT NULL,
        created_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(asesora, provincia)
      );
      CREATE TABLE IF NOT EXISTS clientes_provincias (
        id SERIAL PRIMARY KEY,
        usuario_id INTEGER NOT NULL,
        provincia VARCHAR(100) NOT NULL,
        created_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(usuario_id, provincia)
      );
      CREATE TABLE IF NOT EXISTS envios_servientrega (
        id SERIAL PRIMARY KEY,
        guia VARCHAR(20) NOT NULL,
        fecha DATE NOT NULL,
        destinatario VARCHAR(500),
        razon_social VARCHAR(500),
        ciudad VARCHAR(255),
        created_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(guia, fecha)
      );
      ALTER TABLE envios_servientrega ADD COLUMN IF NOT EXISTS email_destino VARCHAR(255);
      ALTER TABLE envios_servientrega ADD COLUMN IF NOT EXISTS email_enviado_at TIMESTAMP;
      ALTER TABLE envios_servientrega ADD COLUMN IF NOT EXISTS email_error TEXT;
      CREATE INDEX IF NOT EXISTS idx_envios_fecha ON envios_servientrega(fecha);
      CREATE INDEX IF NOT EXISTS idx_envios_destinatario ON envios_servientrega(LOWER(destinatario));
      CREATE INDEX IF NOT EXISTS idx_envios_razon_social ON envios_servientrega(LOWER(razon_social));
      CREATE TABLE IF NOT EXISTS facturas_detalle (
        id SERIAL PRIMARY KEY,
        documento_id VARCHAR(100) NOT NULL,
        fecha DATE NOT NULL,
        documento VARCHAR(100),
        cliente_nombre VARCHAR(500),
        vendedor_nombre VARCHAR(255),
        subtotal NUMERIC(12,2) DEFAULT 0,
        total NUMERIC(12,2) DEFAULT 0,
        actualizado_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(documento_id, fecha)
      );
      CREATE INDEX IF NOT EXISTS idx_facturas_fecha ON facturas_detalle(fecha);
      CREATE TABLE IF NOT EXISTS pedidos_web (
        id SERIAL PRIMARY KEY,
        numero_pedido VARCHAR(50) NOT NULL UNIQUE,
        fecha DATE NOT NULL,
        cliente_nombre VARCHAR(500),
        cedula_ruc VARCHAR(20),
        telefono VARCHAR(20),
        subtotal NUMERIC(12,2) DEFAULT 0,
        total NUMERIC(12,2) DEFAULT 0,
        productos TEXT,
        email_uid VARCHAR(100),
        facturado BOOLEAN DEFAULT false,
        documento_factura VARCHAR(100),
        html_crudo TEXT,
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_pedidos_fecha ON pedidos_web(fecha);
      CREATE INDEX IF NOT EXISTS idx_pedidos_cedula ON pedidos_web(cedula_ruc);
      CREATE INDEX IF NOT EXISTS idx_pedidos_cliente ON pedidos_web(LOWER(cliente_nombre));
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS html_crudo TEXT;
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS email VARCHAR(200);
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS direccion VARCHAR(400);
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS ciudad VARCHAR(150);
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS provincia_env VARCHAR(150);
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS nota_cliente TEXT;
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS prefactura_doc VARCHAR(100);
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS prefactura_at TIMESTAMP;
      -- Cómo pagó la clienta (tarjeta, transferencia…). Se guarda el texto tal cual lo
      -- da WooCommerce y la app lo traduce a una etiqueta corta al mostrarlo.
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS metodo_pago VARCHAR(120);
      -- Datos del cobro con tarjeta (Nuvei u otra pasarela): código de transacción,
      -- autorización, tarjeta… tal como los deja WooCommerce
      ALTER TABLE pedidos_web ADD COLUMN IF NOT EXISTS pago_info TEXT;
      CREATE TABLE IF NOT EXISTS metas_visitas (
        id SERIAL PRIMARY KEY,
        asesora VARCHAR(255) NOT NULL UNIQUE,
        meta INTEGER NOT NULL DEFAULT 30,
        updated_at TIMESTAMP DEFAULT NOW()
      );
      ALTER TABLE capacitaciones ADD COLUMN IF NOT EXISTS tipo VARCHAR(20);
      ALTER TABLE capacitaciones ADD COLUMN IF NOT EXISTS provincia VARCHAR(50);
      ALTER TABLE capacitaciones ADD COLUMN IF NOT EXISTS modalidad VARCHAR(20);
      ALTER TABLE capacitaciones ADD COLUMN IF NOT EXISTS realizada BOOLEAN DEFAULT false;
      ALTER TABLE institutos ADD COLUMN IF NOT EXISTS tipo_actividad VARCHAR(20);
      ALTER TABLE institutos ADD COLUMN IF NOT EXISTS realizada BOOLEAN DEFAULT false;
      ALTER TABLE institutos ADD COLUMN IF NOT EXISTS aperturado BOOLEAN DEFAULT false;
      ALTER TABLE giras ADD COLUMN IF NOT EXISTS coordinada BOOLEAN DEFAULT false;
      ALTER TABLE giras ADD COLUMN IF NOT EXISTS realizada BOOLEAN DEFAULT false;
      ALTER TABLE giras ADD COLUMN IF NOT EXISTS ciudad_visita VARCHAR(100);
      ALTER TABLE giras ADD COLUMN IF NOT EXISTS fecha_fin DATE;
      ALTER TABLE casas_abiertas ADD COLUMN IF NOT EXISTS coordinada BOOLEAN DEFAULT false;
      ALTER TABLE casas_abiertas ADD COLUMN IF NOT EXISTS realizada BOOLEAN DEFAULT false;
      CREATE TABLE IF NOT EXISTS revisiones_lunes (
        id SERIAL PRIMARY KEY,
        asesora VARCHAR(255) NOT NULL,
        semana DATE NOT NULL,
        revisado BOOLEAN DEFAULT false,
        UNIQUE(asesora, semana)
      );
      CREATE TABLE IF NOT EXISTS kpi_metas (
        id SERIAL PRIMARY KEY,
        clave VARCHAR(50) NOT NULL UNIQUE,
        meta VARCHAR(100) NOT NULL,
        updated_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS equipos (
        id SERIAL PRIMARY KEY,
        nombre VARCHAR(100) NOT NULL UNIQUE,
        lider VARCHAR(255),
        activo BOOLEAN DEFAULT true,
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS equipo_miembros (
        id SERIAL PRIMARY KEY,
        equipo_id INTEGER NOT NULL REFERENCES equipos(id) ON DELETE CASCADE,
        usuario_nombre VARCHAR(255) NOT NULL,
        UNIQUE(equipo_id, usuario_nombre)
      );
      CREATE TABLE IF NOT EXISTS push_subscriptions (
        id SERIAL PRIMARY KEY,
        usuario_id INTEGER,
        usuario_nombre VARCHAR(255),
        endpoint TEXT NOT NULL UNIQUE,
        p256dh TEXT,
        auth TEXT,
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS testers (
        id SERIAL PRIMARY KEY,
        cliente_id VARCHAR(100) NOT NULL,
        cliente_nombre VARCHAR(500) NOT NULL,
        cliente_cedula VARCHAR(50),
        categoria VARCHAR(255),
        producto TEXT NOT NULL,
        codigo VARCHAR(50),
        fecha_entrega DATE,
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_testers_cliente ON testers(cliente_id);
      CREATE INDEX IF NOT EXISTS idx_testers_nombre ON testers(LOWER(cliente_nombre));
      CREATE INDEX IF NOT EXISTS idx_testers_cedula ON testers(cliente_cedula);
      ALTER TABLE testers ADD COLUMN IF NOT EXISTS cliente_cedula VARCHAR(50);
      CREATE TABLE IF NOT EXISTS documentos (
        id SERIAL PRIMARY KEY,
        nombre VARCHAR(500) NOT NULL,
        tamano INTEGER,
        subido_por VARCHAR(255),
        archivo BYTEA NOT NULL,
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS nsos (
        id SERIAL PRIMARY KEY,
        marca VARCHAR(100),
        nombre VARCHAR(500) NOT NULL,
        nso VARCHAR(100),
        created_at TIMESTAMP DEFAULT NOW()
      );
      ALTER TABLE nsos ADD COLUMN IF NOT EXISTS etiqueta TEXT;
      ALTER TABLE nsos ADD COLUMN IF NOT EXISTS etiqueta_pdf BYTEA;
      ALTER TABLE nsos ADD COLUMN IF NOT EXISTS etq_nombre VARCHAR(400);
      ALTER TABLE nsos ADD COLUMN IF NOT EXISTS etq_bytes INTEGER;
      ALTER TABLE nsos ADD COLUMN IF NOT EXISTS etq_subido_at TIMESTAMP;
      ALTER TABLE nsos ADD COLUMN IF NOT EXISTS certificado BYTEA;
      ALTER TABLE nsos ADD COLUMN IF NOT EXISTS cert_nombre VARCHAR(400);
      ALTER TABLE nsos ADD COLUMN IF NOT EXISTS cert_bytes INTEGER;
      ALTER TABLE nsos ADD COLUMN IF NOT EXISTS cert_subido_at TIMESTAMP;
      CREATE TABLE IF NOT EXISTS referidos (
        id SERIAL PRIMARY KEY,
        cliente VARCHAR(500),
        referido VARCHAR(500),
        telefono VARCHAR(100),
        fecha DATE,
        message_id VARCHAR(300),
        contactado BOOLEAN DEFAULT false,
        contactado_at VARCHAR(30),
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE UNIQUE INDEX IF NOT EXISTS idx_referidos_msgid ON referidos(message_id);
      ALTER TABLE referidos ADD COLUMN IF NOT EXISTS bono BOOLEAN DEFAULT false;
      ALTER TABLE referidos ADD COLUMN IF NOT EXISTS bono_at VARCHAR(30);
      ALTER TABLE referidos ADD COLUMN IF NOT EXISTS primera_compra BOOLEAN DEFAULT false;
      ALTER TABLE referidos ADD COLUMN IF NOT EXISTS primera_compra_at VARCHAR(30);
      -- Cuánto se demora cada clienta en pagar. Se llena solo: la sincronización de
      -- cartera guarda una foto diaria del saldo de cada factura, y el día que el saldo
      -- pasa de algo a cero es el día que pagó.
      CREATE TABLE IF NOT EXISTS facturas_pago (
        documento_id VARCHAR(64) PRIMARY KEY,
        identificacion VARCHAR(20),
        cliente VARCHAR(300),
        documento VARCHAR(60),
        fecha_emision DATE,
        dias_credito INT DEFAULT 30,
        total NUMERIC(14,2) DEFAULT 0,
        visto_pendiente_at DATE,      -- primera vez que la vimos con saldo
        pagado_at DATE,               -- día en que el saldo llegó a cero
        dias_en_pagar INT,            -- pagado_at - fecha_emision
        medible BOOLEAN DEFAULT true, -- false = ya estaba pagada antes de empezar a medir
        actualizado TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_fpago_ident ON facturas_pago(identificacion);
      CREATE INDEX IF NOT EXISTS idx_fpago_pagado ON facturas_pago(pagado_at);

      CREATE TABLE IF NOT EXISTS personas (
        id SERIAL PRIMARY KEY,
        cedula VARCHAR(50),
        ruc VARCHAR(50),
        razon_social VARCHAR(500) NOT NULL,
        telefono VARCHAR(200),
        direccion TEXT,
        email VARCHAR(255),
        vendedor VARCHAR(255),
        updated_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_personas_cedula ON personas(cedula);
      CREATE INDEX IF NOT EXISTS idx_personas_ruc ON personas(ruc);
      CREATE INDEX IF NOT EXISTS idx_personas_nombre ON personas(LOWER(razon_social));
      ALTER TABLE personas ALTER COLUMN telefono TYPE VARCHAR(200);
      ALTER TABLE personas ALTER COLUMN cedula TYPE VARCHAR(50);
      ALTER TABLE personas ADD COLUMN IF NOT EXISTS instituto VARCHAR(200);
      ALTER TABLE personas ADD COLUMN IF NOT EXISTS origen VARCHAR(20);
      -- Código de asesora que Contifico guarda en la "Categoría" de cada clienta
      -- (ej. Ase.MFG). Es estable: si cambia la persona, se cambia a quién apunta el
      -- código y la cartera entera se mueve sin tocar el histórico de facturas.
      ALTER TABLE personas ADD COLUMN IF NOT EXISTS categoria VARCHAR(120);
      CREATE INDEX IF NOT EXISTS idx_personas_categoria ON personas(UPPER(categoria));
      UPDATE personas SET origen='institutos' WHERE origen IS NULL AND instituto IS NOT NULL
        AND (vendedor IS NULL OR vendedor='') AND (telefono IS NULL OR telefono='') AND (email IS NULL OR email='');
      ALTER TABLE facturas_detalle ADD COLUMN IF NOT EXISTS cedula_ruc VARCHAR(50);
      -- Liquidaciones de importación: una fila por importación, con los totales ya
      -- resueltos y el desglose por categoría de gasto. El detalle por producto va aparte.
      CREATE TABLE IF NOT EXISTS importaciones (
        id SERIAL PRIMARY KEY,
        marca VARCHAR(80) NOT NULL,
        numero VARCHAR(40) NOT NULL,
        fecha DATE,
        unidades INT DEFAULT 0,
        fob_eur NUMERIC(14,2) DEFAULT 0,          -- producto en origen
        flete_ext_eur NUMERIC(14,2) DEFAULT 0,    -- transporte y embalaje exterior
        fob_neto_eur NUMERIC(14,2) DEFAULT 0,
        fob_neto_usd NUMERIC(14,2) DEFAULT 0,
        cif_usd NUMERIC(14,2) DEFAULT 0,          -- gastos locales
        total_usd NUMERIC(14,2) DEFAULT 0,
        iva_recuperable NUMERIC(14,2) DEFAULT 0,  -- crédito tributario, NO es costo
        categorias JSONB,                          -- { categoria: monto_usd }
        gastos JSONB,                              -- líneas originales, para auditar
        archivo VARCHAR(200),
        subido_at TIMESTAMP DEFAULT NOW(),
        UNIQUE (marca, numero)
      );
      CREATE TABLE IF NOT EXISTS importaciones_detalle (
        id SERIAL PRIMARY KEY,
        importacion_id INT REFERENCES importaciones(id) ON DELETE CASCADE,
        codigo VARCHAR(60),
        categoria_prod VARCHAR(60),
        descripcion VARCHAR(300),
        unidades NUMERIC(12,2) DEFAULT 0,
        fob_unit_eur NUMERIC(12,4) DEFAULT 0,
        costo_unit_usd NUMERIC(12,4) DEFAULT 0,
        costo_total_usd NUMERIC(14,2) DEFAULT 0
      );
      CREATE INDEX IF NOT EXISTS idx_impdet ON importaciones_detalle(importacion_id);
      -- Los códigos y categorías de producto que manda la contadora a veces son largos:
      -- ampliamos para que una liquidación no falle por el largo de un texto.
      ALTER TABLE importaciones ALTER COLUMN marca TYPE VARCHAR(200);
      ALTER TABLE importaciones ALTER COLUMN numero TYPE VARCHAR(120);
      ALTER TABLE importaciones ALTER COLUMN archivo TYPE VARCHAR(500);
      ALTER TABLE importaciones_detalle ALTER COLUMN codigo TYPE VARCHAR(200);
      ALTER TABLE importaciones_detalle ALTER COLUMN categoria_prod TYPE VARCHAR(200);
      ALTER TABLE importaciones_detalle ALTER COLUMN descripcion TYPE VARCHAR(1000);

      CREATE TABLE IF NOT EXISTS caja_saldos (
        id SERIAL PRIMARY KEY,
        mes_key VARCHAR(7) NOT NULL,
        tipo VARCHAR(10) NOT NULL DEFAULT 'banco',   -- 'banco' | 'cobro'
        nombre VARCHAR(200) NOT NULL,
        monto NUMERIC(14,2) NOT NULL DEFAULT 0,
        orden INTEGER DEFAULT 0,
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_caja_saldos_mes ON caja_saldos(mes_key);
      CREATE TABLE IF NOT EXISTS caja_pagos (
        id SERIAL PRIMARY KEY,
        mes_key VARCHAR(7) NOT NULL,
        dia INTEGER NOT NULL DEFAULT 1,
        concepto VARCHAR(300) NOT NULL,
        monto NUMERIC(14,2) NOT NULL DEFAULT 0,
        fuente VARCHAR(120),
        pagado BOOLEAN DEFAULT false,
        recurrente BOOLEAN DEFAULT false,
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_caja_pagos_mes ON caja_pagos(mes_key);
      CREATE TABLE IF NOT EXISTS finanzas_reportes (
        id SERIAL PRIMARY KEY,
        tipo VARCHAR(20) NOT NULL,          -- 'pyg' | 'balance'
        anio INTEGER NOT NULL,
        datos TEXT NOT NULL,
        archivo VARCHAR(300),
        actualizado_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(tipo, anio)
      );
      CREATE TABLE IF NOT EXISTS producto_costos (
        codigo VARCHAR(100) PRIMARY KEY,
        nombre VARCHAR(500),
        costo NUMERIC(14,6) NOT NULL DEFAULT 0,
        fuente VARCHAR(120),
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS stock_bodegas (
        id SERIAL PRIMARY KEY,
        producto_id VARCHAR(30) NOT NULL,
        codigo VARCHAR(100),
        nombre VARCHAR(500),
        marca VARCHAR(100),
        bodega VARCHAR(200) NOT NULL,
        cantidad NUMERIC(13,2) DEFAULT 0,
        actualizado_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(producto_id, bodega)
      );
      CREATE TABLE IF NOT EXISTS kpis_control_notas (
        id SERIAL PRIMARY KEY,
        mes_key VARCHAR(7) NOT NULL,
        panel VARCHAR(30) NOT NULL,
        texto TEXT,
        actualizado_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(mes_key, panel)
      );
      CREATE TABLE IF NOT EXISTS viaticos_tarifas (
        id SERIAL PRIMARY KEY,
        provincia VARCHAR(100) NOT NULL,
        ciudad VARCHAR(200) NOT NULL,
        desayuno NUMERIC(10,2) DEFAULT 0,
        almuerzo NUMERIC(10,2) DEFAULT 0,
        cena NUMERIC(10,2) DEFAULT 0,
        hotel NUMERIC(10,2) DEFAULT 0,
        transporte NUMERIC(10,2) DEFAULT 0,
        taxi NUMERIC(10,2) DEFAULT 0,
        created_at TIMESTAMP DEFAULT NOW()
      );
      ALTER TABLE viaticos_tarifas ADD COLUMN IF NOT EXISTS dias NUMERIC(6,2) DEFAULT 0;
      ALTER TABLE viaticos_tarifas ADD COLUMN IF NOT EXISTS googlemaps NUMERIC(10,2) DEFAULT 0;
      CREATE TABLE IF NOT EXISTS nomina_detalle (
        id SERIAL PRIMARY KEY,
        mes_key VARCHAR(7) NOT NULL,
        cedula VARCHAR(20),
        empleado VARCHAR(300),
        cargo VARCHAR(200),
        dias NUMERIC(6,2) DEFAULT 0,
        sueldo NUMERIC(12,2) DEFAULT 0,
        horas_extra NUMERIC(12,2) DEFAULT 0,
        movilizacion NUMERIC(12,2) DEFAULT 0,
        comisiones NUMERIC(12,2) DEFAULT 0,
        bonificaciones NUMERIC(12,2) DEFAULT 0,
        decimo_tercero NUMERIC(12,2) DEFAULT 0,
        decimo_cuarto NUMERIC(12,2) DEFAULT 0,
        fondo_reserva NUMERIC(12,2) DEFAULT 0,
        total_ingresos NUMERIC(12,2) DEFAULT 0,
        iess_personal NUMERIC(12,2) DEFAULT 0,
        retencion NUMERIC(12,2) DEFAULT 0,
        anticipos NUMERIC(12,2) DEFAULT 0,
        otros_egresos NUMERIC(12,2) DEFAULT 0,
        total_egresos NUMERIC(12,2) DEFAULT 0,
        total_recibir NUMERIC(12,2) DEFAULT 0,
        aportes_patronales NUMERIC(12,2) DEFAULT 0,
        valor_ccc NUMERIC(12,2) DEFAULT 0,
        vacaciones NUMERIC(12,2) DEFAULT 0,
        prov_decimo_tercero NUMERIC(12,2) DEFAULT 0,
        prov_decimo_cuarto NUMERIC(12,2) DEFAULT 0,
        prov_fondo_reserva NUMERIC(12,2) DEFAULT 0,
        costo_empresa NUMERIC(12,2) DEFAULT 0,
        created_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(mes_key, cedula)
      );
      CREATE TABLE IF NOT EXISTS nomina_extras (
        id SERIAL PRIMARY KEY,
        mes_key VARCHAR(7) NOT NULL,
        cedula VARCHAR(20),
        empleado VARCHAR(300),
        concepto VARCHAR(120) NOT NULL,
        valor NUMERIC(12,2) DEFAULT 0,
        created_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(mes_key, cedula, concepto)
      );
      CREATE TABLE IF NOT EXISTS nomina_meses (
        mes_key VARCHAR(7) PRIMARY KEY,
        archivo VARCHAR(300),
        subido_por VARCHAR(255),
        subido_at TIMESTAMP DEFAULT NOW(),
        empleados INTEGER DEFAULT 0,
        costo_total NUMERIC(14,2) DEFAULT 0
      );
      CREATE TABLE IF NOT EXISTS visitas_excepciones (
        id SERIAL PRIMARY KEY,
        asesora VARCHAR(255) NOT NULL,
        semana DATE NOT NULL,
        motivo VARCHAR(100) DEFAULT 'Vacaciones',
        creado_por VARCHAR(255),
        created_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(asesora, semana)
      );
      -- Si la tabla se creó en una versión anterior sin el UNIQUE, el "ON CONFLICT" del
      -- guardado falla y la justificación no se graba. Se repara aquí, sin perder datos.
      DELETE FROM visitas_excepciones a USING visitas_excepciones b
        WHERE a.id > b.id AND a.asesora = b.asesora AND a.semana = b.semana;
      CREATE UNIQUE INDEX IF NOT EXISTS idx_visitas_exc_uni ON visitas_excepciones(asesora, semana);
      CREATE TABLE IF NOT EXISTS seguimiento_contactos (
        id SERIAL PRIMARY KEY,
        cliente_key VARCHAR(300) NOT NULL UNIQUE,
        cliente_nombre VARCHAR(500),
        asesora VARCHAR(255),
        contactado_at TIMESTAMPTZ DEFAULT NOW()
      );
      ALTER TABLE seguimiento_contactos ADD COLUMN IF NOT EXISTS comentario TEXT DEFAULT '';
      CREATE TABLE IF NOT EXISTS articulos (
        id SERIAL PRIMARY KEY,
        nombre VARCHAR(300) NOT NULL,
        categoria VARCHAR(100) DEFAULT '',
        activo BOOLEAN DEFAULT true,
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS articulos_movimientos (
        id SERIAL PRIMARY KEY,
        articulo_id INTEGER NOT NULL,
        tipo VARCHAR(20) NOT NULL,
        cantidad NUMERIC(12,2) NOT NULL,
        nota VARCHAR(500) DEFAULT '',
        usuario VARCHAR(255) DEFAULT '',
        fecha TIMESTAMPTZ DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS googlemaps_historial (
        id SERIAL PRIMARY KEY,
        tarifa_id INTEGER NOT NULL,
        valor NUMERIC(10,2) DEFAULT 0,
        fecha TIMESTAMPTZ DEFAULT NOW()
      );
      INSERT INTO googlemaps_historial(tarifa_id, valor)
      SELECT v.id, v.googlemaps FROM viaticos_tarifas v
      WHERE v.googlemaps > 0 AND NOT EXISTS (SELECT 1 FROM googlemaps_historial h WHERE h.tarifa_id = v.id);
      CREATE TABLE IF NOT EXISTS testers_asesoras (
        id SERIAL PRIMARY KEY,
        producto_id VARCHAR(30) NOT NULL,
        codigo VARCHAR(100),
        nombre VARCHAR(500),
        marca VARCHAR(100),
        asesora VARCHAR(255) NOT NULL,
        entregado_at DATE NOT NULL DEFAULT CURRENT_DATE,
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_testers_ase_prod ON testers_asesoras(producto_id, asesora);
      CREATE TABLE IF NOT EXISTS lotes (
        id SERIAL PRIMARY KEY,
        producto_id VARCHAR(30) NOT NULL,
        codigo VARCHAR(100),
        nombre VARCHAR(500),
        marca VARCHAR(100),
        lote VARCHAR(100) NOT NULL,
        fecha_caducidad DATE NOT NULL,
        cantidad NUMERIC(13,2) NOT NULL,
        created_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_lotes_producto ON lotes(producto_id);
      -- Fecha desde la que vale la cantidad registrada del lote: las ventas posteriores a
      -- esta fecha se descuentan del lote. Se reinicia cuando alguien corrige la cantidad.
      ALTER TABLE lotes ADD COLUMN IF NOT EXISTS cantidad_desde TIMESTAMP;
      UPDATE lotes SET cantidad_desde = created_at WHERE cantidad_desde IS NULL;
      CREATE TABLE IF NOT EXISTS stock_minimos (
        producto_id VARCHAR(30) PRIMARY KEY,
        minimo NUMERIC(13,2) DEFAULT 0,
        actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS clientes_reasignados (
        id SERIAL PRIMARY KEY,
        cliente_ruc VARCHAR(50) NOT NULL,
        cliente_nombre VARCHAR(500),
        vendedora_destino VARCHAR(255) NOT NULL,
        created_at TIMESTAMP DEFAULT NOW(),
        UNIQUE(cliente_ruc)
      );
      CREATE TABLE IF NOT EXISTS app_config (
        clave VARCHAR(50) PRIMARY KEY,
        valor TEXT
      );
      ALTER TABLE personas ALTER COLUMN ruc TYPE VARCHAR(50);
      ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS debe_cambiar_clave BOOLEAN DEFAULT false;
      -- Cómo está grabada esta persona como vendedora en Contifico, cuando no coincide
      -- con su nombre de Credenciales. Pasa seguido: Contifico usa el nombre legal
      -- completo ("Alexandra Jeaneneth Espinoza Gallardo") y en la empresa se la conoce
      -- por otro ("Jeanneth Espinoza"). Sin este dato sus ventas salían en cero.
      ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS nombre_contifico VARCHAR(255);
      -- Clientas de Mercately (copia sincronizada; la fuente es Mercately)
      CREATE TABLE IF NOT EXISTS mercately_clientes (
        id VARCHAR(40) PRIMARY KEY,
        nombre VARCHAR(300), telefono VARCHAR(40), tel_norm VARCHAR(20),
        email VARCHAR(200), id_number VARCHAR(30),
        ciudad VARCHAR(120), estado VARCHAR(120), direccion TEXT,
        provincia VARCHAR(60), prov_fuente VARCHAR(20),
        etiquetas JSONB, agent_id VARCHAR(20),
        creado_mcy TIMESTAMP, ultima_interaccion TIMESTAMP,
        sincronizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_mcy_agente ON mercately_clientes(agent_id);
      CREATE INDEX IF NOT EXISTS idx_mcy_prov ON mercately_clientes(provincia);
      CREATE INDEX IF NOT EXISTS idx_mcy_tel ON mercately_clientes(tel_norm);
      -- Fichas de clientas de Contifico, leídas por API (la asignación actualizada vive
      -- ahí: la categoría "Ase. …" de cada ficha). Una ficha puede tener varios teléfonos.
      CREATE TABLE IF NOT EXISTS contifico_personas (
        id VARCHAR(40) PRIMARY KEY, ident VARCHAR(20), nombre VARCHAR(300),
        telefonos VARCHAR(300), categoria VARCHAR(120), sincronizado_at TIMESTAMP DEFAULT NOW()
      );
      ALTER TABLE contifico_personas ADD COLUMN IF NOT EXISTS direccion TEXT;
      CREATE TABLE IF NOT EXISTS contifico_tel (
        tel_norm VARCHAR(20) NOT NULL, persona_id VARCHAR(40) NOT NULL,
        PRIMARY KEY (tel_norm, persona_id)
      );
      CREATE INDEX IF NOT EXISTS idx_ctel ON contifico_tel(tel_norm);
      CREATE OR REPLACE FUNCTION unaccent_simple(t text) RETURNS text AS $f$
        SELECT translate(COALESCE(t,''), 'áéíóúÁÉÍÓÚñÑüÜ', 'aeiouAEIOUnNuU') $f$ LANGUAGE sql IMMUTABLE;
      -- Código de categoría comparable: "Ase. DanielaV" = "ASE.DANIELAV" = "ase danielav"
      CREATE OR REPLACE FUNCTION cat_key(t text) RETURNS text AS $f$
        SELECT regexp_replace(UPPER(unaccent_simple(t)), '[^A-Z0-9]', '', 'g') $f$ LANGUAGE sql IMMUTABLE;
      -- Catálogo único Provincia → Ciudad → Sector (sector '' = la fila de la ciudad)
      CREATE TABLE IF NOT EXISTS geo_lugares (
        id SERIAL PRIMARY KEY, provincia VARCHAR(60) NOT NULL, ciudad VARCHAR(120) NOT NULL,
        sector VARCHAR(160) NOT NULL DEFAULT '', creado_por VARCHAR(120), creado_at TIMESTAMP DEFAULT NOW(),
        UNIQUE (provincia, ciudad, sector)
      );
      -- Ciudad y sector de cada clienta de Mercately (solo en la app, no se manda a Mercately)
      CREATE TABLE IF NOT EXISTS mcy_etiquetas (
        cliente_id VARCHAR(40) PRIMARY KEY, provincia VARCHAR(60), ciudad VARCHAR(120), sector VARCHAR(160),
        actualizado_por VARCHAR(120), actualizado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE INDEX IF NOT EXISTS idx_mcyet_ciudad ON mcy_etiquetas(ciudad);
      -- Centro y tamaño aproximado de cada sector (Google), para pintarlo en el mapa
      ALTER TABLE geo_lugares ADD COLUMN IF NOT EXISTS lat DOUBLE PRECISION;
      ALTER TABLE geo_lugares ADD COLUMN IF NOT EXISTS lng DOUBLE PRECISION;
      ALTER TABLE geo_lugares ADD COLUMN IF NOT EXISTS radio_m INTEGER;
      ALTER TABLE geo_lugares ADD COLUMN IF NOT EXISTS geo_estado VARCHAR(20);
      -- Zona de la ciudad en la que está cada sector (Norte … Sur), para repartir sectores
      ALTER TABLE geo_lugares ADD COLUMN IF NOT EXISTS zona VARCHAR(20);
      ALTER TABLE geo_lugares ADD COLUMN IF NOT EXISTS zona_auto BOOLEAN DEFAULT false;
      -- Pines importados de las listas de Google Maps (Takeout) y su clienta
      CREATE TABLE IF NOT EXISTS mapa_pines (
        id SERIAL PRIMARY KEY, lista VARCHAR(120), provincia VARCHAR(60), marca VARCHAR(40),
        titulo VARCHAR(300), nota TEXT, url TEXT, clave VARCHAR(400) UNIQUE,
        lat DOUBLE PRECISION, lng DOUBLE PRECISION, geo_estado VARCHAR(20), geo_nombre VARCHAR(300), geo_direccion VARCHAR(400),
        cliente_id VARCHAR(60), cliente_nombre VARCHAR(300), match_tipo VARCHAR(20), match_score REAL, candidatos TEXT,
        creado_at TIMESTAMP DEFAULT NOW(), actualizado_at TIMESTAMP DEFAULT NOW()
      );
      ALTER TABLE mapa_pines ADD COLUMN IF NOT EXISTS creado_por VARCHAR(255);
      -- Rutas: el plan de un día queda fijo (para que no cambie al marcar visitas) y las
      -- visitas marcadas en cada parada
      CREATE TABLE IF NOT EXISTS ruta_planes (
        asesora VARCHAR(255) NOT NULL, fecha DATE NOT NULL, datos TEXT, creado_at TIMESTAMP DEFAULT NOW(),
        PRIMARY KEY (asesora, fecha)
      );
      CREATE TABLE IF NOT EXISTS ruta_visitas (
        id SERIAL PRIMARY KEY, asesora VARCHAR(255), fecha DATE, pin_id INTEGER, cliente_id VARCHAR(60), titulo VARCHAR(300),
        sector VARCHAR(160), ciudad VARCHAR(120), visitado_at TIMESTAMP DEFAULT NOW(), lat DOUBLE PRECISION, lng DOUBLE PRECISION,
        UNIQUE (asesora, fecha, pin_id)
      );
      ALTER TABLE ruta_visitas ADD COLUMN IF NOT EXISTS dist_m INTEGER;
      ALTER TABLE ruta_visitas ADD COLUMN IF NOT EXISTS precision_m INTEGER;
      -- Vacaciones del personal: quién es, desde cuándo trabaja y qué días se ha tomado
      CREATE TABLE IF NOT EXISTS vac_personal (
        id SERIAL PRIMARY KEY, nombre VARCHAR(200) NOT NULL, cargo VARCHAR(200), grupo VARCHAR(60),
        fecha_ingreso DATE NOT NULL, tomados_previos NUMERIC(8,2) DEFAULT 0, nota TEXT,
        activo BOOLEAN DEFAULT true, creado_at TIMESTAMP DEFAULT NOW()
      );
      CREATE TABLE IF NOT EXISTS vac_registros (
        id SERIAL PRIMARY KEY, personal_id INTEGER NOT NULL, desde DATE NOT NULL, hasta DATE NOT NULL,
        dias NUMERIC(8,2) NOT NULL, nota TEXT, creado_por VARCHAR(200), creado_at TIMESTAMP DEFAULT NOW()
      );
      -- Última ubicación de cada asesora mientras tiene la app abierta (ubicación en vivo)
      CREATE TABLE IF NOT EXISTS ubicacion_asesoras (
        usuario_id INTEGER PRIMARY KEY, nombre VARCHAR(255), lat DOUBLE PRECISION, lng DOUBLE PRECISION,
        precision_m INTEGER, at TIMESTAMP DEFAULT NOW()
      );
      -- Clientas creadas en Mercately desde la app (registro de quién y cuándo)
      CREATE TABLE IF NOT EXISTS mercately_creados (
        id SERIAL PRIMARY KEY, cliente_id VARCHAR(40), nombre VARCHAR(300), telefono VARCHAR(40),
        asesora VARCHAR(255), agent_id VARCHAR(20), creado_por VARCHAR(255), creado_at TIMESTAMP DEFAULT NOW()
      );
      -- Ciudades y sectores que atiende cada asesora (sector '' = la ciudad entera, gira)
      CREATE TABLE IF NOT EXISTS asesor_lugares (
        id SERIAL PRIMARY KEY, asesora VARCHAR(255) NOT NULL, provincia VARCHAR(60) NOT NULL,
        ciudad VARCHAR(120) NOT NULL, sector VARCHAR(160) NOT NULL DEFAULT '',
        UNIQUE (asesora, provincia, ciudad, sector)
      );
      ALTER TABLE planificacion ADD COLUMN IF NOT EXISTS ciudad VARCHAR(120);
    `);
    const usuarios = [
      { nombre: 'Fernando Espíndola', usuario: 'Fernando', password: '1234', rol: 'admin', modulos: 'ventas,visitas,kpis,inventario,config' },
      { nombre: 'Giovanna Portilla', usuario: 'Giovanna', password: '1234', rol: 'jefa_ventas', modulos: 'ventas,visitas,kpis,inventario,editar_visitas' },
      { nombre: 'Daniela Villegas Chamorro', usuario: 'Daniela', password: '1234', rol: 'asesora', modulos: 'ventas,visitas,kpis,inventario' },
      { nombre: 'Liseth Gavilanes', usuario: 'Liseth', password: '1234', rol: 'asesora', modulos: 'ventas,visitas,kpis,inventario' },
      { nombre: 'Karen Rebeca Mora', usuario: 'Karen', password: '1234', rol: 'asesora', modulos: 'ventas,visitas,kpis,inventario' },
      { nombre: 'María Caridad Zea', usuario: 'Maria', password: '1234', rol: 'asesora', modulos: 'ventas,visitas,kpis,inventario' },
      { nombre: 'Nicole Yanira Leon', usuario: 'Nicole', password: '1234', rol: 'asesora', modulos: 'ventas,visitas,kpis,inventario' },
    ];
    for (const u of usuarios) {
      await pool.query(
        'INSERT INTO usuarios(nombre,usuario,password,rol,modulos) VALUES($1,$2,$3,$4,$5) ON CONFLICT(usuario) DO NOTHING',
        [u.nombre, u.usuario, u.password, u.rol, u.modulos]
      );
    }
    console.log('DB inicializada');
  } catch(e) { console.error('Error DB:', e.message); }
}
initDB().then(() => sembrarGeo()).then(() => sembrarAsesorLugares()).then(() => sembrarGirasV2()).then(() => limpiarPlanificacionDuplicada()).then(() => sembrarVacaciones()).then(() => etiquetasDesdePlanificacionInicial()).then(() => cargarDataDesdeDB()).then(() => cargarInventarioDesdeDB()).then(() => cargarProvinciasOverrideDesdeDB()).then(() => cargarSkuPorMarcaDesdeDB()).then(() => cargarMercatelyMetasDesdeDB()).then(() => cargarContificoClientesMetasDesdeDB()).catch(e => console.error('Error init:', e.message));
programarRegeneracionDiaria();

// Primera carga del catálogo de lugares: capitales y ciudades principales de cada
// provincia + los sectores que ya estaban en Visitas (Quito y Guayaquil). Corre una sola
// vez; después el catálogo se edita desde la app (lo borrado no vuelve).
async function sembrarGeo(){
  try {
    if (await getConfigApp('geo_semilla_v1', null)) return;
    const ciudades = {
      'AZUAY':['Cuenca'], 'BOLÍVAR':['Guaranda'], 'CAÑAR':['Azogues'], 'CARCHI':['Tulcán'],
      'CHIMBORAZO':['Riobamba'], 'COTOPAXI':['Latacunga'], 'EL ORO':['Machala'], 'ESMERALDAS':['Esmeraldas'],
      'GALÁPAGOS':['Puerto Ayora','Puerto Baquerizo Moreno'], 'GUAYAS':['Guayaquil','Samborondón','Durán','Milagro'],
      'IMBABURA':['Ibarra','Otavalo'], 'LOJA':['Loja'], 'LOS RÍOS':['Babahoyo','Quevedo'],
      'MANABÍ':['Portoviejo','Manta'], 'MORONA SANTIAGO':['Macas'], 'NAPO':['Tena'], 'ORELLANA':['Coca'],
      'PASTAZA':['Puyo'], 'PICHINCHA':['Quito','Sangolquí'], 'SANTA ELENA':['Santa Elena','Salinas','La Libertad'],
      'SANTO DOMINGO':['Santo Domingo'], 'SUCUMBÍOS':['Nueva Loja'], 'TUNGURAHUA':['Ambato'], 'ZAMORA CHINCHIPE':['Zamora'],
    };
    const sectores = {
      'PICHINCHA|Quito': ['Cotocollao','Carcelen','Ponceano','Comité del Pueblo','El Inca','Jipijapa','Concepción','Iñaquito','La Carolina','El Bosque','Puembo','Tumbaco','La Pradera','Zámbiza','Nayón','Cumbayá','Valle de los Chillos',
        'San Roque','La Mena Baja','Arrayanes','Inchalillo','Santa Anita','La Magdalena Alta','Lloa','Amaguaña','Conocoto','Alangasí','Pintag','El Quinche','Checa',
        'Guamaní','La Ecuatoriana','La Ferroviaria','Santa Bárbara','La Libertad','Quitumbe','Chimbacalle','La Magdalena','San Bartolo','Solanda','La Argelia','La Mena','Turubamba','Chillogallo',
        'Mariscal Sucre','La Floresta','La Gasca','San Juan','Belisario Quevedo','Itchimbía','Centro Histórico','San Marcos'],
      'GUAYAS|Guayaquil': ['Urdesa Central','Floresta','Mucho Lote 1','Centenario','Kennedy Nueva','La Saiba','Los Ceibos','Guasmo Norte','La Garzota 1 y 2','Urdenor 2','Samanes Impares','Los Vergeles','La Pradera Impares','Martha de Roldós','Los Tulipanes','Ciudad Celeste','Vía a Daule','Juan Montalvo','Petrillo','Bellavista','Malecón 2000','Sauces 1,3,5,7,9','Mapasingue Este'],
    };
    // Sectores que se agregaron a mano en Visitas
    try {
      const z = await pool.query('SELECT zona, sector FROM asesor_zonas');
      z.rows.forEach(r => {
        const zn = String(r.zona||'').toUpperCase();
        const k = /GUAYAQUIL/.test(zn) ? 'GUAYAS|Guayaquil' : (/QUITO|^ZONA\b/.test(zn) ? 'PICHINCHA|Quito' : null);
        if (k && r.sector) sectores[k].push(String(r.sector).trim());
      });
    } catch(e) {}
    const ins = (p, c, sct) => pool.query('INSERT INTO geo_lugares (provincia, ciudad, sector, creado_por) VALUES ($1,$2,$3,$4) ON CONFLICT DO NOTHING', [p, c, sct, 'inicial']);
    for (const [p, l] of Object.entries(ciudades)) for (const c of l) await ins(p, c, '');
    for (const [k, l] of Object.entries(sectores)) { const [p, c] = k.split('|'); for (const sc of l) if (sc) await ins(p, c, sc); }
    await setConfigApp('geo_semilla_v1', new Date().toISOString());
    console.log('✓ Catálogo de lugares sembrado');
  } catch(e) { console.error('sembrarGeo:', e.message); }
}

// Primera carga de "Ciudades y sectores" por asesora, desde lo que había en Visitas
// (zonas/sectores + provincias). Corre una sola vez. Sectores → su ciudad (Quito o
// Guayaquil); provincias/ciudades sueltas → esa ciudad como gira (sector '').
async function sembrarAsesorLugares(){
  try {
    if (await getConfigApp('asesor_lugares_semilla_v1', null)) return;
    const nz = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/\s+/g,' ').trim();
    const usuarios = (await pool.query('SELECT nombre FROM usuarios')).rows.map(r => r.nombre);
    // Nombre viejo → usuaria actual (mismo primer nombre y algún apellido en común)
    const actual = n => {
      if (usuarios.includes(n)) return n;
      const N = nz(n).split(' ');
      const c = usuarios.filter(u => { const U = nz(u).split(/[^A-Z]+/).filter(Boolean); return U[0] === N[0] && N.slice(1).some(w => w.length > 2 && U.includes(w)); });
      return c.length === 1 ? c[0] : n;
    };
    const QUITO = ['Cotocollao','Carcelen','Ponceano','Comité del Pueblo','El Inca','Jipijapa','Concepción','Iñaquito','La Carolina','El Bosque','Puembo','Tumbaco','La Pradera','Zámbiza','Nayón','Cumbayá','Valle de los Chillos'];
    const LISETH = ['San Roque','La Mena Baja','Arrayanes','Inchalillo','Santa Anita','La Magdalena Alta','Lloa','Amaguaña','Conocoto','Alangasí','Pintag','El Quinche','Checa',
      'Guamaní','La Ecuatoriana','La Ferroviaria','Santa Bárbara','La Libertad','Quitumbe','Chimbacalle','La Magdalena','San Bartolo','Solanda','La Argelia','La Mena','Turubamba','Chillogallo',
      'Mariscal Sucre','La Floresta','La Gasca','San Juan','Belisario Quevedo','Itchimbía','Centro Histórico','San Marcos'];
    const GYE = ['Urdesa Central','Floresta','Mucho Lote 1','Centenario','Kennedy Nueva','La Saiba','Los Ceibos','Guasmo Norte','Samborondón','La Garzota 1 y 2','Urdenor 2','Samanes Impares','Los Vergeles','La Pradera Impares','Martha de Roldós','Los Tulipanes','Ciudad Celeste','Vía a Daule','Juan Montalvo','Petrillo','Bellavista','Malecón 2000','Sauces 1,3,5,7,9','Mapasingue Este'];
    // asesora → { zonas: {zona: [sectores]}, provs: [] }
    const A = {};
    const add = (ase, zona, sec) => { const a = actual(ase); A[a] = A[a] || { zonas:{}, provs:[] }; if (sec) (A[a].zonas[zona] = A[a].zonas[zona] || []).push(sec); };
    QUITO.forEach(x => add('Daniela Villegas Chamorro', 'Sectores Quito', x));
    LISETH.forEach(x => add('Liseth Gavilanes', 'Zona Quito', x));
    GYE.forEach(x => add('Nicole Yanira Leon Marquez', 'Sectores Guayaquil', x));
    const provHard = { 'Daniela Villegas Chamorro':['Tungurahua','Cotopaxi','Chimborazo','Manabí','Pichincha'],
      'Liseth Gavilanes':['Manta','Santo Domingo','Imbabura','Tulcán','Pichincha'], 'Nicole Yanira Leon Marquez':['Santa Elena','Azuay','El Oro','Machala','Guayas'] };
    Object.entries(provHard).forEach(([a, l]) => { add(a); A[actual(a)].provs.push(...l); });
    try { (await pool.query('SELECT asesora, zona, sector FROM asesor_zonas')).rows.forEach(r => add(r.asesora, r.zona || 'Zona', String(r.sector||'').trim())); } catch(e) {}
    try { (await pool.query('SELECT asesora, provincia FROM asesor_provincias')).rows.forEach(r => { add(r.asesora); A[actual(r.asesora)].provs.push(r.provincia); }); } catch(e) {}

    const geo = (await pool.query(`SELECT provincia, ciudad FROM geo_lugares WHERE sector = ''`)).rows;
    const capital = {}; geo.forEach(g => { if (!capital[g.provincia]) capital[g.provincia] = g.ciudad; });
    capital['PICHINCHA'] = 'Quito'; capital['GUAYAS'] = 'Guayaquil'; capital['MANABÍ'] = 'Portoviejo';
    const GYE_RX = /URDE|SAUCE|KENNEDY|ALBORADA|GARZOTA|SAMANES|CEIBOS|GUASMO|SAMBORON|ORQUIDEA|ROSALES|MAPASINGUE|IMPARES|PARES|VERGELES|TULIPANES|CELESTE|DAULE|BELLAVISTA|MALECON|CENTENARIO|SAIBA|MUCHO LOTE|PETRILLO|MONTALVO|ROLDOS|SALADO|PUERTO AZUL|CEIBOS|ACUARELA|ESTEROS|FORTIN|PROSPERINA|DURAN/;
    // Ciudad o provincia escrita a mano → { provincia, ciudad }
    const resolver = txt => {
      const t = nz(txt); if (!t) return null;
      const c = geo.find(g => nz(g.ciudad) === t); if (c) return c;
      const p = PROVINCIAS_NOMBRE.find(x => nz(x) === t || t.includes(nz(x)) || nz(x).includes(t));
      return p && capital[p] ? { provincia: p, ciudad: capital[p] } : null;
    };
    const ins = async (a, p, c, sct) => {
      await pool.query(`INSERT INTO asesor_lugares (asesora, provincia, ciudad, sector) VALUES ($1,$2,$3,$4) ON CONFLICT DO NOTHING`, [a, p, c, sct]);
      await pool.query(`INSERT INTO geo_lugares (provincia, ciudad, sector, creado_por) VALUES ($1,$2,'','inicial') ON CONFLICT DO NOTHING`, [p, c]);
      if (sct) await pool.query(`INSERT INTO geo_lugares (provincia, ciudad, sector, creado_por) VALUES ($1,$2,$3,'inicial') ON CONFLICT DO NOTHING`, [p, c, sct]);
    };
    for (const [a, info] of Object.entries(A)) {
      const casas = new Set();
      for (const [zona, secs] of Object.entries(info.zonas)) {
        const zn = nz(zona);
        let esGye = /GUAYAQUIL/.test(zn) ? true : (/QUITO/.test(zn) ? false : null);
        if (esGye === null) {
          const votos = secs.filter(x => GYE_RX.test(nz(x))).length;
          esGye = votos * 2 > secs.length || (votos > 0 && info.provs.some(p => nz(p) === 'GUAYAS') && !info.provs.some(p => nz(p) === 'PICHINCHA'));
        }
        const [p, c] = esGye ? ['GUAYAS','Guayaquil'] : ['PICHINCHA','Quito'];
        casas.add(c);
        for (const sct of new Set(secs)) {
          await ins(a, p, c, sct);
          // Si la primera carga del catálogo lo había puesto en la otra ciudad, se corrige
          if (esGye) await pool.query(`DELETE FROM geo_lugares WHERE provincia='PICHINCHA' AND ciudad='Quito' AND sector=$1 AND creado_por='inicial'`, [sct]);
        }
      }
      for (const pv of new Set(info.provs)) {
        const r = resolver(pv); if (!r || casas.has(r.ciudad)) continue;
        await ins(a, r.provincia, r.ciudad, '');
      }
    }
    await setConfigApp('asesor_lugares_semilla_v1', new Date().toISOString());
    console.log('✓ Ciudades y sectores por asesora sembrados');
  } catch(e) { console.error('sembrarAsesorLugares:', e.message); }
}

// Las giras del panel viejo "Asignación de provincias" que eran cantones (Bucay,
// Naranjal, La Troncal…) no entraron en la primera carga: se pasan ahora como ciudades
// de gira, en su provincia. Una sola vez.
const CANTON_PROV = { BUCAY:'GUAYAS', NARANJAL:'GUAYAS', DAULE:'GUAYAS', MILAGRO:'GUAYAS', 'EL TRIUNFO':'GUAYAS', PLAYAS:'GUAYAS',
  YAGUACHI:'GUAYAS', 'EL EMPALME':'GUAYAS', DURAN:'GUAYAS', SAMBORONDON:'GUAYAS', 'LA TRONCAL':'CAÑAR', VENTANAS:'LOS RÍOS', VINCES:'LOS RÍOS',
  QUEVEDO:'LOS RÍOS', BABAHOYO:'LOS RÍOS', CHONE:'MANABÍ', BAHIA:'MANABÍ', 'BAHIA DE CARAQUEZ':'MANABÍ', MANTA:'MANABÍ', JIPIJAPA:'MANABÍ',
  PASAJE:'EL ORO', 'SANTA ROSA':'EL ORO', HUAQUILLAS:'EL ORO', MACHALA:'EL ORO', 'LA MANA':'COTOPAXI', SALCEDO:'COTOPAXI', BANOS:'TUNGURAHUA',
  OTAVALO:'IMBABURA', CAYAMBE:'PICHINCHA', TULCAN:'CARCHI', SALINAS:'SANTA ELENA', 'LA LIBERTAD':'SANTA ELENA' };
// Personal inicial de vacaciones (Excel VACACIONES de nómina, diciembre 2026).
// "tomados_previos" son los días que ya se habían tomado antes de llevar el registro en la app.
async function sembrarVacaciones(){
  try {
    const c = await pool.query('SELECT COUNT(*)::int n FROM vac_personal');
    if (c.rows[0].n > 0) return;
    const P = [
      ['Alexandra Espinoza','Asesor Comercial','Ventas','2026-10-01',0,null],
      ['Ana Katherine Andrango Barragán','Marketing','Administrativo','2025-06-01',10,null],
      ['Daniela Villegas','Asesor Comercial','Ventas','2025-07-14',15,null],
      ['Fernanda Gándara','Asesor Comercial','Ventas','2026-09-07',0,null],
      ['Fernando Espíndola','Gerente Comercial','Ventas','2025-01-01',0,null],
      ['Giovanna Portilla','Asesor Comercial','Ventas','2024-06-01',29,null],
      ['Karen Mora','Asesor Comercial','Ventas','2026-05-01',0,null],
      ['María Fernanda Carrillo Taipe','Asistente Administrativa Operativa','Administrativo','2026-07-01',0,null],
      ['María José Añazco','Asistente Administrativa','Administrativo','2024-06-01',18,'Licencia de maternidad']
    ];
    for (const x of P) await pool.query('INSERT INTO vac_personal (nombre,cargo,grupo,fecha_ingreso,tomados_previos,nota) VALUES ($1,$2,$3,$4,$5,$6)', x);
    console.log('Vacaciones: personal inicial cargado');
  } catch(e) { console.log('Sembrar vacaciones:', e.message); }
}

// Filas de planificación repetidas por guardados simultáneos: copias idénticas en todo
// (día, ciudad, sector, clienta, observaciones, marcas). Se deja solo la primera.
async function limpiarPlanificacionDuplicada(){
  try {
    const r = await pool.query(`
      DELETE FROM planificacion p USING planificacion q
      WHERE q.asesora = p.asesora AND q.semana = p.semana AND q.id < p.id
        AND COALESCE(q.dia,'') = COALESCE(p.dia,'') AND COALESCE(q.ciudad,'') = COALESCE(p.ciudad,'')
        AND COALESCE(q.sector,'') = COALESCE(p.sector,'') AND COALESCE(q.cliente,'') = COALESCE(p.cliente,'')
        AND COALESCE(q.observaciones,'') = COALESCE(p.observaciones,'') AND COALESCE(q.coordinado,false) = COALESCE(p.coordinado,false)
        AND COALESCE(q.visitado_at::text,'') = COALESCE(p.visitado_at::text,'')
        AND COALESCE(q.primera_compra_at::text,'') = COALESCE(p.primera_compra_at::text,'')
        AND COALESCE(q.recompra_at::text,'') = COALESCE(p.recompra_at::text,'')`);
    if (r.rowCount) console.log('Planificación: ' + r.rowCount + ' filas duplicadas eliminadas');
  } catch(e) { console.log('Limpieza planificación:', e.message); }
}

async function sembrarGirasV2(){
  try {
    if (await getConfigApp('asesor_lugares_giras_v2', null)) return;
    const nz = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/\s+/g,' ').trim();
    const titulo = x => String(x||'').toLowerCase().replace(/(^|\s)(\S)/g, (m, a, l) => a + l.toUpperCase());
    const geo = (await pool.query(`SELECT provincia, ciudad FROM geo_lugares WHERE sector = ''`)).rows;
    const capital = {}; geo.forEach(g => { if (!capital[g.provincia]) capital[g.provincia] = g.ciudad; });
    capital['PICHINCHA'] = 'Quito'; capital['GUAYAS'] = 'Guayaquil'; capital['MANABÍ'] = 'Portoviejo';
    const lug = (await pool.query(`SELECT asesora, provincia, ciudad FROM asesor_lugares`)).rows;
    const tiene = (a, c) => lug.some(l => l.asesora === a && nz(l.ciudad) === nz(c));
    const tieneProv = (a, p) => lug.some(l => l.asesora === a && l.provincia === p);
    const rows = (await pool.query(`SELECT asesora, provincia FROM asesor_provincias`)).rows;
    let n = 0;
    for (const r of rows) {
      const t = nz(r.provincia); if (!t) continue;
      let prov = null, ciudad = null;
      const c = geo.find(g => nz(g.ciudad) === t);
      if (c) { prov = c.provincia; ciudad = c.ciudad; }
      else {
        const p = PROVINCIAS_NOMBRE.find(x => nz(x) === t);
        if (p) { if (tieneProv(r.asesora, p)) continue; prov = p; ciudad = capital[p]; }   // provincia ya cubierta por alguna ciudad
        else {
          const pc = Object.entries(CANTON_PROV).find(([k]) => nz(k) === t);
          prov = pc ? pc[1] : (provinciaDesdeDir(t) || null);
          ciudad = titulo(r.provincia.trim());
        }
      }
      if (!prov || !ciudad || tiene(r.asesora, ciudad)) continue;
      await pool.query(`INSERT INTO geo_lugares (provincia, ciudad, sector, creado_por) VALUES ($1,$2,'','inicial') ON CONFLICT DO NOTHING`, [prov, ciudad]);
      await pool.query(`INSERT INTO asesor_lugares (asesora, provincia, ciudad, sector) VALUES ($1,$2,$3,'') ON CONFLICT DO NOTHING`, [r.asesora, prov, ciudad]);
      lug.push({ asesora: r.asesora, provincia: prov, ciudad }); n++;
    }
    await setConfigApp('asesor_lugares_giras_v2', new Date().toISOString());
    console.log('✓ Giras del panel viejo pasadas a ciudades: ' + n);
  } catch(e) { console.error('sembrarGirasV2:', e.message); }
}

// Ciudad/sector de la planificación → etiqueta de la clienta en la Base de Datos.
// La clienta se busca por nombre en Mercately o, si el nombre es el de Contifico, por el
// teléfono de su ficha. Si la fila trae sector, manda; si trae solo ciudad y la clienta ya
// tenía esa ciudad con sector, no se le borra el sector.
async function etiquetarDesdePlanificacion(filas, quien){
  const conLugar = (filas || []).filter(f => f && String(f.cliente||'').trim() && String(f.ciudad||'').trim());
  if (!conLugar.length) return 0;
  let n = 0;
  for (const f of conLugar) {
    const nombre = String(f.cliente).trim(), ciudad = String(f.ciudad).trim(), sector = String(f.sector||'').trim();
    const g = await pool.query(`SELECT provincia, ciudad FROM geo_lugares WHERE sector = '' AND UPPER(unaccent_simple(ciudad)) = UPPER(unaccent_simple($1)) LIMIT 1`, [ciudad]);
    if (!g.rows.length) continue;
    const { provincia } = g.rows[0], ciu = g.rows[0].ciudad;
    let sec = null;
    if (sector) {
      const gs = await pool.query(`SELECT sector FROM geo_lugares WHERE provincia=$1 AND ciudad=$2 AND UPPER(unaccent_simple(sector)) = UPPER(unaccent_simple($3)) LIMIT 1`, [provincia, ciu, sector]);
      sec = gs.rows.length ? gs.rows[0].sector : null;
    }
    const ids = (await pool.query(`
      SELECT id FROM mercately_clientes WHERE UPPER(TRIM(nombre)) = UPPER($1)
      UNION
      SELECT mc.id FROM contifico_personas p JOIN contifico_tel t ON t.persona_id = p.id JOIN mercately_clientes mc ON mc.tel_norm = t.tel_norm
       WHERE UPPER(TRIM(p.nombre)) = UPPER($1)`, [nombre])).rows.map(r => r.id);
    for (const id of ids.slice(0, 3)) {
      await pool.query(`INSERT INTO mcy_etiquetas (cliente_id, provincia, ciudad, sector, actualizado_por, actualizado_at)
        VALUES ($1,$2,$3,$4,$5,NOW())
        ON CONFLICT (cliente_id) DO UPDATE SET provincia=$2, ciudad=$3,
          sector = CASE WHEN $4::text IS NOT NULL THEN $4::text WHEN mcy_etiquetas.ciudad = $3 THEN mcy_etiquetas.sector ELSE NULL END,
          actualizado_por=$5, actualizado_at=NOW()`, [id, provincia, ciu, sec, quien || '']);
      n++;
    }
  }
  return n;
}
// Una vez: lo ya planificado con ciudad/sector pasa a la Base de Datos
async function etiquetasDesdePlanificacionInicial(){
  try {
    if (await getConfigApp('etiquetas_desde_plan_v1', null)) return;
    const r = await pool.query(`SELECT asesora, cliente, ciudad, sector FROM planificacion
      WHERE COALESCE(ciudad,'') <> '' AND COALESCE(cliente,'') <> '' ORDER BY semana ASC, id ASC`);
    const n = await etiquetarDesdePlanificacion(r.rows, 'planificación');
    await setConfigApp('etiquetas_desde_plan_v1', new Date().toISOString());
    console.log('✓ Etiquetas desde planificación: ' + n);
  } catch(e) { console.error('etiquetasDesdePlanificacionInicial:', e.message); }
}

const MIME = { '.html':'text/html','.js':'application/javascript','.css':'text/css','.json':'application/json','.png':'image/png','.jpg':'image/jpeg','.ico':'image/x-icon' };

function bodyJSON(req) {
  return new Promise((resolve, reject) => {
    let body = '';
    req.on('data', chunk => body += chunk);
    req.on('end', () => { try { resolve(JSON.parse(body)); } catch(e) { reject(e); } });
    req.on('error', reject);
  });
}

function bodyBuffer(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on('data', chunk => chunks.push(chunk));
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

// Parser mínimo de multipart/form-data: extrae el primer archivo subido (campo 'file')
// como Buffer, usando el boundary del header Content-Type. No depende de librerías externas.
function parseMultipartFile(buffer, contentType) {
  const boundaryMatch = /boundary=(?:"([^"]+)"|([^;]+))/i.exec(contentType || '');
  if (!boundaryMatch) return null;
  const boundary = '--' + (boundaryMatch[1] || boundaryMatch[2]).trim();
  const boundaryBuf = Buffer.from(boundary);
  const parts = [];
  let start = buffer.indexOf(boundaryBuf, 0);
  while (start !== -1) {
    const next = buffer.indexOf(boundaryBuf, start + boundaryBuf.length);
    if (next === -1) break;
    parts.push(buffer.slice(start + boundaryBuf.length, next));
    start = next;
  }
  for (const part of parts) {
    const headerEnd = part.indexOf('\r\n\r\n');
    if (headerEnd === -1) continue;
    const headerStr = part.slice(0, headerEnd).toString('utf8');
    if (!/name="file"/i.test(headerStr)) continue;
    // El contenido va desde después de los headers hasta antes del \r\n final de la parte
    let content = part.slice(headerEnd + 4);
    if (content.slice(-2).toString() === '\r\n') content = content.slice(0, -2);
    const filenameMatch = /filename="([^"]*)"/i.exec(headerStr);
    return { buffer: content, filename: filenameMatch ? filenameMatch[1] : 'archivo' };
  }
  return null;
}

// ─── LLAMADAS ENTRE NUESTROS PROPIOS SERVICIOS ────────────────────────────────
// El plan de recompensas consulta el inventario de este panel para saber qué
// productos están en verde. No tiene sesión —es un servidor, no una persona—, así
// que desde que se puso el portero recibía 401 y se quedaba sin semáforos: el
// catálogo de canje salía vacío para las clientas.
// Se le da una llave propia, válida SOLO para leer, y SOLO en estas rutas.
const SERVICIO_TOKEN = process.env.SERVICIO_TOKEN || '';
const RUTAS_SERVICIO = [/^\/api\/inventario$/];

function esLlamadaDeServicio(req, urlPath){
  if (!SERVICIO_TOKEN) return false;
  if (req.method !== 'GET') return false;
  const t = String(req.headers['x-servicio'] || '');
  if (t.length !== SERVICIO_TOKEN.length) return false;
  if (!crypto.timingSafeEqual(Buffer.from(t), Buffer.from(SERVICIO_TOKEN))) return false;
  return RUTAS_SERVICIO.some(re => re.test(urlPath));
}

// Rutas que funcionan sin haber entrado. Es la lista COMPLETA: cualquier cosa
// que no esté aquí necesita sesión válida.
const RUTAS_PUBLICAS = [
  ['POST', '/api/login'],
  // WooCommerce avisa cada pedido al instante; se valida con la firma secreta del webhook
  ['POST', '/api/woo/webhook'],
  ['GET',  '/api/version']
];

// ─── NIVELES DE ACCESO ────────────────────────────────────────────────────────
// Lección aprendida: casi todo lo de "configuración" hay que poder LEERLO para que
// los paneles funcionen (las metas, los equipos, la lista de asesoras). Lo que no
// puede hacer cualquiera es CAMBIARLO. Por eso se separa leer de escribir.

// 1) Solo el admin, ni siquiera leer: dinero y herramientas del sistema.
const SOLO_ADMIN = [
  /^\/api\/backup/, /^\/api\/restaurar/,
  /^\/api\/caja/, /^\/api\/finanzas/, /^\/api\/pyg/, /^\/api\/balance/, /^\/api\/nomina/,
  /^\/api\/importaciones/, /^\/api\/producto-costos/,
  /^\/api\/fix-/, /^\/api\/diagnostico/, /^\/api\/debug/
];

// 2) Cualquiera con sesión puede LEER; solo el admin puede cambiarlo.
const SOLO_ADMIN_ESCRIBE = [
  /^\/api\/usuarios/, /^\/api\/presupuesto-config/, /^\/api\/comisiones/,
  /^\/api\/equipos/, /^\/api\/categorias-asesora/, /^\/api\/carteras-heredadas/,
  /^\/api\/clientes-reasignados/, /^\/api\/sku-por-marca/, /^\/api\/equipos-historicos/,
  /^\/api\/bodegas\/config/, /^\/api\/viaticos-tarifas/,
  // Subidas masivas: rehacen datos de toda la empresa
  /^\/api\/provincias\/subir/, /^\/api\/personas\/subir/,
  /^\/api\/nsos\/(bulk|subir|completar-marcas)/, /^\/api\/testers\/bulk/,
  // ↓ ver RUTAS_CONFIG más abajo
  /^\/api\/institutos\/sync/, /^\/api\/referidos\/sync/
];

// 4) Trabajo diario de un módulo: puede escribir quien tenga ese permiso en
// Configuración → Permisos. No es cosa de roles sino de lo que hace cada quien:
// las chicas de inventario necesitan registrar artículos y movimientos.
const MODULO_POR_RUTA = [
  // Artículos (suministros de oficina) NO pide módulo: lo llevan las chicas de
  // administración, que no tienen por qué tener el permiso de inventario. Basta con
  // tener sesión; el riesgo de lo que se guarda ahí es mínimo.
  [/^\/api\/lotes/,            'inventario'],
  [/^\/api\/testers-asesoras/, 'inventario'],
  [/^\/api\/bodegas\/minimo/,  'inventario'],
  [/^\/api\/inventario\//,     'inventario']
];

// ─── PERMISO "configuracion" ──────────────────────────────────────────────────
// Un admin puede ver toda la operación sin poder entrar a la configuración de la app.
// RUTAS_CONFIG se bloquean enteras; RUTAS_CONFIG_ESCRIBE solo en escritura, porque su
// lectura la usa el resto de la app (los nombres inscritos, los equipos de ventas…).
const RUTAS_CONFIG = [
  /^\/api\/backup/, /^\/api\/restaurar/,
  /^\/api\/personas\/subir/, /^\/api\/provincias\/subir/
];
const RUTAS_CONFIG_ESCRIBE = [
  /^\/api\/usuarios/, /^\/api\/equipos/, /^\/api\/equipos-historicos/,
  /^\/api\/clientes-reasignados/, /^\/api\/carteras-heredadas/,
  /^\/api\/categorias-asesora/, /^\/api\/sku-por-marca/,
  // Escribir en Contifico la reasignación de clientas: solo quien tiene Configuración
  /^\/api\/asignacion\/(excel|aplicar|contifico)/, /^\/api\/renombrar-nombre/,
  /^\/api\/mercately\/(agentes|sync|categorias)/
];

// Los módulos no viajan en la sesión (y las sesiones duran meses), así que se
// consultan, con una caché corta para no pegarle a la base en cada petición.
const CACHE_MODULOS = new Map();
async function modulosDe(id){
  const c = CACHE_MODULOS.get(id);
  if (c && Date.now() - c.ts < 60000) return c.mods;
  try {
    const r = await pool.query('SELECT modulos FROM usuarios WHERE id=$1', [id]);
    const mods = String((r.rows[0] || {}).modulos || '').split(',').map(x => x.trim()).filter(Boolean);
    CACHE_MODULOS.set(id, { mods, ts: Date.now() });
    return mods;
  } catch(e) { return []; }
}

// 3) Cualquiera lee; el admin y la jefa de ventas pueden cambiarlo (es su trabajo).
const ADMIN_O_JEFA_ESCRIBE = [
  /^\/api\/kpi-metas/, /^\/api\/kpis-pesos/, /^\/api\/meta-ventas/, /^\/api\/metas-visitas/,
  /^\/api\/mercately\/metas/, /^\/api\/contifico-clientes\/metas/,
  /^\/api\/visitas-excepciones/
];

function esRutaPublica(metodo, ruta){
  return RUTAS_PUBLICAS.some(([m, r]) => m === metodo && r === ruta);
}

// Devuelve true si ya respondió y hay que cortar el procesamiento.
async function protegerPeticion(req, res, urlPath){
  // Los archivos de la app (index.html, iconos…) se sirven sin sesión: el propio
  // index redirige al login si no hay usuario. Los DATOS sí van protegidos.
  const esApi = urlPath.startsWith('/api/') || urlPath === '/data.json';
  if (!esApi) return false;
  if (esRutaPublica(req.method, urlPath)) return false;
  if (esLlamadaDeServicio(req, urlPath)) return false;

  const s = leerSesion(req);
  if (!s) {
    res.writeHead(401, {'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok:false, error:'Sesión no válida o caducada. Vuelve a iniciar sesión.', sesion:false }));
    return true;
  }
  // Sesión pendiente de renovar la contraseña: no puede hacer nada más
  if (s.cc && urlPath !== '/api/mi-clave') {
    res.writeHead(403, {'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok:false, cambiar_clave:true,
      error:'Tienes que cambiar tu contraseña antes de seguir usando la aplicación.' }));
    return true;
  }
  // Admin SIN el permiso "configuracion": ve toda la operación pero no entra a la
  // configuración de la app. Sirve para dar un admin "de solo operación" sin que pueda
  // tocar usuarios, equipos ni respaldos. Las lecturas de /api/usuarios se dejan pasar
  // porque toda la app las usa para mostrar los nombres inscritos.
  if (s.rol === 'admin') {
    const esConfig = RUTAS_CONFIG.some(re => re.test(urlPath))
      || (req.method !== 'GET' && RUTAS_CONFIG_ESCRIBE.some(re => re.test(urlPath)));
    if (esConfig && !(await modulosDe(s.id)).includes('configuracion')) {
      res.writeHead(403, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false,
        error:'Tu usuario no tiene acceso a la configuración de la aplicación.',
        ruta: urlPath }));
      return true;
    }
  }

  if (s.rol !== 'admin') {
    const esEscritura = req.method !== 'GET';
    const esJefa = s.rol === 'jefa_ventas';
    const prohibido = SOLO_ADMIN.some(re => re.test(urlPath))
      || (esEscritura && SOLO_ADMIN_ESCRIBE.some(re => re.test(urlPath)))
      || (esEscritura && !esJefa && ADMIN_O_JEFA_ESCRIBE.some(re => re.test(urlPath)));
    if (prohibido) {
      res.writeHead(403, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false,
        error:'Tu usuario (' + s.rol + ') no tiene permiso para ' +
              (esEscritura ? 'cambiar esto' : 'ver esta sección') + '. Solo el administrador puede.',
        ruta: urlPath }));
      return true;
    }
    // Trabajo de un módulo: decide el permiso de la persona, no su rol
    const porModulo = esEscritura ? MODULO_POR_RUTA.find(([re]) => re.test(urlPath)) : null;
    if (porModulo && !(await modulosDe(s.id)).includes(porModulo[1])) {
      res.writeHead(403, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false,
        error:'Para esto necesitas el permiso de "' + porModulo[1] + '". Pídeselo a Fernando en Configuración → Permisos.',
        ruta: urlPath }));
      return true;
    }
  }
  // DESCARGAS: ningún Excel ni exportación sale de la app si no es un administrador. Se
  // revisa aquí, en un solo lugar, para que ninguna ruta nueva se escape: cualquier
  // pedido con ?excel=1 o a una ruta de descarga queda bloqueado para los demás roles.
  if (s.rol !== 'admin') {
    let pideExcel = false;
    try { const q = new URL(req.url, 'http://x').searchParams; pideExcel = q.get('excel') === '1' || q.get('descargar') === '1' && /^\/api\/backup/.test(urlPath); } catch(e) {}
    if (pideExcel || RUTAS_DESCARGA.some(re => re.test(urlPath))) {
      res.writeHead(403, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error:'Solo el administrador puede descargar información de la app.', ruta: urlPath }));
      return true;
    }
  }
  req.sesion = s;
  return false;
}
// Rutas que entregan archivos con datos (Excel, respaldos). Solo admin.
const RUTAS_DESCARGA = [
  /^\/api\/nsos\/descargar/, /^\/api\/bodegas-excel/, /^\/api\/articulos-excel/, /^\/api\/pines\/excel/,
  /^\/api\/backup/, /-excel(\/|$)/, /\/excel(\/|$)/, /\/descargar(\/|$)/
];

const server = http.createServer(async (req, res) => {
  const urlObj = new URL(req.url, 'http://localhost');
  const urlPath = urlObj.pathname;
  // Mismo origen: la app y su API viven juntas, nadie más necesita llamarla.
  // Antes estaba abierta a cualquier origen ('*').
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, DELETE, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, X-Sesion');
  // Cabeceras de defensa del navegador
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('X-Frame-Options', 'DENY');
  res.setHeader('Referrer-Policy', 'same-origin');
  res.setHeader('Permissions-Policy', 'geolocation=(self), camera=(), microphone=()');
  if (req.method === 'OPTIONS') { res.writeHead(200); res.end(); return; }

  // ─── PORTERO ───────────────────────────────────────────────────────────────
  // Toda la API exige sesión, salvo lo que aquí se permita explícitamente. Antes
  // cada endpoint tenía que acordarse de comprobarlo y la mayoría no lo hacía:
  // cualquiera podía bajarse la base entera o crearse un usuario administrador.
  if (await protegerPeticion(req, res, urlPath)) return;

  // LOGIN
  if (urlPath === '/api/login' && req.method === 'POST') {
    try {
      const { usuario, password, recordar } = await bodyJSON(req);
      const ip = String(req.headers['x-forwarded-for'] || req.socket.remoteAddress || '').split(',')[0].trim();
      const llave = ip + '|' + String(usuario || '').toLowerCase();
      const min = bloqueadoPorIntentos(llave);
      if (min) {
        res.writeHead(429,{'Content-Type':'application/json'});
        res.end(JSON.stringify({error:'Demasiados intentos fallidos. Vuelve a probar en '+min+' minuto'+(min!==1?'s':'')+'.'}));
        return;
      }
      // La contraseña ya no entra en la consulta: se trae el usuario y se compara aquí,
      // que es lo único compatible con guardarlas cifradas.
      const r = await pool.query('SELECT * FROM usuarios WHERE usuario=$1 AND activo=true', [usuario]);
      const cand = r.rows[0];
      if (!cand || !claveCorrecta(cand.password, password)) {
        anotarFallo(llave);
        res.writeHead(401,{'Content-Type':'application/json'});
        res.end(JSON.stringify({error:'Usuario o contraseña incorrectos'}));
        return;
      }
      INTENTOS.delete(llave);
      // Migración transparente: la primera vez que entra con una clave vieja, se cifra
      if (!String(cand.password || '').startsWith('scrypt$')) {
        try { await pool.query('UPDATE usuarios SET password=$1 WHERE id=$2', [hashClave(password), cand.id]); }
        catch(e) { console.error('No se pudo cifrar la clave de', usuario, e.message); }
      }
      const u = cand;
      const token = firmarSesion(u);
      // Cookie firmada: el navegador la envía en cada petición, así el server puede
      // verificar el rol real sin depender del frontend (no se puede falsificar)
      // "Recordarme en este dispositivo": la cookie dura 180 días. Sin marcar, se borra
      // al cerrar el navegador. Si el login todavía no manda el dato, se recuerda —que es
      // como venía funcionando— para no dejar a nadie fuera durante el despliegue.
      const dur = (recordar === false) ? '' : `; Max-Age=${60*60*24*180}`;
      res.writeHead(200,{
        'Content-Type':'application/json',
        'Set-Cookie': `cosetika_ses=${token}; Path=/; HttpOnly; SameSite=Lax; Secure${dur}`
      });
      res.end(JSON.stringify({ok:true, token, recordado: dur !== '',
        cambiar_clave: !!u.debe_cambiar_clave,
        usuario:{id:u.id,nombre:u.nombre,usuario:u.usuario,rol:u.rol,modulos:u.modulos,
                 debe_cambiar_clave: !!u.debe_cambiar_clave}}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // Cambiar la contraseña PROPIA. Es lo único que puede hacer quien tiene la sesión
  // marcada como "pendiente de renovar", y también sirve para cambiarla cuando uno quiera.
  if (urlPath === '/api/mi-clave' && req.method === 'POST') {
    const s = leerSesion(req);
    if (!s) { res.writeHead(401,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Sesión no válida'})); return; }
    try {
      const { actual, nueva } = await bodyJSON(req);
      const nv = String(nueva || '');
      if (nv.length < 8) throw new Error('La contraseña nueva debe tener al menos 8 caracteres');
      if (/^\d+$/.test(nv)) throw new Error('No uses solo números: mezcla letras y números');
      const r = await pool.query('SELECT * FROM usuarios WHERE id=$1 AND activo=true', [s.id]);
      const u = r.rows[0];
      if (!u) throw new Error('El usuario ya no existe');
      if (!claveCorrecta(u.password, actual)) throw new Error('La contraseña actual no es correcta');
      if (claveCorrecta(u.password, nv)) throw new Error('La nueva tiene que ser distinta de la actual');

      await pool.query('UPDATE usuarios SET password=$1, debe_cambiar_clave=false WHERE id=$2',
                       [hashClave(nv), u.id]);
      // Sesión limpia, ya sin la marca de pendiente
      const token = firmarSesion({ ...u, debe_cambiar_clave: false });
      res.writeHead(200,{
        'Content-Type':'application/json',
        'Set-Cookie': `cosetika_ses=${token}; Path=/; HttpOnly; SameSite=Lax; Secure; Max-Age=${60*60*24*180}`
      });
      res.end(JSON.stringify({ ok:true, token }));
    } catch(e) {
      res.writeHead(400,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error: e.message }));
    }
    return;
  }

  // USUARIOS
  if (urlPath === '/api/usuarios' && req.method === 'GET') {
    try { const r = await pool.query('SELECT id,nombre,usuario,rol,modulos,activo,nombre_contifico FROM usuarios ORDER BY id'); res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows)); }
    catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/usuarios' && req.method === 'POST') {
    try {
      const {nombre,usuario,password,rol,modulos} = await bodyJSON(req);
      let mods = modulos || 'ventas,visitas,kpis,inventario';
      // Un admin nuevo nace con acceso a Configuración; se le quita desde Permisos si
      // se quiere un admin que solo opere.
      if ((rol||'asesora') === 'admin' && !(','+mods+',').includes(',configuracion,')) mods += ',configuracion';
      await pool.query('INSERT INTO usuarios(nombre,usuario,password,rol,modulos) VALUES($1,$2,$3,$4,$5)',[nombre,usuario,hashClave(password||'1234'),rol||'asesora',mods]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // Renombrar usuaria propagando el nombre a todas las tablas (reemplazo de personal)
  // Cambia un nombre por otro en TODA la app (tablas y configuraciones), sin tocar la
  // tabla de usuarios. Lo usan el renombrado de una usuaria y el arreglo de nombres
  // viejos que quedaron en un equipo después de renombrar a alguien.
  async function renombrarEnTodaLaApp(viejo, nuevo){
  const TABLAS_NOMBRE = [
    ['visitas','asesora'], ['planificacion','asesora'], ['giras','asesora'],
    ['casas_abiertas','asesora'], ['asesor_zonas','asesora'], ['asesor_provincias','asesora'], ['asesor_lugares','asesora'],
    ['metas_visitas','asesora'], ['revisiones_lunes','asesora'], ['testers_asesoras','asesora'],
    ['mercately_registros','asesora'], ['contifico_clientes_registros','asesora'],
    ['casa_abierta_registros','asesora'], ['equipo_miembros','usuario_nombre'],
    ['push_subscriptions','usuario_nombre'], ['pedidos_web','asesora'],
    // Faltaban: por eso el nombre viejo seguía apareciendo en varios paneles
    ['equipos','lider'], ['visitas_excepciones','asesora'], ['visitas_excepciones','creado_por'],
    ['seguimiento_contactos','asesora'], ['documentos','subido_por'], ['nomina_meses','subido_por']
  ];
  const detalle = {};
  for (const [t, c] of TABLAS_NOMBRE) {
    try {
      const r = await pool.query(`UPDATE ${t} SET ${c}=$1 WHERE ${c}=$2`, [nuevo, viejo]);
      if (r.rowCount > 0) detalle[t + '.' + c] = r.rowCount;
    } catch(e) { console.log(`Renombrar: no se pudo actualizar ${t}: ${e.message}`); }
  }

  // ── Configuraciones en JSON ────────────────────────────────────────────
  // El nombre aparece como CLAVE de un objeto (metas, porcentajes, overrides)
  // y también como VALOR (miembros de equipo, dueña de un código, carteras
  // heredadas). Antes se renombraban solo dos o tres secciones a mano, y todo
  // lo demás —sobre todo la configuración por mes— se quedaba con el nombre
  // viejo. Esta función recorre el objeto entero, a cualquier profundidad.
  const renombrarJson = (obj, viejoN, nuevoN) => {
    let cambios = 0;
    const rec = (o) => {
      if (Array.isArray(o)) {
        o.forEach((v, i) => {
          if (typeof v === 'string' && v === viejoN) { o[i] = nuevoN; cambios++; }
          else if (v && typeof v === 'object') rec(v);
        });
        return;
      }
      if (!o || typeof o !== 'object') return;
      Object.keys(o).forEach(k => {
        const v = o[k];
        if (typeof v === 'string' && v === viejoN) { o[k] = nuevoN; cambios++; }
        else if (v && typeof v === 'object') rec(v);
        if (k === viejoN) {                      // la clave misma es el nombre
          if (!(nuevoN in o)) o[nuevoN] = o[k];
          delete o[k];
          cambios++;
        }
      });
    };
    rec(obj);
    return cambios;
  };

  // Todo lo que guarda el nombre dentro de app_config
  for (const clave of ['presupuesto_ventas','meta_ventas','carteras_heredadas',
                       'categorias_asesora','kpis_pesos','asignacion_giras']) {
    try {
      const raw = await getConfigApp(clave, null);
      if (!raw) continue;
      const obj = JSON.parse(raw);
      const n = renombrarJson(obj, viejo, nuevo);
      if (n > 0) { await setConfigApp(clave, JSON.stringify(obj)); detalle[clave] = n; }
    } catch(e) { console.log(`Renombrar: ${clave}: ${e.message}`); }
  }

  // Tablas que guardan un JSON suelto con el nombre dentro
  for (const [tabla, col] of [['contifico_clientes_metas','datos'], ['mercately_metas','datos']]) {
    try {
      const r = await pool.query(`SELECT ${col} FROM ${tabla} WHERE id_unico='principal'`);
      if (!r.rows.length) continue;
      const obj = JSON.parse(r.rows[0][col]);
      const n = renombrarJson(obj, viejo, nuevo);
      if (n > 0) {
        await pool.query(`UPDATE ${tabla} SET ${col}=$1, actualizado_at=NOW() WHERE id_unico='principal'`, [JSON.stringify(obj)]);
        detalle[tabla] = n;
      }
    } catch(e) { console.log(`Renombrar: ${tabla}: ${e.message}`); }
  }
    return detalle;
  }

  // POST /api/renombrar-nombre {viejo, nuevo} → reemplaza un nombre que quedó viejo
  // (equipos, metas, porcentajes, carteras…) por el de una usuaria actual. No crea ni
  // cambia usuarias: solo re-enlaza lo que quedó apuntando al nombre anterior.
  if (urlPath === '/api/renombrar-nombre' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      const viejo = String(b.viejo||'').trim(), nuevo = String(b.nuevo||'').trim().substring(0,250);
      if (!viejo || !nuevo) throw new Error('Faltan el nombre viejo y el nuevo');
      if (viejo === nuevo) throw new Error('Son el mismo nombre');
      const rU = await pool.query('SELECT 1 FROM usuarios WHERE nombre=$1 AND activo=true', [nuevo]);
      if (!rU.rows.length) throw new Error('El nombre nuevo debe ser el de una usuaria activa');
      const detalle = await renombrarEnTodaLaApp(viejo, nuevo);
      console.log(`🔗 Nombre viejo re-enlazado: "${viejo}" → "${nuevo}"`, detalle);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, detalle}));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (/^\/api\/usuarios\/\d+\/renombrar$/.test(urlPath) && req.method === 'POST') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const { nuevo_nombre } = await bodyJSON(req);
      const nuevo = String(nuevo_nombre||'').trim().substring(0,250);
      if (!nuevo) throw new Error('El nombre nuevo está vacío');
      const rU = await pool.query('SELECT nombre FROM usuarios WHERE id=$1',[id]);
      if (!rU.rows.length) throw new Error('Usuario no encontrado');
      const viejo = rU.rows[0].nombre;
      if (viejo === nuevo) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, sin_cambios:true})); return; }
      await pool.query('UPDATE usuarios SET nombre=$1 WHERE id=$2',[nuevo,id]);
      const detalle = await renombrarEnTodaLaApp(viejo, nuevo);

      console.log(`👤 Usuaria renombrada: "${viejo}" → "${nuevo}"`, detalle);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, viejo, nuevo, detalle}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath.startsWith('/api/usuarios/') && req.method === 'PUT') {
    try {
      const id = urlPath.split('/').pop();
      const body = await bodyJSON(req);
      if (body.password) {
        if (String(body.password).length < 6) {
          res.writeHead(400,{'Content-Type':'application/json'});
          res.end(JSON.stringify({ok:false, error:'La contraseña debe tener al menos 6 caracteres'}));
          return;
        }
        await pool.query('UPDATE usuarios SET password=$1 WHERE id=$2',[hashClave(body.password),id]);
      }
      if (body.modulos!==undefined) await pool.query('UPDATE usuarios SET modulos=$1 WHERE id=$2',[body.modulos,id]);
      if (body.activo!==undefined) await pool.query('UPDATE usuarios SET activo=$1 WHERE id=$2',[body.activo,id]);
      if (body.rol!==undefined) await pool.query('UPDATE usuarios SET rol=$1 WHERE id=$2',[body.rol,id]);
      // Vacío = borrar el alias y volver a cruzar solo por el nombre de Credenciales
      if (body.nombre_contifico!==undefined) await pool.query('UPDATE usuarios SET nombre_contifico=NULLIF($1,\'\') WHERE id=$2',[String(body.nombre_contifico||'').trim().substring(0,250),id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath.startsWith('/api/usuarios/') && req.method === 'DELETE') {
    try {
      const id = urlPath.split('/')[3]; // /api/usuarios/{id} — evita capturar query params con .pop()
      const solicitanteId = urlObj.searchParams.get('solicitante');
      if (solicitanteId && String(solicitanteId) === String(id)) {
        res.writeHead(400,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok:false, error: 'No puedes eliminar tu propia cuenta' }));
        return;
      }
      const r = await pool.query("DELETE FROM usuarios WHERE id=$1", [id]);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, eliminado: r.rowCount>0 }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // VISITAS
// ─── PUSH NOTIFICATIONS ──────────────────────────────────────────────────────

  // GET /api/push/vapid-key → clave pública VAPID para el cliente
  if (urlPath === '/api/push/vapid-key' && req.method === 'GET') {
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ publicKey: VAPID_PUBLIC_KEY }));
    return;
  }
  // GET /api/push/status → diagnóstico de suscripciones
  if (urlPath === '/api/push/status' && req.method === 'GET') {
    try {
      const r = await pool.query('SELECT id, usuario_nombre, created_at FROM push_subscriptions');
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, subs: r.rows, vapid: !!VAPID_PUBLIC_KEY, webpush: !!webpush }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/push/test → enviar push de prueba
  if (urlPath === '/api/push/test' && req.method === 'POST') {
    await enviarPushATodos({ title: '🔔 Cosétika — Prueba', body: 'Las notificaciones funcionan correctamente', tag: 'test' });
    res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    return;
  }
  // Patch: agregar editar_planificacion a Giovanna y Ana si no lo tienen
  if (urlPath === '/api/fix-planificacion-perms' && req.method === 'POST') {
    try {
      const r = await pool.query(
        `UPDATE usuarios SET modulos = CASE
           WHEN modulos IS NULL OR modulos = '' THEN 'editar_planificacion'
           WHEN modulos NOT LIKE '%editar_planificacion%' THEN modulos || ',editar_planificacion'
           ELSE modulos
         END
         WHERE nombre ILIKE '%giovanna%' OR nombre ILIKE '%ana%'
         RETURNING nombre, modulos`
      );
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ok:true, updated: r.rows}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/push/subscribe → registrar suscripción
  if (urlPath === '/api/push/subscribe' && req.method === 'POST') {
    try {
      const { subscription, usuarioNombre } = await bodyJSON(req);
      await pool.query(
        `INSERT INTO push_subscriptions(endpoint, p256dh, auth, usuario_nombre)
         VALUES($1,$2,$3,$4)
         ON CONFLICT(endpoint) DO UPDATE SET p256dh=$2, auth=$3, usuario_nombre=$4`,
        [subscription.endpoint, subscription.keys.p256dh, subscription.keys.auth, usuarioNombre||'']
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // DELETE /api/push/unsubscribe → eliminar suscripción
  if (urlPath === '/api/push/unsubscribe' && req.method === 'POST') {
    try {
      const { endpoint } = await bodyJSON(req);
      await pool.query('DELETE FROM push_subscriptions WHERE endpoint=$1', [endpoint]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // CAPACITACIONES
  if (urlPath === '/api/capacitaciones' && req.method === 'GET') {
    try {
      const mes = urlObj.searchParams.get('mes');
      let r;
      if (mes) {
        r = await pool.query(
          `SELECT id, TO_CHAR(fecha,'YYYY-MM-DD') AS fecha, ciudad, tema, direccion, horario, valor, tipo, provincia, modalidad, realizada FROM capacitaciones WHERE TO_CHAR(fecha,'YYYY-MM')=$1 ORDER BY fecha ASC`,
          [mes]
        );
      } else {
        r = await pool.query(`SELECT id, TO_CHAR(fecha,'YYYY-MM-DD') AS fecha, ciudad, tema, direccion, horario, valor, tipo, provincia, modalidad, realizada FROM capacitaciones ORDER BY fecha DESC LIMIT 100`);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e){
      console.error('Error GET capacitaciones:', e.message);
      res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message}));
    }
    return;
  }
  if (urlPath === '/api/capacitaciones' && req.method === 'POST') {
    try {
      const { fecha, ciudad, tema, direccion, horario, valor, tipo, provincia, modalidad } = await bodyJSON(req);
      const r = await pool.query(
        `INSERT INTO capacitaciones(fecha,ciudad,tema,direccion,horario,valor,tipo,provincia,modalidad) VALUES($1,$2,$3,$4,$5,$6,$7,$8,$9) RETURNING *`,
        [fecha, ciudad||null, tema||null, direccion||null, horario||null, valor||null, tipo||null, provincia||null, modalidad||null]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, row:r.rows[0]}));
    } catch(e){
      console.error('Error INSERT capacitacion:', e.message);
      res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message}));
    }
    return;
  }
  if (urlPath.match(/^\/api\/capacitaciones\/\d+$/) && req.method === 'PUT') {
    try {
      const id = urlPath.split('/').pop();
      const body = await bodyJSON(req);
      // UPDATE dinámico: solo las columnas presentes en el body (permite marcar
      // "realizada" sin borrar el resto de campos)
      const permitidas = ['fecha','ciudad','tema','direccion','horario','valor','tipo','provincia','modalidad','realizada'];
      const cols = Object.keys(body).filter(k => permitidas.includes(k));
      if(cols.length > 0){
        const sets = cols.map((k,i)=>`${k}=$${i+1}`).join(',');
        const vals = [...cols.map(k=>body[k]), id];
        await pool.query(`UPDATE capacitaciones SET ${sets} WHERE id=$${cols.length+1}`, vals);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath.match(/^\/api\/capacitaciones\/\d+$/) && req.method === 'DELETE') {
    try {
      const id = urlPath.split('/').pop();
      await pool.query('DELETE FROM capacitaciones WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ── INSTITUTOS / GIRAS / CASAS ABIERTAS — CRUD explícito ─────────────
  for(const tabla of ['institutos','giras','casas_abiertas']){
    if(urlPath !== `/api/${tabla}` && !urlPath.match(new RegExp(`^/api/${tabla}/\\d+$`))) continue;

    if(req.method === 'GET'){
      try{
        const mes = urlObj.searchParams.get('mes');
        const anio = urlObj.searchParams.get('anio');
        let r;
        if(mes) r = await pool.query(`SELECT *, TO_CHAR(fecha,'YYYY-MM-DD') AS fecha_str FROM ${tabla} WHERE TO_CHAR(fecha,'YYYY-MM')=$1 ORDER BY fecha ASC`,[mes]);
        else if(anio) r = await pool.query(`SELECT *, TO_CHAR(fecha,'YYYY-MM-DD') AS fecha_str FROM ${tabla} WHERE TO_CHAR(fecha,'YYYY')=$1 ORDER BY fecha ASC`,[anio]);
        else r = await pool.query(`SELECT *, TO_CHAR(fecha,'YYYY-MM-DD') AS fecha_str FROM ${tabla} ORDER BY fecha DESC LIMIT 100`);
        // Normalizar: usar fecha_str como fecha; fecha_fin (giras multi-día) a YYYY-MM-DD
        const rows = r.rows.map(row => {
          const out = {...row, fecha: row.fecha_str||row.fecha};
          if (out.fecha_fin) out.fecha_fin = new Date(out.fecha_fin).toISOString().substring(0,10);
          return out;
        });
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(rows));
      }catch(e){
        console.error(`Error GET ${tabla}:`, e.message);
        res.writeHead(500,{'Content-Type':'application/json'});res.end(JSON.stringify({error:e.message}));
      }
      return;
    }
    if(req.method === 'POST' && urlPath === `/api/${tabla}`){
      try{
        const body = await bodyJSON(req);
        const cols = Object.keys(body).filter(k=>body[k]!==undefined && body[k]!==null);
        const vals = cols.map(k=>body[k]);
        const placeholders = cols.map((_,i)=>`$${i+1}`).join(',');
        const r = await pool.query(
          `INSERT INTO ${tabla}(${cols.join(',')}) VALUES(${placeholders}) RETURNING *`,vals
        );
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true,row:r.rows[0]}));
      }catch(e){res.writeHead(500,{'Content-Type':'application/json'});res.end(JSON.stringify({ok:false,error:e.message}));}
      return;
    }
    const matchId = urlPath.match(new RegExp(`^/api/${tabla}/(\\d+)$`));
    if(matchId && req.method === 'PUT'){
      try{
        const id = matchId[1];
        const body = await bodyJSON(req);
        // Solo columnas reales: los nombres venían del cuerpo de la petición y se
        // pegaban al SQL tal cual, así que se podía escribir en campos no previstos.
        const cols = Object.keys(body)
          .filter(k => body[k] !== undefined && /^[a-z_][a-z0-9_]*$/.test(k) && k !== 'id');
        const sets = cols.map((k,i)=>`${k}=$${i+1}`).join(',');
        const vals = [...cols.map(k=>body[k]), id];
        await pool.query(`UPDATE ${tabla} SET ${sets} WHERE id=$${cols.length+1}`,vals);
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
      }catch(e){res.writeHead(500,{'Content-Type':'application/json'});res.end(JSON.stringify({ok:false,error:e.message}));}
      return;
    }
    if(matchId && req.method === 'DELETE'){
      try{
        await pool.query(`DELETE FROM ${tabla} WHERE id=$1`,[matchId[1]]);
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
      }catch(e){res.writeHead(500,{'Content-Type':'application/json'});res.end(JSON.stringify({ok:false,error:e.message}));}
      return;
    }
  }

  if (urlPath === '/api/visitas' && req.method === 'GET') {
    try { const r = await pool.query('SELECT * FROM visitas ORDER BY fecha DESC LIMIT 300'); res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows)); }
    catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // GET /api/inversiones?anio=2026&mes=6  → viáticos por visita a provincia (tipo='provincia')
  if (urlPath === '/api/inversiones' && req.method === 'GET') {
    try {
      const anio = parseInt(urlObj.searchParams.get('anio')) || nowEC().getFullYear();
      const mes  = parseInt(urlObj.searchParams.get('mes'))  || (nowEC().getMonth()+1);
      const r = await pool.query(
        `SELECT id, lugar, asesora,
                COALESCE(inversion,0) AS inversion,
                notas,
                fecha::date AS fecha
         FROM visitas
         WHERE tipo='provincia'
           AND EXTRACT(YEAR  FROM fecha AT TIME ZONE 'America/Guayaquil') = $1
           AND EXTRACT(MONTH FROM fecha AT TIME ZONE 'America/Guayaquil') = $2
           AND COALESCE(inversion,0) > 0
         ORDER BY fecha DESC, asesora`,
        [anio, mes]
      );
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // PUT /api/inversiones/:id  → editar inversión de una visita ya registrada
  if (urlPath.startsWith('/api/inversiones/') && req.method === 'PUT') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      const { inversion, notas } = await bodyJSON(req);
      await pool.query('UPDATE visitas SET inversion=$1, notas=$2 WHERE id=$3', [parseFloat(inversion)||0, notas||null, id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // PUT /api/visitas/:id  → editar lugar, fecha e inversión de una visita
  if (urlPath.startsWith('/api/visitas/') && req.method === 'PUT') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      const { lugar, fecha, inversion } = await bodyJSON(req);
      await pool.query(
        'UPDATE visitas SET lugar=$1, fecha=$2, inversion=$3 WHERE id=$4',
        [lugar, fecha, parseFloat(inversion)||0, id]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/visitas' && req.method === 'POST') {
    try {
      const {lugar,tipo,asesora,notas,inversion} = await bodyJSON(req);
      const r = await pool.query('INSERT INTO visitas(lugar,tipo,asesora,notas,inversion) VALUES($1,$2,$3,$4,$5) RETURNING *',[lugar,tipo,asesora,notas||null,parseFloat(inversion)||0]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows[0]));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // ENVÍOS SERVIENTREGA — manifiestos diarios de guías
  // ─── AVISO DE GUÍA POR CORREO ─────────────────────────────────────────────────
  // Railway bloquea el SMTP saliente en este plan, así que el envío va por API HTTPS.
  const MAIL_API_KEY = process.env.RESEND_API_KEY || '';
  const MAIL_REMITENTE = process.env.EMAIL_REMITENTE || '';        // ej. envios@cosetika.com
  const MAIL_NOMBRE = process.env.EMAIL_NOMBRE || 'Cosétika';
  const MAIL_COPIA = process.env.EMAIL_COPIA || '';                 // opcional, copia interna
  function correoConfigurado(){ return !!(MAIL_API_KEY && MAIL_REMITENTE); }

  const normNom = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'')
    .toUpperCase().replace(/[^A-Z0-9 ]/g,' ').replace(/\s+/g,' ').trim();

  // Busca el correo de la persona a la que va la guía.
  //
  // El manifiesto de Servientrega NO trae cédula, solo el nombre del destinatario — y lo
  // escribe completo y en otro orden del que usa la clienta al comprar ("APELLIDO APELLIDO
  // NOMBRE" contra "Nombre Apellido"). Por eso la coincidencia exacta fallaba en la mitad
  // de los casos.
  //
  // Estrategia: comparar por PALABRAS. Se prioriza los pedidos web recientes, donde hay
  // pocos candidatos (los de las últimas semanas) y por tanto dos apellidos coincidentes
  // ya son prueba suficiente. Después el directorio completo de Contifico, donde al haber
  // miles de registros se exige más coincidencia para no equivocarse de persona.
  const _normN = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'')
    .toUpperCase().replace(/[^A-Z0-9 ]/g,' ').replace(/\s+/g,' ').trim();
  const _tokens = x => _normN(x).split(' ').filter(t => t.length >= 3);

  let _cacheCand = null, _cacheCandTs = 0;
  async function candidatosCorreo(){
    if (_cacheCand && (Date.now() - _cacheCandTs) < 60000) return _cacheCand;
    const rp = await pool.query(
      `SELECT cliente_nombre AS nombre, email, cedula_ruc FROM pedidos_web
       WHERE email IS NOT NULL AND email <> '' AND fecha >= (CURRENT_DATE - 30)
       ORDER BY id DESC`);
    const rc = await pool.query(
      `SELECT razon_social AS nombre, email, COALESCE(cedula, ruc) AS cedula_ruc FROM personas
       WHERE email IS NOT NULL AND email <> ''`);
    _cacheCand = {
      pedidos: rp.rows.map(x => ({ ...x, toks: _tokens(x.nombre) })),
      personas: rc.rows.map(x => ({ ...x, toks: _tokens(x.nombre) }))
    };
    _cacheCandTs = Date.now();
    return _cacheCand;
  }

  function _mejorPorTokens(lista, toks, minCoincidencias){
    if (!toks.length) return null;
    let mejor = null, mejorPuntaje = 0, empatados = 0;
    for (const c of lista) {
      if (!c.toks.length) continue;
      let p = 0;
      for (const t of toks) if (c.toks.includes(t)) p++;
      if (p > mejorPuntaje) { mejorPuntaje = p; mejor = c; empatados = 1; }
      else if (p === mejorPuntaje && p > 0) empatados++;
    }
    // Si dos personas distintas empatan con el mismo puntaje, no se arriesga: mejor pedir
    // el correo a mano que mandarle la guía a quien no es.
    if (!mejor || mejorPuntaje < minCoincidencias || empatados > 1) return null;
    return { registro: mejor, puntaje: mejorPuntaje };
  }

  async function buscarCorreoDe(destinatario, razonSocial){
    const cand = await candidatosCorreo();
    const nombres = [destinatario, razonSocial].filter(Boolean);
    for (const nom of nombres) {
      const toks = _tokens(nom);
      if (!toks.length) continue;

      // 1) Pedidos web recientes: pocos candidatos, basta con 2 palabras coincidentes
      const h1 = _mejorPorTokens(cand.pedidos, toks, 2);
      if (h1) return { email: h1.registro.email, fuente: 'Pedido web',
        coincide: h1.registro.nombre, cedula: h1.registro.cedula_ruc || null };

      // 2) Directorio de Contifico: exacto primero
      const nEx = _normN(nom);
      const ex = cand.personas.find(p => _normN(p.nombre) === nEx);
      if (ex) return { email: ex.email, fuente: 'Contifico', coincide: ex.nombre, cedula: ex.cedula_ruc || null };

      // 3) Directorio de Contifico por palabras: al ser miles, se exige más evidencia
      const minC = toks.length >= 4 ? 3 : 2;
      const h3 = _mejorPorTokens(cand.personas, toks, minC);
      if (h3) return { email: h3.registro.email, fuente: 'Contifico (por nombre)',
        coincide: h3.registro.nombre, cedula: h3.registro.cedula_ruc || null };
    }
    return null;
  }

  // Previsualización: qué se enviaría y a quién. NO envía nada.
  if (urlPath === '/api/envios/preparar-correos' && req.method === 'GET') {
    if (bloquearSiNoRol(req, res, ['administrativo','jefa_ventas'])) return;
    try {
      const fecha = urlObj.searchParams.get('fecha');
      if (!fecha) throw new Error('Falta la fecha');
      const r = await pool.query(
        `SELECT guia, destinatario, razon_social, ciudad, email_destino, email_enviado_at
         FROM envios_servientrega WHERE fecha=$1 ORDER BY id ASC`, [fecha]);
      const lista = [];
      for (const e of r.rows) {
        let email = e.email_destino || null, fuente = e.email_destino ? 'guardado' : null, coincide = null;
        let cedula = null;
        if (!email) {
          const hit = await buscarCorreoDe(e.destinatario, e.razon_social);
          if (hit) { email = hit.email; fuente = hit.fuente; coincide = hit.coincide; cedula = hit.cedula; }
        }
        lista.push({ guia: e.guia, destinatario: e.destinatario, razon_social: e.razon_social,
          ciudad: e.ciudad, email, fuente, coincide, cedula, ya_enviado: !!e.email_enviado_at,
          enviado_at: e.email_enviado_at });
      }
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, configurado: correoConfigurado(), remitente: MAIL_REMITENTE, fecha, envios: lista }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Envío real. Recibe la lista ya revisada por la persona.
  if (urlPath === '/api/envios/enviar-correos' && req.method === 'POST') {
    if (bloquearSiNoRol(req, res, ['administrativo','jefa_ventas'])) return;
    try {
      if (!correoConfigurado()) throw new Error('Faltan RESEND_API_KEY o EMAIL_REMITENTE en las variables de Railway');
      const { fecha, envios } = await bodyJSON(req);
      if (!fecha || !Array.isArray(envios)) throw new Error('Faltan datos');
      const resultados = [];
      for (const e of envios) {
        const email = String(e.email||'').trim();
        if (!email || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) {
          resultados.push({ guia: e.guia, ok:false, error:'Correo inválido o vacío' });
          continue;
        }
        const nombre = String(e.destinatario || e.razon_social || 'Hola').split(' ').slice(0,2).join(' ');
        const html = plantillaCorreoGuia(nombre, e.guia, e.ciudad);
        try {
          const r = await fetch('https://api.resend.com/emails', {
            method:'POST',
            headers:{ Authorization: 'Bearer ' + MAIL_API_KEY, 'Content-Type':'application/json' },
            body: JSON.stringify({
              from: MAIL_NOMBRE + ' <' + MAIL_REMITENTE + '>',
              to: [email],
              ...(MAIL_COPIA ? { bcc: [MAIL_COPIA] } : {}),
              // Una dirección real de respuesta: los buzones desconfían de lo que no
              // se puede contestar. Con EMAIL_RESPUESTA se puede apuntar a otro correo.
              reply_to: process.env.EMAIL_RESPUESTA || MAIL_REMITENTE,
              subject: 'Tu pedido de Cosétika ya está en camino · Guía ' + e.guia,
              html,
              text: textoCorreoGuia(nombre, e.guia, e.ciudad),
              // Evita que Gmail agrupe y recorte correos distintos como si fueran uno
              headers: { 'X-Entity-Ref-ID': String(e.guia) }
            })
          });
          const d = await r.json();
          if (!r.ok) throw new Error(d.message || ('HTTP ' + r.status));
          await pool.query(
            'UPDATE envios_servientrega SET email_destino=$1, email_enviado_at=NOW(), email_error=NULL WHERE guia=$2 AND fecha=$3',
            [email, e.guia, fecha]);
          resultados.push({ guia: e.guia, ok:true, email });
        } catch(err) {
          await pool.query('UPDATE envios_servientrega SET email_destino=$1, email_error=$2 WHERE guia=$3 AND fecha=$4',
            [email, String(err.message).substring(0,400), e.guia, fecha]);
          resultados.push({ guia: e.guia, ok:false, email, error: err.message });
        }
      }
      const bien = resultados.filter(x=>x.ok).length;
      console.log(`✉️ Guías enviadas por correo: ${bien}/${resultados.length} (${fecha})`);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, enviados: bien, total: resultados.length, resultados }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // GET /api/envios?fecha=YYYY-MM-DD  → envíos de un día específico
  if (urlPath === '/api/envios' && req.method === 'GET') {
    try {
      const fecha = urlObj.searchParams.get('fecha');
      if(fecha){
        const r = await pool.query('SELECT guia, fecha, destinatario, razon_social, ciudad FROM envios_servientrega WHERE fecha=$1 ORDER BY id ASC', [fecha]);
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
      } else {
        // Sin fecha: devolver lista de fechas disponibles con conteo
        const r = await pool.query('SELECT fecha, COUNT(*) as total FROM envios_servientrega GROUP BY fecha ORDER BY fecha ASC');
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
      }
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // GET /api/envios/buscar?q=nombre → busca en destinatario y razon_social en TODAS las fechas
  if (urlPath === '/api/envios/buscar' && req.method === 'GET') {
    try {
      const q = (urlObj.searchParams.get('q')||'').trim();
      if(!q || q.length < 2){
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify([]));
        return;
      }
      const r = await pool.query(
        `SELECT guia, fecha, destinatario, razon_social, ciudad FROM envios_servientrega
         WHERE LOWER(destinatario) LIKE LOWER($1) OR LOWER(razon_social) LIKE LOWER($1)
         ORDER BY fecha DESC LIMIT 200`,
        [`%${q}%`]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/envios  body: { fecha: 'YYYY-MM-DD', envios: [{guia,destinatario,razonSocial,ciudad}] }
  // Reemplaza todos los envíos de esa fecha (un manifiesto = una subida = el día completo)
  if (urlPath === '/api/envios' && req.method === 'POST') {
    try {
      const { fecha, envios } = await bodyJSON(req);
      if(!fecha || !Array.isArray(envios)){
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:'fecha y envios son requeridos'}));
        return;
      }
      // Validar antes de tocar la base: así un PDF con la fecha rara devuelve un mensaje
      // entendible y no el error crudo de Postgres ("date/time field value out of range").
      const mF = String(fecha).match(/^(\d{4})-(\d{2})-(\d{2})$/);
      const okFecha = mF && +mF[2] >= 1 && +mF[2] <= 12 && +mF[3] >= 1 && +mF[3] <= 31;
      if(!okFecha){
        res.writeHead(400,{'Content-Type':'application/json'});
        res.end(JSON.stringify({error:'No se entendió la fecha del manifiesto ("'+fecha+'"). Avísale a Fernando con el nombre del archivo.'}));
        return;
      }
      await pool.query('DELETE FROM envios_servientrega WHERE fecha=$1', [fecha]);
      for(const e of envios){
        await pool.query(
          `INSERT INTO envios_servientrega(guia, fecha, destinatario, razon_social, ciudad)
           VALUES($1,$2,$3,$4,$5)
           ON CONFLICT (guia, fecha) DO UPDATE SET destinatario=$3, razon_social=$4, ciudad=$5`,
          [e.guia, fecha, e.destinatario||'', e.razonSocial||'', e.ciudad||'']
        );
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, fecha, total: envios.length }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // DELETE /api/envios?fecha=YYYY-MM-DD
  if (urlPath === '/api/envios' && req.method === 'DELETE') {
    try {
      const fecha = urlObj.searchParams.get('fecha');
      if(!fecha){
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:'fecha es requerida'}));
        return;
      }
      await pool.query('DELETE FROM envios_servientrega WHERE fecha=$1', [fecha]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // PEDIDOS WEB — pedidos recibidos por correo desde la tienda WooCommerce
  // GET /api/pedidos-web?fecha=YYYY-MM-DD  → pedidos de un día específico
  // GET /api/pedidos-web?dias=7            → pedidos de los últimos N días
  if (urlPath === '/api/pedidos-web' && req.method === 'GET') {
    try {
      const fecha = urlObj.searchParams.get('fecha');
      const fechaControl = urlObj.searchParams.get('fecha_control');
      const dias = parseInt(urlObj.searchParams.get('dias')) || null;
      let r;
      if (fechaControl) {
        // Vista Control: usa fecha de despacho (fecha_control si el pedido fue movido)
        r = await pool.query('SELECT * FROM pedidos_web WHERE COALESCE(fecha_control, fecha)=$1 ORDER BY id DESC', [fechaControl]);
      } else if (fecha) {
        r = await pool.query('SELECT * FROM pedidos_web WHERE fecha=$1 ORDER BY id DESC', [fecha]);
      } else if (dias) {
        r = await pool.query(`SELECT * FROM pedidos_web WHERE fecha >= (CURRENT_DATE - $1::int) ORDER BY fecha DESC, id DESC`, [dias]);
      } else {
        r = await pool.query('SELECT * FROM pedidos_web ORDER BY fecha DESC, id DESC LIMIT 200');
      }
      // Índice por nombre para pedidos sin cédula (o con cédula que no matchea)
      const CRED_POR_NOMBRE = (() => {
        const m = {};
        const nk = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/[^A-Z ]/g,' ').replace(/\s+/g,' ').trim();
        Object.values(CREDITO_CACHE).forEach(v => { const k = nk(v.nombre); if (k && v.cupo > 0) m[k] = v; });
        return { m, nk };
      })();
      const pedidos = r.rows.map(row => ({
        ...row,
        credito: (() => {
          const d = String(row.cedula_ruc || '').replace(/\D/g, '');
          let c = d ? (CREDITO_CACHE[d] || (d.length === 13 ? CREDITO_CACHE[d.substring(0,10)] : null) || CREDITO_CACHE[d + '001'] || null) : null;
          if (!c || !(c.cupo > 0)) {
            // Fallback por nombre del cliente (cubre pedidos sin cédula o con cédula distinta a la de Contifico)
            const kn = CRED_POR_NOMBRE.nk(row.cliente_nombre);
            const alt = kn ? (CRED_POR_NOMBRE.m[kn] || null) : null;
            if (alt) c = alt;
          }
          if (!d && !c) return null;
          return c ? { cupo: c.cupo, dias: c.dias, aplica: c.aplica } : { cupo: 0, dias: 0, aplica: false };
        })(),
        productos: (() => { try { return JSON.parse(row.productos || '[]'); } catch(e){ return []; } })()
      }));
      // Enriquecer con la asesora asignada en el directorio (personas). Sin match → cliente nueva
      try {
        if (pedidos.length) {
          const rp = await pool.query("SELECT cedula, ruc, razon_social, vendedor FROM personas WHERE vendedor IS NOT NULL AND vendedor <> ''");
          const normP = x => String(x||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().replace(/[^A-Z ]/g,' ').replace(/\s+/g,' ').trim();
          const porCed = {}; const porNom = [];
          rp.rows.forEach(pe => {
            [pe.cedula, pe.ruc].forEach(v => {
              const d = String(v||'').replace(/\D/g,'');
              if (d) { porCed[d] = pe.vendedor; if (d.length === 13) porCed[d.substring(0,10)] = pe.vendedor; }
            });
            const n = normP(pe.razon_social);
            if (n) porNom.push({ n, ancla: n.split(' ').slice(0,2).join(' '), v: pe.vendedor });
          });
          pedidos.forEach(px => {
            let ase = null;
            const d = String(px.cedula_ruc||'').replace(/\D/g,'');
            if (d) ase = porCed[d] || (d.length === 13 ? porCed[d.substring(0,10)] : null);
            if (!ase) {
              const n = normP(px.cliente_nombre);
              if (n) {
                const anclaP = n.split(' ').slice(0,2).join(' ');
                const m = porNom.find(x => x.n === n || (anclaP.length >= 7 && (x.n.startsWith(anclaP) || n.startsWith(x.ancla))));
                if (m) ase = m.v;
              }
            }
            px.asesora = ase || null;
          });
        }
      } catch(eA) { /* si falla, los pedidos salen sin asesora */ }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(pedidos));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // GET /api/pedidos-web/buscar?q=nombre → búsqueda por cliente en todas las fechas
  if (urlPath === '/api/pedidos-web/buscar' && req.method === 'GET') {
    try {
      const q = (urlObj.searchParams.get('q')||'').trim();
      if (!q || q.length < 2) {
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify([]));
        return;
      }
      const r = await pool.query(
        `SELECT * FROM pedidos_web WHERE LOWER(cliente_nombre) LIKE LOWER($1) OR cedula_ruc LIKE $1
         ORDER BY fecha DESC LIMIT 200`,
        [`%${q}%`]
      );
      const pedidos = r.rows.map(row => ({
        ...row,
        productos: (() => { try { return JSON.parse(row.productos || '[]'); } catch(e){ return []; } })()
      }));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(pedidos));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // ─── WEBHOOK DE WOOCOMMERCE: el pedido llega en el momento en que se crea/paga ───
  // En WooCommerce → Ajustes → Avanzado → Webhooks: "Pedido creado" y "Pedido
  // actualizado" apuntando a /api/woo/webhook con el secreto WOO_WEBHOOK_SECRET.
  if (urlPath === '/api/woo/webhook' && req.method === 'POST') {
    try {
      const raw = await bodyBuffer(req);
      const SECRETO = String(process.env.WOO_WEBHOOK_SECRET || '').trim();
      const firma = String(req.headers['x-wc-webhook-signature'] || '');
      // La primera vez WooCommerce manda un "ping" sin firma (webhook_id=…): se acepta
      if (!firma && /^webhook_id=/.test(raw.toString('utf8'))) { res.writeHead(200); res.end('ok'); return; }
      if (!SECRETO) { res.writeHead(503); res.end('Falta WOO_WEBHOOK_SECRET'); return; }
      const esperado = crypto.createHmac('sha256', SECRETO).update(raw).digest('base64');
      if (firma.length !== esperado.length || !crypto.timingSafeEqual(Buffer.from(firma), Buffer.from(esperado))) {
        console.log('⚠ Webhook de WooCommerce con firma inválida'); res.writeHead(401); res.end('firma'); return;
      }
      res.writeHead(200); res.end('ok');            // se responde YA; WooCommerce espera poco
      WOO_WEBHOOK_ULTIMO = Date.now();
      let o = null; try { o = JSON.parse(raw.toString('utf8')); } catch(e) { return; }
      if (!o || !o.id) return;
      let WOO_URL = (process.env.WOO_URL || '').trim(); const mU = WOO_URL.match(/https?:\/\/[^\s"']+/); WOO_URL = (mU ? mU[0] : WOO_URL).replace(/\/+$/, '');
      const base = { url: WOO_URL, ck: process.env.WOO_CK || process.env.WC_CONSUMER_KEY || '', cs: process.env.WOO_CS || process.env.WC_CONSUMER_SECRET || '', origen: 'webhook' };
      const nuevo = await guardarOrdenWoo(o, base);
      // Pedido que ya estaba: si es con tarjeta y aún no tiene los datos del cobro, se completan
      if (!nuevo) {
        const num = String(o.number || o.id);
        const r = await pool.query(`SELECT pago_info FROM pedidos_web WHERE numero_pedido=$1`, [num]);
        if (r.rows.length && (!r.rows[0].pago_info || /"vacio":true/.test(r.rows[0].pago_info))) {
          const pInfo = await pagoInfoDeOrdenWoo(o, base);
          if (pInfo) await pool.query('UPDATE pedidos_web SET pago_info=$2 WHERE numero_pedido=$1', [num, JSON.stringify(pInfo)]);
        }
      }
    } catch(e) { console.error('Webhook WooCommerce:', e.message); try { if (!res.headersSent) { res.writeHead(500); res.end('error'); } } catch(x) {} }
    return;
  }

  // GET /api/pedidos-web/sync → fuerza una sincronización manual con la casilla de correo
  if (urlPath === '/api/pedidos-web/sync' && req.method === 'GET') {
    try {
      // Primero la API de WooCommerce (no depende del correo); después el correo, de respaldo
      const woo = await sincronizarPedidosDesdeWoo();
      const resultado = await sincronizarPedidosWeb();
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ...resultado, ok: !!(resultado.ok || woo.ok), woo }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/pedidos-web/mover-siguiente-dia  body: { numeroPedido }
  // Mueve el pedido al día siguiente y lo marca como "facturado ayer" — para
  // pedidos facturados después de que el courier ya pasó (despachan al día siguiente)
  if (urlPath === '/api/pedidos-web/mover-siguiente-dia' && req.method === 'POST') {
    try {
      const { numeroPedido } = await bodyJSON(req);
      // Solo se mueve la fecha de CONTROL (despacho) — la fecha original del pedido no cambia
      await pool.query(
        `UPDATE pedidos_web SET fecha_control = COALESCE(fecha_control, fecha) + INTERVAL '1 day', facturado_ayer = true WHERE numero_pedido=$1`,
        [numeroPedido]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // POST /api/pedidos-web/marcar-facturado  body: { numeroPedido, documentoFactura }
  // Permite marcar manualmente un pedido como facturado (por si el cruce automático no
  // lo detecta, ej. el nombre en Contifico es muy distinto al de la web)
  // CREAR PREFACTURA EN CONTIFICO desde un pedido web (María José solo revisa y factura)
  // Auditoría de precios del catálogo: qué productos tienen listas vacías o precios
  // con más decimales de los que Contifico admite. Sirve para limpiar de una sola vez
  // en vez de descubrirlos uno por uno al facturar.
  if (urlPath === '/api/productos/precios-auditoria' && req.method === 'GET') {
    try {
      const soloActivos = urlObj.searchParams.get('todos') !== '1';
      const listas = ['pvp1','pvp2','pvp3','pvp4'];
      const decimalesDe = v => {
        const t = String(v);
        const i = t.indexOf('.');
        return i < 0 ? 0 : (t.length - i - 1);
      };
      const sinPrecio = [], conDecimales = [];
      Object.entries(catalogoProductos || {}).forEach(([id, p]) => {
        if (soloActivos && p.estado && p.estado.toUpperCase() !== 'A') return;
        const faltan = listas.filter(k => !(p[k] > 0));
        const sobran = listas.filter(k => p[k] > 0 && decimalesDe(p[k]) > DECIMALES_PRECIO);
        if (faltan.length) sinPrecio.push({ codigo:p.codigo, nombre:p.nombre, marca:p.marca, sin_precio_en:faltan, precios:{pvp1:p.pvp1,pvp2:p.pvp2,pvp3:p.pvp3,pvp4:p.pvp4} });
        if (sobran.length) conDecimales.push({ codigo:p.codigo, nombre:p.nombre, marca:p.marca, con_exceso_de_decimales:sobran.map(k => k+'='+p[k]) });
      });
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({
        ok:true,
        decimales_configurados: DECIMALES_PRECIO,
        catalogo_sincronizado: catalogoSyncedAt,
        productos_revisados: Object.keys(catalogoProductos||{}).length,
        resumen: `${sinPrecio.length} producto(s) con alguna lista vacía · ${conDecimales.length} con más de ${DECIMALES_PRECIO} decimales`,
        con_lista_vacia: sinPrecio.sort((a,b)=>String(a.codigo).localeCompare(String(b.codigo))),
        con_exceso_de_decimales: conDecimales.sort((a,b)=>String(a.codigo).localeCompare(String(b.codigo)))
      }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Diagnóstico de precios de una prefactura: ?numero=17355
  // Compara, producto por producto, lo que tiene el caché contra lo que Contifico
  // responde EN VIVO, y muestra qué lista de precios le toca a la clienta. Sirve para
  // ver de un vistazo cuál producto no tiene precio configurado.
  if (urlPath === '/api/prefactura/diagnostico' && req.method === 'GET') {
    try {
      if (!API_KEY) throw new Error('CONTIFICO_API_KEY no configurada');
      const numero = String(urlObj.searchParams.get('numero') || '').trim();
      if (!numero) throw new Error('Falta ?numero=');
      let WOO_URL = (process.env.WOO_URL || '').trim();
      const mU = WOO_URL.match(/https?:\/\/[^\s"']+/);
      WOO_URL = (mU ? mU[0] : WOO_URL).replace(/\/+$/, '');
      const WOO_CK = process.env.WOO_CK || process.env.WC_CONSUMER_KEY || '';
      const WOO_CS = process.env.WOO_CS || process.env.WC_CONSUMER_SECRET || '';
      const wR = await fetch(`${WOO_URL}/wp-json/wc/v3/orders/${encodeURIComponent(numero)}?consumer_key=${encodeURIComponent(WOO_CK)}&consumer_secret=${encodeURIComponent(WOO_CS)}`, { headers: { 'Accept':'application/json' } });
      if (!wR.ok) throw new Error('WooCommerce respondió ' + wR.status);
      const orden = await wR.json();

      // Lista de precios de la clienta
      const bill = orden.billing || {};
      const ced = String(orden.meta_data?.find(m => /cedula|identificacion|ruc|dni/i.test(m.key||''))?.value || bill.company || '').replace(/\D/g,'');
      let persona = null;
      if (ced) {
        for (const campo of (ced.length === 13 ? ['ruc','cedula'] : ['cedula','ruc'])) {
          try {
            const rr = await fetch(`https://api.contifico.com/sistema/api/v1/persona/?${campo}=${ced}&page_size=5`, { headers: { 'Authorization': API_KEY, 'Accept':'application/json' } });
            if (!rr.ok) continue;
            const dd = await rr.json();
            const lista = Array.isArray(dd) ? dd : (dd.results || []);
            if (lista.length) { persona = lista[0]; break; }
          } catch(e) {}
        }
      }
      const PVP_DEF = (process.env.CONTIFICO_PVP_WEB || 'pvp1').toLowerCase().replace(/[^a-z0-9]/g,'');
      const pvpPer = String((persona && persona.pvp_default) || '').toLowerCase().replace(/[^a-z0-9]/g,'');
      const pvpKey = /^pvp[1-4]$/.test(pvpPer) ? pvpPer : PVP_DEF;

      const porSku = {};
      Object.entries(catalogoProductos || {}).forEach(([id, info]) => {
        const c = String(info.codigo || '').trim().toUpperCase();
        if (c) porSku[c] = id;
      });

      const lineas = [];
      for (const it of (orden.line_items || [])) {
        const sku = String(it.sku || '').trim().toUpperCase();
        const pid = sku ? porSku[sku] : null;
        const cache = pid ? (catalogoProductos[pid] || {}) : {};
        let vivo = null, errorVivo = null;
        if (pid) {
          try {
            const rp = await fetch(`https://api.contifico.com/sistema/api/v1/producto/${pid}/`, { headers: { 'Authorization': API_KEY, 'Accept':'application/json' } });
            if (rp.ok) {
              const p = await rp.json();
              vivo = { pvp1:p.pvp1, pvp2:p.pvp2, pvp3:p.pvp3, pvp4:p.pvp4, iva:p.porcentaje_iva, estado:p.estado, nombre:p.nombre };
            } else errorVivo = 'HTTP ' + rp.status;
          } catch(e) { errorVivo = e.message; }
        }
        const enVivoLista = vivo ? parseFloat(vivo[pvpKey]) || 0 : null;
        lineas.push({
          sku: sku || '(sin SKU)',
          nombre: it.name,
          cantidad: it.quantity,
          cruza_con_contifico: !!pid,
          producto_id: pid || null,
          precio_en_cache: pid ? (cache[pvpKey] || 0) : null,
          precio_en_vivo: enVivoLista,
          se_enviaria: pid ? ((vivo && vivo[pvpKey] != null) ? String(vivo[pvpKey]) : (enVivoLista || cache[pvpKey] || cache.pvp1 || 0)) : null,
          problema: !pid ? 'No cruza por SKU con Contifico'
                  : (enVivoLista === 0 ? `El producto NO tiene precio en ${pvpKey.toUpperCase()}, que es la lista de esta clienta`
                  : (errorVivo ? 'No se pudo consultar en vivo: ' + errorVivo : null)),
          todas_las_listas_en_vivo: vivo ? { pvp1:vivo.pvp1, pvp2:vivo.pvp2, pvp3:vivo.pvp3, pvp4:vivo.pvp4 } : null,
          estado_producto: vivo ? vivo.estado : null
        });
      }
      const conProblema = lineas.filter(l => l.problema);
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({
        ok: true, pedido: numero,
        cliente: persona ? { razon_social: persona.razon_social, cedula: persona.cedula || persona.ruc, pvp_default: persona.pvp_default } : { aviso: 'No se encontró la persona en Contifico con cédula ' + (ced||'(vacía)') },
        lista_de_precios_usada: pvpKey,
        decimales_configurados: DECIMALES_PRECIO,
        catalogo_sincronizado: catalogoSyncedAt,
        resumen: conProblema.length ? `${conProblema.length} producto(s) con problema de precio` : 'Todos los productos tienen precio en la lista de la clienta',
        lineas
      }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false, error:e.message})); }
    return;
  }

  if (/^\/api\/pedidos-web\/[^/]+\/prefactura$/.test(urlPath) && req.method === 'POST') {
    try {
      let WOO_URL = (process.env.WOO_URL || '').trim();
      const mUrl = WOO_URL.match(/https?:\/\/[^\s"']+/); // tolera valores tipo "WOO_URL = https://..."
      WOO_URL = (mUrl ? mUrl[0] : WOO_URL).replace(/\/+$/, '');
      const WOO_CK = process.env.WOO_CK || process.env.WC_CONSUMER_KEY || '';
      const WOO_CS = process.env.WOO_CS || process.env.WC_CONSUMER_SECRET || '';
      if (!WOO_URL || !WOO_CK || !WOO_CS) throw new Error('Faltan credenciales de WooCommerce en Railway (WOO_URL + WC_CONSUMER_KEY/WC_CONSUMER_SECRET)');
      if (!API_KEY) throw new Error('CONTIFICO_API_KEY no configurada');
      const numero = decodeURIComponent(urlPath.split('/')[3]);
      const rP = await pool.query('SELECT * FROM pedidos_web WHERE numero_pedido=$1', [numero]);
      if (!rP.rows.length) throw new Error('Pedido no encontrado: ' + numero);
      const ped = rP.rows[0];
      if (ped.prefactura_doc) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, ya_existia:true, prefactura: ped.prefactura_doc})); return; }

      // 1) Pedido completo desde WooCommerce (SKU, cédula y montos confiables)
      const urlOrden = `${WOO_URL}/wp-json/wc/v3/orders/${encodeURIComponent(numero)}?consumer_key=${encodeURIComponent(WOO_CK)}&consumer_secret=${encodeURIComponent(WOO_CS)}`;
      let wooResp = await fetch(urlOrden, { headers: { 'Accept': 'application/json' } });
      // 429 = la web pide esperar: se pausan las tareas automáticas y se reintenta 2 veces
      for (let k = 0; k < 2 && wooResp.status === 429; k++) {
        wooMarcar429(wooResp);
        await new Promise(z => setTimeout(z, 5000 * (k + 1)));
        wooResp = await fetch(urlOrden, { headers: { 'Accept': 'application/json' } });
      }
      if (wooResp.status === 429) throw new Error('La web (WooCommerce) está limitando las consultas por un momento. Intenta de nuevo en 2 o 3 minutos.');
      if (!wooResp.ok) throw new Error('WooCommerce respondió ' + wooResp.status + ' al pedir el pedido ' + numero);
      const orden = await wooResp.json();

      // 2) Cédula/RUC: campos de facturación + meta_data (10 o 13 dígitos)
      let cedula = '';
      const bill = orden.billing || {};
      // 1º prioridad: campos cuyo NOMBRE indique cédula/RUC (checkout ecuatoriano)
      const candidatos = [];
      (orden.meta_data || []).forEach(m => {
        const k = String((m && m.key) || '').toLowerCase();
        if (/cedula|c\u00e9dula|ruc|identificacion|identificaci\u00f3n|dni|nit/.test(k)) candidatos.push(String((m && m.value) || ''));
      });
      Object.entries(bill).forEach(([k, v]) => {
        if (/cedula|ruc|identific|dni/.test(String(k).toLowerCase())) candidatos.push(String(v||''));
      });
      // 2º prioridad: resto de campos, EXCLUYENDO teléfono y código postal (10 dígitos engañosos)
      Object.entries(bill).forEach(([k, v]) => {
        const kl = String(k).toLowerCase();
        if (kl.includes('phone') || kl.includes('postcode') || kl.includes('telefono')) return;
        candidatos.push(String(v||''));
      });
      (orden.meta_data || []).forEach(m => {
        const k = String((m && m.key) || '').toLowerCase();
        if (k.includes('phone') || k.includes('telefono')) return;
        candidatos.push(String((m && m.value) || ''));
      });
      for (const c of candidatos) {
        const d = c.replace(/\D/g, '');
        if (d.length === 10 || d.length === 13) { cedula = d; break; }
      }
      if (!cedula && ped.cedula_ruc) cedula = String(ped.cedula_ruc).replace(/\D/g, '');
      const nombreCli = `${bill.first_name||''} ${bill.last_name||''}`.trim() || ped.cliente_nombre || 'CONSUMIDOR FINAL';

      // 3) Buscar la persona en Contifico por cédula/RUC; crearla si no existe
      let persona = null;
      let clienteCreado = false;
      if (cedula) {
        for (const param of (cedula.length === 13 ? ['ruc','cedula'] : ['cedula','ruc'])) {
          try {
            const rB = await fetch(`https://api.contifico.com/sistema/api/v1/persona/?${param}=${cedula}&page_size=5`, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
            if (!rB.ok) continue;
            const dB = await rB.json();
            const lista = Array.isArray(dB) ? dB : (dB.results || []);
            persona = lista.find(p => String(p.cedula||'').replace(/\D/g,'') === cedula || String(p.ruc||'').replace(/\D/g,'') === cedula) || lista[0] || null;
            if (persona) break;
          } catch(e) {}
        }
      }
      if (!persona && cedula) {
        // Crear la clienta nueva en Contifico con los datos del checkout
        const PVP_WEB_NEW = (process.env.CONTIFICO_PVP_WEB || 'pvp1').toLowerCase().replace(/[^a-z0-9]/g,'');
        const cuerpoP = {
          tipo: 'N', es_cliente: true,
          pvp_default: PVP_WEB_NEW,
          razon_social: nombreCli.toUpperCase(),
          telefonos: String(bill.phone || ped.telefono || ''),
          email: String(bill.email || ''),
          direccion: [bill.address_1, bill.city, bill.state].filter(Boolean).join(', ')
        };
        if (cedula.length === 13) cuerpoP.ruc = cedula; else cuerpoP.cedula = cedula;
        try {
          const rC = await fetch('https://api.contifico.com/sistema/api/v1/persona/', {
            method: 'POST', headers: { 'Authorization': API_KEY, 'Content-Type': 'application/json' },
            body: JSON.stringify(cuerpoP)
          });
          const dC = await rC.json();
          if (rC.ok && dC && dC.id) { persona = dC; clienteCreado = true; }
          else console.log('No se pudo crear persona:', JSON.stringify(dC).substring(0,300));
        } catch(e) { console.log('Error creando persona:', e.message); }
      }

      // 4) Cruzar productos por SKU contra el catálogo de Contifico
      // El catálogo se sincroniza una vez al día. Si cambiaron precios en Contifico
      // esta mañana, el caché los ignoraría, así que se refresca antes de facturar.
      const edadCat = catalogoSyncedAt ? (Date.now() - new Date(catalogoSyncedAt).getTime()) : Infinity;
      if (edadCat > 60 * 60 * 1000) { try { await sincronizarCatalogo(); } catch(e) {} }
      const porSku = {};
      Object.entries(catalogoProductos || {}).forEach(([id, info]) => {
        const c = String(info.codigo || '').trim().toUpperCase();
        if (c) porSku[c] = { id, nombre: info.nombre };
      });
      // PVP que corresponde a la clienta en Contifico (pvp1..pvp4); por defecto pvp1
      // PVP de la clienta; si no tiene (clienta nueva o consumidor final) → el configurado
      // en Railway con CONTIFICO_PVP_WEB (por defecto pvp1)
      const PVP_WEB = (process.env.CONTIFICO_PVP_WEB || 'pvp1').toLowerCase().replace(/[^a-z0-9]/g,'');
      const pvpPersona = String((persona && persona.pvp_default) || '').toLowerCase().replace(/[^a-z0-9]/g,'');
      const pvpKey = /^pvp[1-4]$/.test(pvpPersona) ? pvpPersona : PVP_WEB;
      const detalles = []; const noCruzados = []; const sinPrecio = [];
      (orden.line_items || []).forEach(it => {
        const sku = String(it.sku || '').trim().toUpperCase();
        const qty = parseFloat(it.quantity || 0);
        const totalLinea = parseFloat(it.total || 0);
        if (!qty) return;
        const match = sku ? porSku[sku] : null;
        if (!match) { noCruzados.push(`${it.name || sku || '?'} (SKU: ${sku || 'sin SKU'}) × ${qty}`); return; }
        const info = catalogoProductos[match.id] || {};
        // Precio de LISTA de Contifico según el PVP de la clienta.
        // Los pvp de Contifico ya vienen SIN IVA → se envían tal cual (no dividir por 1.15)
        const ivaProd = (info.iva === 0) ? 0 : 15;
        // El precio se manda con los MISMOS decimales que tiene configurado Contifico.
        // Si se mandan más (antes iban 4), al convertir la prefactura en factura Contifico
        // vuelve a validar el precio contra su configuración y la rechaza.
        const precioLista = info[pvpKey] || 0;
        // NO se redondea: va el mismo texto que tiene Contifico. Redondear rompe la
        // validación de "precio entre los disponibles" cuando la lista usa 3 decimales.
        const precioTxt = (info.pvp_txt && info.pvp_txt[pvpKey]) || null;
        const precioBase = precioLista || info.pvp1 || info.pvp2 || info.pvp3 || info.pvp4 || 0;
        const precioEnviar = (precioLista && precioTxt) ? precioTxt : precioBase;
        // Aviso explícito: el producto no tiene precio en la lista de ESTA clienta.
        // Antes se caía a otra lista en silencio y el error recién salía al facturar.
        if (!precioLista) {
          sinPrecio.push(`${info.nombre || sku} — sin precio en ${pvpKey.toUpperCase()}` + (precioBase ? ` (se usó otra lista: $${precioBase})` : ' (sin ningún PVP)'));
        }
        // Regalos / promos: el pedido trae $0 → va el precio de lista con 100% de descuento
        const esRegalo = totalLinea <= 0.009;
        const desc = esRegalo ? 100 : 0;
        const baseGrav = esRegalo ? 0 : Math.round(precioBase * qty * 100) / 100;
        const det = {
          producto_id: match.id,
          cantidad: qty,
          precio: precioEnviar,
          porcentaje_iva: ivaProd,
          porcentaje_descuento: desc,
          base_cero: 0,
          base_no_gravable: 0
        };
        if (ivaProd === 0) { det.base_cero = baseGrav; det.base_gravable = 0; }
        else { det.base_gravable = baseGrav; }
        detalles.push(det);
      });
      if (detalles.length === 0) throw new Error('Ningún producto del pedido cruzó por SKU con Contifico. Sin cruzar: ' + noCruzados.join(' · '));

      // 5) Crear la prefactura (PRE) en Contifico
      const baseTotal = Math.round(detalles.reduce((a,d)=>a+(d.base_gravable||0),0) * 100) / 100;
      const baseCeroTotal = Math.round(detalles.reduce((a,d)=>a+(d.base_cero||0),0) * 100) / 100;
      const ivaTotal = Math.round(baseTotal * 0.15 * 100) / 100;
      const hoyEC2 = nowEC();
      const fechaDoc = `${String(hoyEC2.getDate()).padStart(2,'0')}/${String(hoyEC2.getMonth()+1).padStart(2,'0')}/${hoyEC2.getFullYear()}`;
      const POS_ID = (process.env.CONTIFICO_POS || process.env.CONTIFICO_POS_ID || '').trim();
      if (!POS_ID) throw new Error('Falta la variable CONTIFICO_POS en Railway: es el "Token POS" que Contifico te dio junto a la API Key (Configuración → Integraciones/API)');
      const cuerpoDoc = {
        pos: POS_ID,
        fecha_emision: fechaDoc,
        tipo_documento: 'PRE',
        documento: '',
        estado: 'P',
        electronico: false,
        descripcion: `Pedido web #${numero}` + (persona ? '' : ` — cliente: ${nombreCli} (${cedula || 'sin cédula'}) NO ENCONTRADO, asignar manualmente`),
        subtotal_0: baseCeroTotal,
        subtotal_12: baseTotal,
        iva: ivaTotal,
        total: Math.round((baseTotal + baseCeroTotal + ivaTotal) * 100) / 100,
        detalles
      };
      if (persona) {
        cuerpoDoc.cliente = {
          id: persona.id,
          tipo: persona.tipo || (String(persona.ruc||'').replace(/\D/g,'').length === 13 ? 'J' : 'N'),
          ruc: persona.ruc || undefined,
          cedula: persona.cedula || undefined,
          razon_social: persona.razon_social,
          telefonos: persona.telefonos || undefined,
          direccion: persona.direccion || undefined,
          email: persona.email || undefined
        };
      } else {
        cuerpoDoc.cliente = { cedula: '9999999999999', razon_social: 'CONSUMIDOR FINAL', tipo: 'N' };
      }
      const rD = await fetch('https://api.contifico.com/sistema/api/v1/documento/', {
        method: 'POST', headers: { 'Authorization': API_KEY, 'Content-Type': 'application/json' },
        body: JSON.stringify(cuerpoDoc)
      });
      const dD = await rD.json().catch(()=>({}));
      if (!rD.ok || !dD || (!dD.id && !dD.documento)) {
        throw new Error('Contifico rechazó la prefactura: ' + JSON.stringify(dD).substring(0, 400));
      }
      const docNum = dD.documento || dD.id;
      await pool.query('UPDATE pedidos_web SET prefactura_doc=$1, prefactura_at=NOW() WHERE numero_pedido=$2', [String(docNum).substring(0,90), numero]);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, prefactura: docNum, cliente: persona ? persona.razon_social : 'CONSUMIDOR FINAL (asignar)', cliente_creado: clienteCreado, productos_cruzados: detalles.length, no_cruzados: noCruzados, sin_precio: sinPrecio, pvp_usado: pvpKey }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false, error:e.message})); }
    return;
  }

  // Reiniciar la marca de prefactura (para volver a probar) — ?fecha=YYYY-MM-DD o ?numero=17355
  if (urlPath === '/api/pedidos-web/reset-prefactura' && req.method === 'POST') {
    try {
      const numeroR = urlObj.searchParams.get('numero');
      const fechaR = urlObj.searchParams.get('fecha') || nowEC().toLocaleDateString('en-CA');
      let r;
      if (numeroR) r = await pool.query('UPDATE pedidos_web SET prefactura_doc=NULL, prefactura_at=NULL WHERE numero_pedido=$1', [numeroR]);
      else r = await pool.query('UPDATE pedidos_web SET prefactura_doc=NULL, prefactura_at=NULL WHERE fecha=$1', [fechaR]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, reiniciados:r.rowCount, criterio: numeroR ? ('pedido '+numeroR) : ('fecha '+fechaR)}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/pedidos-web/marcar-facturado' && req.method === 'POST') {
    try {
      const { numeroPedido, documentoFactura } = await bodyJSON(req);
      await pool.query(
        'UPDATE pedidos_web SET facturado=true, documento_factura=$2 WHERE numero_pedido=$1',
        [numeroPedido, documentoFactura || null]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // DEBUG TEMPORAL: ver el HTML crudo guardado de un pedido para ajustar el parser
  // GET /api/pedidos-web/debug-html?numero=16605
  if (urlPath === '/api/pedidos-web/debug-html' && req.method === 'GET') {
    try {
      const numero = urlObj.searchParams.get('numero');
      const r = await pool.query('SELECT numero_pedido, html_crudo FROM pedidos_web WHERE numero_pedido=$1', [numero]);
      if (r.rows.length === 0) {
        res.writeHead(404,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:'Pedido no encontrado'}));
        return;
      }
      res.writeHead(200,{'Content-Type':'text/html; charset=utf-8'});
      res.end(`<pre>${(r.rows[0].html_crudo||'').replace(/</g,'&lt;')}</pre>`);
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // GET /api/pedidos-web/resync-todos → reprocesa TODOS los correos de "nuevo pedido" en
  // la bandeja (leídos o no), útil para recapturar el html_crudo de pedidos ya procesados
  // o para corregir datos tras un ajuste al parser.
  if (urlPath === '/api/pedidos-web/resync-todos' && req.method === 'GET') {
    try {
      // Pedidos de los últimos 3 días directo de WooCommerce + correos (respaldo)
      const woo = await sincronizarPedidosDesdeWoo(72);
      const resultado = await sincronizarPedidosWeb({ incluirLeidos: true });
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ...resultado, ok: !!(resultado.ok || woo.ok), procesados: resultado.procesados || 0, errores: resultado.errores || 0, woo,
        error: resultado.ok ? null : (woo.ok ? null : resultado.error) }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // ACTUALIZAR PERMISO editar_visitas PARA FERNANDO Y GIOVANNA (una sola vez)
  if (urlPath === '/api/fix-permisos-visitas' && req.method === 'GET') {
    try {
      const r1 = await pool.query("UPDATE usuarios SET modulos = modulos || ',editar_visitas' WHERE usuario IN ('Fernando','Giovanna') AND modulos NOT LIKE '%editar_visitas%' RETURNING nombre, modulos");
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ actualizados: r1.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // ASESOR ZONAS/SECTORES Y PROVINCIAS — overrides editables sobre ASESOR_DATA
  if (urlPath === '/api/asesor-config' && req.method === 'GET') {
    try {
      const zonas = await pool.query('SELECT asesora, zona, sector FROM asesor_zonas ORDER BY id');
      const provincias = await pool.query('SELECT asesora, provincia FROM asesor_provincias ORDER BY id');
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ zonas: zonas.rows, provincias: provincias.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/asesor-zona' && req.method === 'POST') {
    try {
      const {asesora, zona, sector} = await bodyJSON(req);
      await pool.query('INSERT INTO asesor_zonas(asesora,zona,sector) VALUES($1,$2,$3) ON CONFLICT DO NOTHING',[asesora,zona,sector]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/asesor-zona' && req.method === 'DELETE') {
    try {
      const {asesora, zona, sector} = await bodyJSON(req);
      if (sector) {
        await pool.query('DELETE FROM asesor_zonas WHERE asesora=$1 AND zona=$2 AND sector=$3',[asesora,zona,sector]);
      } else {
        await pool.query('DELETE FROM asesor_zonas WHERE asesora=$1 AND zona=$2',[asesora,zona]);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/asesor-provincia' && req.method === 'POST') {
    try {
      const {asesora, provincia} = await bodyJSON(req);
      await pool.query('INSERT INTO asesor_provincias(asesora,provincia) VALUES($1,$2) ON CONFLICT DO NOTHING',[asesora,provincia]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/asesor-provincia' && req.method === 'DELETE') {
    try {
      const {asesora, provincia} = await bodyJSON(req);
      await pool.query('DELETE FROM asesor_provincias WHERE asesora=$1 AND provincia=$2',[asesora,provincia]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // EQUIPOS
  if (urlPath === '/api/equipos' && req.method === 'GET') {
    try {
      const eR = await pool.query('SELECT * FROM equipos WHERE activo=true ORDER BY id');
      const mR = await pool.query('SELECT equipo_id, usuario_nombre FROM equipo_miembros');
      const equipos = eR.rows.map(e => ({
        id: e.id, nombre: e.nombre, lider: e.lider,
        miembros: mR.rows.filter(m=>m.equipo_id===e.id).map(m=>m.usuario_nombre)
      }));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(equipos));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/equipos' && req.method === 'POST') {
    try {
      const { nombre, lider, miembros } = await bodyJSON(req);
      if(!nombre){ res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Nombre requerido'})); return; }
      const r = await pool.query('INSERT INTO equipos(nombre,lider) VALUES($1,$2) RETURNING id', [nombre, lider||null]);
      const eid = r.rows[0].id;
      for(const m of (miembros||[])) await pool.query('INSERT INTO equipo_miembros(equipo_id,usuario_nombre) VALUES($1,$2) ON CONFLICT DO NOTHING', [eid, m]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, id:eid}));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  const equipoMatch = urlPath.match(/^\/api\/equipos\/(\d+)$/);
  if (equipoMatch && req.method === 'PUT') {
    try {
      const eid = equipoMatch[1];
      const { nombre, lider, miembros } = await bodyJSON(req);
      if(nombre!==undefined) await pool.query('UPDATE equipos SET nombre=$1 WHERE id=$2',[nombre,eid]);
      if(lider!==undefined) await pool.query('UPDATE equipos SET lider=$1 WHERE id=$2',[lider,eid]);
      if(Array.isArray(miembros)){
        await pool.query('DELETE FROM equipo_miembros WHERE equipo_id=$1',[eid]);
        for(const m of miembros) await pool.query('INSERT INTO equipo_miembros(equipo_id,usuario_nombre) VALUES($1,$2) ON CONFLICT DO NOTHING',[eid,m]);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (equipoMatch && req.method === 'DELETE') {
    try {
      await pool.query('UPDATE equipos SET activo=false WHERE id=$1',[equipoMatch[1]]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // KPI CUMPLIMIENTO VISITAS (semana + mes por asesora vs meta)
  if (urlPath === '/api/kpi-cumplimiento-visitas' && req.method === 'GET') {
    try {
      const semana = urlObj.searchParams.get('semana'); // YYYY-MM-DD (lunes)
      const mes = urlObj.searchParams.get('mes'); // YYYY-MM
      const uR = await pool.query(`SELECT nombre FROM usuarios WHERE rol IN ('asesora','jefa_ventas') AND activo=true`);
      const asesoras = uR.rows.map(r=>r.nombre);
      const mR = await pool.query('SELECT asesora, meta FROM metas_visitas');
      const metas = {}; mR.rows.forEach(r=>{ metas[r.asesora]=parseInt(r.meta)||30; });
      // Conversión: de las visitas marcadas como VISITADO, cuántas terminaron en una
      // primera compra y cuántas en una recompra (las casillas de la planificación).
      const CONV = `COUNT(*) FILTER (WHERE coordinado AND COALESCE(primera_compra_at,'') <> '') AS primeras,
                    COUNT(*) FILTER (WHERE coordinado AND COALESCE(recompra_at,'')       <> '') AS recompras`;
      const sR = semana ? await pool.query(
        `SELECT asesora, COUNT(*) FILTER (WHERE coordinado) AS visitadas, ${CONV} FROM planificacion WHERE semana=$1 GROUP BY asesora`, [semana]
      ) : {rows:[]};
      const mesR = mes ? await pool.query(
        `SELECT asesora, COUNT(*) FILTER (WHERE coordinado) AS visitadas, ${CONV} FROM planificacion WHERE TO_CHAR(semana,'YYYY-MM')=$1 GROUP BY asesora`, [mes]
      ) : {rows:[]};
      // Desglose por semana del mes
      const semR = mes ? await pool.query(
        `SELECT asesora, TO_CHAR(semana,'YYYY-MM-DD') AS semana, COUNT(*) FILTER (WHERE coordinado) AS visitadas, ${CONV}
         FROM planificacion
         WHERE semana >= (TO_DATE($1,'YYYY-MM') - INTERVAL '10 days')
           AND semana <  (TO_DATE($1,'YYYY-MM') + INTERVAL '1 month' + INTERVAL '10 days')
         GROUP BY asesora, semana ORDER BY semana`, [mes]
      ) : {rows:[]};
      const vSem = {}; sR.rows.forEach(r=>{ vSem[r.asesora]=parseInt(r.visitadas)||0; });
      const vMes = {}; mesR.rows.forEach(r=>{ vMes[r.asesora]=parseInt(r.visitadas)||0; });
      const cMes = {}; mesR.rows.forEach(r=>{ cMes[r.asesora]={ primeras: parseInt(r.primeras)||0, recompras: parseInt(r.recompras)||0 }; });
      const detalle = asesoras.map(a=>({
        asesora: a,
        meta: metas[a]||30,
        visitadas_semana: vSem[a]||0,
        visitadas_mes: vMes[a]||0,
        primeras_mes: (cMes[a]||{}).primeras || 0,
        recompras_mes: (cMes[a]||{}).recompras || 0,
        cumple_semana: (vSem[a]||0) >= (metas[a]||30)
      }));
      const cumplen = detalle.filter(d=>d.cumple_semana).length;
      const pct = asesoras.length ? Math.round(cumplen/asesoras.length*100) : 0;
      // semanas: [{asesora, semana, visitadas}]
      const semanas = semR.rows.map(r=>({ asesora: r.asesora, semana: r.semana,
        visitadas: parseInt(r.visitadas)||0,
        primeras: parseInt(r.primeras)||0,
        recompras: parseInt(r.recompras)||0 }));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ detalle, semanas, pct_semana: pct, total_asesoras: asesoras.length, cumplen_semana: cumplen }));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // REVISIONES LUNES (Giovanna marca revisión semanal por asesora)
  if (urlPath === '/api/revisiones-lunes' && req.method === 'GET') {
    try {
      const semana = urlObj.searchParams.get('semana');
      const mes = urlObj.searchParams.get('mes'); // YYYY-MM para el consolidado
      let r;
      if (semana) r = await pool.query(`SELECT asesora, TO_CHAR(semana,'YYYY-MM-DD') AS semana, revisado FROM revisiones_lunes WHERE semana=$1`, [semana]);
      else if (mes) r = await pool.query(`SELECT asesora, TO_CHAR(semana,'YYYY-MM-DD') AS semana, revisado FROM revisiones_lunes WHERE TO_CHAR(semana,'YYYY-MM')=$1`, [mes]);
      else r = await pool.query(`SELECT asesora, TO_CHAR(semana,'YYYY-MM-DD') AS semana, revisado FROM revisiones_lunes ORDER BY semana DESC LIMIT 200`);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/revisiones-lunes' && req.method === 'POST') {
    try {
      const { asesora, semana, revisado } = await bodyJSON(req);
      await pool.query(
        `INSERT INTO revisiones_lunes(asesora,semana,revisado) VALUES($1,$2,$3)
         ON CONFLICT(asesora,semana) DO UPDATE SET revisado=$3`,
        [asesora, semana, !!revisado]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // KPI METAS (configurables por admin)
  if (urlPath === '/api/kpi-metas' && req.method === 'GET') {
    try {
      const r = await pool.query('SELECT clave, meta FROM kpi_metas');
      const defaults = {
        cap_oficina: '1', cap_provincia: '1', cap_virtuales: '1', inst_aperturas: '1', inst_visitas: '4',
        revisiones: 'Todos los lunes', visitas_cumplimiento: '100', giras_pct: '100', casas_pct: '100'
      };
      const metas = {...defaults};
      r.rows.forEach(row => { metas[row.clave] = row.meta; });
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(metas));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/kpi-metas' && req.method === 'POST') {
    try {
      const body = await bodyJSON(req);
      for (const [clave, meta] of Object.entries(body)) {
        await pool.query(
          `INSERT INTO kpi_metas(clave,meta) VALUES($1,$2)
           ON CONFLICT(clave) DO UPDATE SET meta=$2, updated_at=NOW()`,
          [clave, String(meta)]
        );
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // METAS VISITAS
  if (urlPath === '/api/metas-visitas' && req.method === 'GET') {
    try {
      const r = await pool.query('SELECT asesora, meta FROM metas_visitas ORDER BY asesora');
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/metas-visitas' && req.method === 'POST') {
    try {
      const {asesora, meta} = await bodyJSON(req);
      await pool.query(
        `INSERT INTO metas_visitas(asesora,meta) VALUES($1,$2)
         ON CONFLICT(asesora) DO UPDATE SET meta=$2, updated_at=NOW()`,
        [asesora, parseInt(meta)||30]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e){ res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // PLANIFICACION
  if (urlPath === '/api/planificacion' && req.method === 'GET') {
    try {
      const asesora = urlObj.searchParams.get('asesora') || '';
      const semana = urlObj.searchParams.get('semana') || '';
      let r = await pool.query('SELECT * FROM planificacion WHERE asesora=$1 AND semana=$2 ORDER BY id',[asesora,semana]);
      // Si no hay coincidencia exacta, probar con coincidencia parcial (nombre guardado
      // puede ser más corto o más largo, ej. "Karen Rebeca Mora" vs "Karen Rebeca Mora
      // Cedeño") — usa las dos primeras palabras (nombre + primer apellido) como ancla.
      if (r.rows.length === 0 && asesora) {
        const ancla = asesora.trim().split(' ').slice(0,2).join(' ');
        r = await pool.query("SELECT * FROM planificacion WHERE asesora ILIKE $1 AND semana=$2 ORDER BY id", [ancla+'%', semana]);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/planificacion' && req.method === 'POST') {
    const cli = await pool.connect();
    try {
      const {asesora,semana,filas} = await bodyJSON(req);
      if (!asesora||!semana||!filas) throw new Error('Faltan datos');

      // Quitar filas repetidas antes de guardar. Un mismo cliente puede aparecer dos veces
      // legítimamente (dos visitas el mismo día), pero NO con la misma hora de visita: eso
      // solo pasa cuando el registro se duplicó. Las filas sin visitar se respetan todas.
      const vistas = new Set();
      const limpias = [];
      let quitadas = 0;
      for (const f of filas) {
        if (f.visitado_at) {
          const k = [f.dia||'', f.sector||'', f.cliente||'', f.visitado_at].join('|');
          if (vistas.has(k)) { quitadas++; continue; }
          vistas.add(k);
        }
        limpias.push(f);
      }

      // Transacción: borrar e insertar tiene que ser una sola operación indivisible. Sin
      // esto, dos guardados simultáneos (doble clic o reintento de red) se entrelazaban —
      // ambos borraban y después ambos insertaban, dejando la planificación por duplicado.
      await cli.query('BEGIN');
      // Candado por asesora+semana: el segundo guardado espera a que termine el primero.
      // Sin esto, dos guardados al mismo tiempo dejaban la planificación por duplicado.
      await cli.query('SELECT pg_advisory_xact_lock(hashtext($1))', [asesora + '|' + semana]);
      await cli.query('DELETE FROM planificacion WHERE asesora=$1 AND semana=$2',[asesora,semana]);
      for (const fila of limpias) {
        await cli.query('INSERT INTO planificacion(asesora,semana,dia,sector,cliente,coordinado,visitado_at,primera_compra_at,recompra_at,observaciones,ciudad) VALUES($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11)',
          [asesora,semana,fila.dia||'',fila.sector||'',fila.cliente||'',fila.coordinado||false,fila.visitado_at||null,fila.primera_compra_at||null,fila.recompra_at||null,fila.observaciones||'',fila.ciudad||null]);
      }
      await cli.query('COMMIT');
      // La ciudad y el sector que la asesora puso en la fila quedan como etiqueta de la
      // clienta en la Base de Datos (no bloquea el guardado si falla)
      etiquetarDesdePlanificacion(limpias, asesora).catch(e => console.log('Etiquetas desde planificación:', e.message));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true,filas:limpias.length,duplicados_quitados:quitadas}));
    } catch(e) {
      try { await cli.query('ROLLBACK'); } catch(e2) {}
      res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message}));
    } finally { cli.release(); }
    return;
  }

  // Limpieza de duplicados ya guardados: deja una sola fila por (asesora, semana, día,
  // sector, cliente, hora de visita). Solo toca filas con hora registrada, que son las
  // que no pueden repetirse de forma legítima.
  if (urlPath === '/api/planificacion/limpiar-duplicados' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const r = await pool.query(`
        DELETE FROM planificacion p
        WHERE visitado_at IS NOT NULL AND visitado_at <> ''
          AND EXISTS (
            SELECT 1 FROM planificacion q
            WHERE q.asesora = p.asesora AND q.semana = p.semana
              AND COALESCE(q.dia,'') = COALESCE(p.dia,'')
              AND COALESCE(q.sector,'') = COALESCE(p.sector,'')
              AND COALESCE(q.cliente,'') = COALESCE(p.cliente,'')
              AND q.visitado_at = p.visitado_at
              AND q.id < p.id
          )
        RETURNING id`);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, eliminadas: r.rowCount }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // VENTAS HOY (caché v2)
  // VENTAS PENDIENTES: todos los documentos desde el día siguiente al corte del caché
  // hasta hoy. Reemplaza al viejo "solo hoy", que perdía días completos cada vez que la
  // regeneración nocturna se atrasaba o fallaba.
  if (urlPath === '/api/ventas-pendientes' && req.method === 'GET') {
    try {
      const out = await ventasPendientes(urlObj.searchParams.get('forzar') === '1');
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify(out));
    } catch(e) {
      // Ante cualquier fallo, devolver al menos el caché de hoy para no dejar la app sin datos
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ total: cache.documentos.length, documentos: cache.documentos, nc_documentos: cache.nc_documentos || [], degradado: true, error: e.message }));
    }
    return;
  }

  // ─── ESTADOS FINANCIEROS (PyG y Balance descargados de Contifico) ───────────────
  // El formato de Contifico es estable: fila de meses, columna A con el código jerárquico
  // de la cuenta, columna B con el nombre y una columna por mes. Se guarda el año completo
  // y cada carga nueva lo reemplaza, así subir el archivo de un mes actualiza todo.
  if (urlPath === '/api/finanzas/subir' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'No se encontró el archivo (campo "file")'})); return; }
      const wb = XLSX.read(archivo.buffer, { type:'buffer' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const filas = XLSX.utils.sheet_to_json(ws, { header:1, defval:null, raw:true });
      const txt = x => String(x==null?'':x).trim();

      // Tipo y periodo salen de las primeras filas del encabezado
      let titulo = '', periodo = '';
      for (let i = 0; i < Math.min(6, filas.length); i++) {
        (filas[i]||[]).forEach(c => {
          const t = txt(c);
          if (/estado de resultados|situaci[oó]n financiera/i.test(t)) titulo = t;
          if (/^(desde el|hasta el)/i.test(t)) periodo = t;
        });
      }
      const tipo = /situaci[oó]n financiera/i.test(titulo) ? 'balance' : 'pyg';
      const mAnio = /(\d{4})\s*$/.exec(periodo) || /(20\d{2})/.exec(periodo);
      const anio = mAnio ? parseInt(mAnio[1]) : nowEC().getFullYear();

      // Fila de meses
      const MESES_N = ['ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'];
      let filaMeses = -1, colIni = -1, meses = [];
      for (let i = 0; i < Math.min(15, filas.length); i++) {
        const f = filas[i] || [];
        const idx = f.findIndex(c => txt(c).toUpperCase() === 'ENERO');
        if (idx !== -1) {
          filaMeses = i; colIni = idx;
          for (let c = idx; c < f.length; c++) {
            const t = txt(f[c]).toUpperCase();
            if (MESES_N.includes(t)) meses.push(t.charAt(0) + t.slice(1).toLowerCase());
            else break;
          }
          break;
        }
      }
      if (filaMeses === -1) throw new Error('No se encontró la fila de meses (Enero, Febrero, ...) en el archivo');

      const num = v => { const n = parseFloat(String(v==null?'':v).replace(/[^0-9.\-]/g,'')); return isFinite(n) ? n : 0; };
      const cuentas = []; let resultado = null;
      for (let i = filaMeses + 1; i < filas.length; i++) {
        const f = filas[i]; if (!f) continue;
        const cod = txt(f[0]), nom = txt(f[1]);
        if (!nom) continue;
        const valores = meses.map((_,j) => num(f[colIni + j]));
        if (!cod) { resultado = { nombre: nom, valores }; continue; }
        cuentas.push({ codigo: cod, nombre: nom, nivel: cod.split('.').length, valores });
      }
      if (!cuentas.length) throw new Error('No se leyó ninguna cuenta del archivo');

      const datos = { tipo, anio, titulo, periodo, meses, cuentas, resultado };
      await pool.query(
        `INSERT INTO finanzas_reportes(tipo, anio, datos, archivo, actualizado_at) VALUES($1,$2,$3,$4,NOW())
         ON CONFLICT (tipo, anio) DO UPDATE SET datos=$3, archivo=$4, actualizado_at=NOW()`,
        [tipo, anio, JSON.stringify(datos), (archivo.filename||'').substring(0,290)]
      );
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, tipo, anio, cuentas: cuentas.length, meses: meses.length, titulo }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Diagnóstico de cartera: qué trae realmente el listado de documentos de Contifico
  if (urlPath === '/api/cartera/debug' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      // Por defecto una muestra corta: alcanza para ver la forma de los datos sin esperar
      const meses = parseInt(urlObj.searchParams.get('meses')) || 2;
      const maxPg = parseInt(urlObj.searchParams.get('paginas')) || 12;
      const hoyK = nowEC();
      const desdeD = new Date(hoyK); desdeD.setMonth(desdeD.getMonth() - meses);
      let url = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${fmtDateEC(desdeD)}&fecha_final=${fmtDateEC(hoyK)}&page_size=100`;
      let pg = 0;
      const stats = { docs:0, cli:0, fac:0, conSaldoCampo:0, saldoNull:0, saldoMayorCero:0,
        sumaSaldo:0, sumaTotalNoPagados:0, estados:{}, tipos:{}, campos:null, ejemplos:[] };
      while (url && pg < maxPg) {
        const r = await fetch(url, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        if (!r.ok) { stats.error = 'HTTP '+r.status; break; }
        const d = await r.json();
        (d.results || []).forEach(doc => {
          stats.docs++;
          if (!stats.campos) stats.campos = Object.keys(doc).sort();
          const t = String(doc.tipo_documento||'?');
          stats.tipos[t] = (stats.tipos[t]||0)+1;
          if (doc.tipo_registro !== 'CLI' || doc.anulado || noEsVenta(doc) || esNotaCredito(doc)) return;
          stats.cli++; stats.fac++;
          const est = String(doc.estado==null?'(null)':doc.estado);
          stats.estados[est] = (stats.estados[est]||0)+1;
          if (doc.saldo === undefined) return;
          stats.conSaldoCampo++;
          if (doc.saldo === null) { stats.saldoNull++; return; }
          const sal = parseFloat(doc.saldo)||0;
          if (sal > 0.01) { stats.saldoMayorCero++; stats.sumaSaldo += sal; }
          if (est !== 'P' && est !== 'C') stats.sumaTotalNoPagados += parseFloat(doc.total)||0;
          if (stats.ejemplos.length < 3 && sal > 0.01) stats.ejemplos.push({
            documento: doc.documento, tipo: doc.tipo_documento, fecha: doc.fecha_emision,
            estado: doc.estado, total: doc.total, saldo: doc.saldo,
            cliente: (doc.cliente && doc.cliente.razon_social) || '—',
            cobros: doc.cobros ? (Array.isArray(doc.cobros)? doc.cobros.length : 'obj') : 'sin campo'
          });
        });
        url = d.next || null; pg++;
      }
      stats.sumaSaldo = Math.round(stats.sumaSaldo*100)/100;
      stats.sumaTotalNoPagados = Math.round(stats.sumaTotalNoPagados*100)/100;
      stats.paginas = pg;
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify(stats, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // Qué versión está realmente desplegada. Sirve para saber si Railway tomó el último
  // push o sigue sirviendo un build anterior, sin tener que adivinar.
  if (urlPath === '/api/version' && req.method === 'GET') {
    try {
      const info = {};
      ['index.html','server.js','manifest.json'].forEach(f => {
        try {
          const st = fs.statSync(path.join(__dirname, f));
          info[f] = { modificado: new Date(st.mtime).toISOString(), bytes: st.size };
        } catch(e) { info[f] = 'no existe'; }
      });
      // Marcadores de funciones recientes: si dicen false, el archivo desplegado es viejo
      let idx = '';
      try { idx = fs.readFileSync(path.join(__dirname,'index.html'),'utf8'); } catch(e) {}
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({
        ok: true,
        arranque_servidor: new Date(Date.now() - Math.round(process.uptime()*1000)).toISOString(),
        contifico: CONTIFICO_ESTADO,
        uptime_minutos: Math.round(process.uptime()/60),
        archivos: info,
        tiene: {
          boton_imprimir_pedido: idx.includes('imprimirPedido'),
          flujo_de_caja: idx.includes('renderCaja'),
          panel_pyg: idx.includes('renderPyG'),
          boton_reiniciar_prefacturas: idx.includes('Reiniciar marcas de prefactura'),
          escalera_de_comision: idx.includes('escaleraAsesora'),
          nombre_comercial: idx.includes('comercialDe'),
          credito_sugerido: idx.includes('calcularCreditoSugerido'),
          rastreo_servientrega: idx.includes('urlRastreoGuia'),
          comportamiento_de_pago: idx.includes('badgePago'),
          panel_importaciones: idx.includes('renderImportaciones'),
          venta_por_marca_kpis: idx.includes('cardMarcasAsesora'),
          equipos_historicos: idx.includes('cargarHistoricosEquipo'),
          // Si sale true, el botón Configurar de los KPIs de asesoras TODAVÍA está
          boton_configurar_kpis_asesora: idx.includes('configurarKpiAsesora(\''),
          // Arreglo de la fecha del manifiesto (4 nov se guardaba como 11 abr).
          // Si sale false, el index.html desplegado es anterior al arreglo.
          fecha_manifiesto_corregida: idx.includes('moverManifiestoAFecha')
        }
      }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/cartera' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    // Nunca bloquear la respuesta: recorrer 12 meses de facturas toma minutos y dejaría el
    // panel colgado. Se dispara en segundo plano y el frontend reintenta.
    if (urlObj.searchParams.get('forzar') === '1' || !CARTERA.at) {
      sincronizarCartera().catch(e=>console.error(e));
    }
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok:true, sincronizando: CARTERA_EN_CURSO, ...CARTERA }));
    return;
  }

  // ─── FLUJO DE CAJA ──────────────────────────────────────────────────────────────
  if (urlPath === '/api/caja' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const hoyC = nowEC();
      const mk = String(urlObj.searchParams.get('mes') || (hoyC.getFullYear()+'-'+String(hoyC.getMonth()+1).padStart(2,'0')));
      const sal = await pool.query('SELECT * FROM caja_saldos WHERE mes_key=$1 ORDER BY tipo, orden, id', [mk]);
      const pag = await pool.query('SELECT * FROM caja_pagos WHERE mes_key=$1 ORDER BY dia, id', [mk]);
      const mes = await pool.query('SELECT DISTINCT mes_key FROM caja_pagos UNION SELECT DISTINCT mes_key FROM caja_saldos ORDER BY 1 DESC');
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, mes_key:mk, saldos:sal.rows, pagos:pag.rows, meses:mes.rows.map(x=>x.mes_key) }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/caja/saldo' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      if (b.id) await pool.query('UPDATE caja_saldos SET nombre=$1, monto=$2, actualizado_at=NOW() WHERE id=$3', [String(b.nombre||'').substring(0,190), parseFloat(b.monto)||0, b.id]);
      else await pool.query('INSERT INTO caja_saldos(mes_key,tipo,nombre,monto,orden) VALUES($1,$2,$3,$4,$5)',
        [b.mes_key, b.tipo==='cobro'?'cobro':'banco', String(b.nombre||'').substring(0,190), parseFloat(b.monto)||0, parseInt(b.orden)||0]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/caja/pago' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      if (b.id) {
        const campos = [], vals = []; let i = 1;
        ['dia','concepto','monto','fuente','pagado','recurrente'].forEach(k=>{
          if (b[k] !== undefined) {
            campos.push(k+'=$'+i);
            vals.push(k==='monto' ? (parseFloat(b[k])||0) : k==='dia' ? (parseInt(b[k])||1) : k==='pagado'||k==='recurrente' ? !!b[k] : String(b[k]||'').substring(0,290));
            i++;
          }
        });
        if (campos.length) { vals.push(b.id); await pool.query(`UPDATE caja_pagos SET ${campos.join(',')}, actualizado_at=NOW() WHERE id=$${i}`, vals); }
      } else {
        await pool.query('INSERT INTO caja_pagos(mes_key,dia,concepto,monto,fuente,pagado,recurrente) VALUES($1,$2,$3,$4,$5,$6,$7)',
          [b.mes_key, parseInt(b.dia)||1, String(b.concepto||'').substring(0,290), parseFloat(b.monto)||0, String(b.fuente||'').substring(0,110), !!b.pagado, !!b.recurrente]);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (/^\/api\/caja\/(pago|saldo)\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const partes = urlPath.split('/');
      const tabla = partes[3] === 'pago' ? 'caja_pagos' : 'caja_saldos';
      await pool.query(`DELETE FROM ${tabla} WHERE id=$1`, [parseInt(partes[4])]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Copiar el mes anterior: los pagos se traen sin marcar y los bancos con su último saldo,
  // que es lo que evita volver a teclear la misma lista cada mes.
  if (urlPath === '/api/caja/copiar' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      const mk = String(b.mes_key||'');
      const [a,m] = mk.split('-').map(Number);
      const prevD = new Date(a, m-2, 1);
      const prev = prevD.getFullYear()+'-'+String(prevD.getMonth()+1).padStart(2,'0');
      const yaP = await pool.query('SELECT COUNT(*)::int AS n FROM caja_pagos WHERE mes_key=$1', [mk]);
      const yaS = await pool.query('SELECT COUNT(*)::int AS n FROM caja_saldos WHERE mes_key=$1', [mk]);
      let pagos = 0, saldos = 0;
      if (yaP.rows[0].n === 0) {
        const r = await pool.query('INSERT INTO caja_pagos(mes_key,dia,concepto,monto,fuente,pagado,recurrente) SELECT $1,dia,concepto,monto,fuente,false,recurrente FROM caja_pagos WHERE mes_key=$2 RETURNING id', [mk, prev]);
        pagos = r.rowCount;
      }
      if (yaS.rows[0].n === 0) {
        const r = await pool.query('INSERT INTO caja_saldos(mes_key,tipo,nombre,monto,orden) SELECT $1,tipo,nombre,monto,orden FROM caja_saldos WHERE mes_key=$2 RETURNING id', [mk, prev]);
        saldos = r.rowCount;
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, desde:prev, pagos, saldos}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Ajustes simples clave/valor (reutilizable). Solo admin.
  if (urlPath === '/api/ajuste' && (req.method === 'GET' || req.method === 'POST')) {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      if (req.method === 'GET') {
        const clave = String(urlObj.searchParams.get('clave')||'');
        const valor = await getConfigApp(clave, null);
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, clave, valor}));
      } else {
        const b = await bodyJSON(req);
        await setConfigApp(String(b.clave||''), String(b.valor==null?'':b.valor));
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
      }
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/finanzas' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const tipo = String(urlObj.searchParams.get('tipo') || 'pyg');
      const anioQ = parseInt(urlObj.searchParams.get('anio')) || null;
      const r = anioQ
        ? await pool.query('SELECT * FROM finanzas_reportes WHERE tipo=$1 AND anio=$2', [tipo, anioQ])
        : await pool.query('SELECT * FROM finanzas_reportes WHERE tipo=$1 ORDER BY anio DESC LIMIT 1', [tipo]);
      const rAnios = await pool.query('SELECT anio FROM finanzas_reportes WHERE tipo=$1 ORDER BY anio DESC', [tipo]);
      if (!r.rows.length) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, vacio:true, anios: rAnios.rows.map(x=>x.anio)})); return; }
      const fila = r.rows[0];
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, anios: rAnios.rows.map(x=>x.anio), actualizado: fila.actualizado_at, archivo: fila.archivo, ...JSON.parse(fila.datos) }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // SUBIR EXCEL DE COSTOS (el inventario valorizado que se descarga de Contifico).
  // Detecta sola la columna de código y la de costo, sin importar el orden ni el nombre exacto.
  if (urlPath === '/api/costos/subir' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'No se encontró el archivo (campo "file")'})); return; }
      const wb = XLSX.read(archivo.buffer, { type:'buffer' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const filas = XLSX.utils.sheet_to_json(ws, { header:1, defval:null });
      const norm = x => String(x==null?'':x).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().trim();

      // Fila de encabezados: la primera que tenga algo parecido a "código"
      let fh = -1, encab = null;
      for (let i = 0; i < Math.min(25, filas.length); i++) {
        const f = (filas[i]||[]).map(norm);
        if (f.some(h => h === 'CODIGO' || h === 'COD' || h === 'SKU' || h.startsWith('CODIGO'))) { fh = i; encab = f; break; }
      }
      if (fh === -1) throw new Error('No se encontró una columna de Código en el Excel');

      const idxCod = encab.findIndex(h => h === 'CODIGO' || h === 'COD' || h === 'SKU' || h.startsWith('CODIGO'));
      const idxNom = encab.findIndex(h => h === 'PRODUCTO' || h === 'NOMBRE' || h.startsWith('DESCRIPCION'));
      // Costo unitario: preferir "costo unitario/promedio/prom"; nunca el costo total
      const cands = [];
      encab.forEach((h,i) => {
        if (!h || !h.includes('COSTO')) return;
        let score = 0;
        if (h.includes('UNIT')) score += 10;
        if (h.includes('PROM')) score += 8;
        if (h.includes('ULTIM')) score += 6;
        if (h === 'COSTO') score += 4;
        if (h.includes('TOTAL') || h.includes('VALOR')) score -= 12;
        cands.push({ i, h, score });
      });
      cands.sort((a,b) => b.score - a.score);
      const idxCosto = cands.length ? cands[0].i : -1;
      if (idxCosto === -1) throw new Error('No se encontró ninguna columna de Costo. Encabezados leídos: ' + encab.filter(Boolean).join(' | '));

      const vistos = {};
      for (let i = fh+1; i < filas.length; i++) {
        const f = filas[i];
        if (!f) continue;
        const cod = String(f[idxCod]==null?'':f[idxCod]).trim();
        if (!cod) continue;
        const costo = parseFloat(String(f[idxCosto]==null?'':f[idxCosto]).replace(/[^0-9.\-]/g,''));
        if (!isFinite(costo) || costo <= 0) continue;
        vistos[cod] = { costo, nombre: idxNom !== -1 ? String(f[idxNom]||'').trim() : '' };
      }
      const codigos = Object.keys(vistos);
      if (!codigos.length) throw new Error('No se leyó ningún costo mayor a cero. Columna usada: ' + (encab[idxCosto]||'?'));
      for (const cod of codigos) {
        await pool.query(
          `INSERT INTO producto_costos(codigo, nombre, costo, fuente, actualizado_at) VALUES($1,$2,$3,$4,NOW())
           ON CONFLICT (codigo) DO UPDATE SET nombre=$2, costo=$3, fuente=$4, actualizado_at=NOW()`,
          [cod, vistos[cod].nombre, vistos[cod].costo, 'Excel: ' + (encab[idxCosto]||'costo')]
        );
      }
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, cargados: codigos.length, columna_costo: encab[idxCosto], columna_codigo: encab[idxCod] }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // CATÁLOGO CON COSTOS — insumo del simulador de promociones (solo admin)
  if (urlPath === '/api/productos-costos' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    // Costos subidos por Excel (Contifico no los expone por API)
    const COSTOS = {}; let costosAt = null;
    try {
      const rc = await pool.query('SELECT codigo, costo, fuente, actualizado_at FROM producto_costos');
      rc.rows.forEach(x => { COSTOS[String(x.codigo).trim().toUpperCase()] = parseFloat(x.costo)||0; if (!costosAt || x.actualizado_at > costosAt) costosAt = x.actualizado_at; });
    } catch(e) {}
    const lista = Object.entries(catalogoProductos || {}).map(([id, p]) => ({
      id, codigo: p.codigo, nombre: p.nombre, marca: p.marca, categoria: p.categoria || '',
      costo: COSTOS[String(p.codigo||'').trim().toUpperCase()] || p.costo || 0,
      costo_campo: COSTOS[String(p.codigo||'').trim().toUpperCase()] ? 'excel' : (p.costo_campo || null),
      pvp1: p.pvp1 || 0, pvp2: p.pvp2 || 0, pvp3: p.pvp3 || 0, pvp4: p.pvp4 || 0,
      iva: p.iva, estado: p.estado || '', tipo: p.tipo || ''
    }));
    const conCosto = lista.filter(x => x.costo > 0).length;
    const campos = {};
    lista.forEach(x => { if (x.costo_campo) campos[x.costo_campo] = (campos[x.costo_campo]||0) + 1; });
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok:true, total: lista.length, con_costo: conCosto, campos_de_costo: campos, sincronizado: catalogoSyncedAt, costos_actualizado: costosAt, costos_cargados: Object.keys(COSTOS).length, productos: lista }));
    return;
  }

  // SONDEO: ficha cruda de un producto en Contifico, por todas las vías disponibles.
  // Sirve para descubrir cómo se llaman realmente los campos de costo y categoría.
  if (urlPath === '/api/producto-raw' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const q = String(urlObj.searchParams.get('codigo') || '').trim();
      const salida = {};
      const pedir = async (etiqueta, url) => {
        try {
          const r = await fetch(url, { headers:{'Authorization':API_KEY,'Accept':'application/json'} });
          const txt = await r.text();
          let d; try { d = JSON.parse(txt); } catch(e) { salida[etiqueta] = { http:r.status, crudo: txt.slice(0,300) }; return null; }
          const lista = Array.isArray(d) ? d : (d.results || (d.id ? [d] : []));
          salida[etiqueta] = { http:r.status, encontrados: lista.length, campos: lista.length ? Object.keys(lista[0]).sort() : [], ficha: lista[0] || null };
          return lista[0] || null;
        } catch(e) { salida[etiqueta] = { error: e.message }; return null; }
      };
      const enV2 = await pedir('v2_lista', `https://api.contifico.com/sistema/api/v2/producto/?codigo=${encodeURIComponent(q)}&page_size=3`);
      await pedir('v1_lista', `https://api.contifico.com/sistema/api/v1/producto/?codigo=${encodeURIComponent(q)}&page_size=3`);
      // El detalle por id suele traer bastante más que el listado
      const pid = enV2 && enV2.id;
      if (pid) {
        await pedir('v1_detalle', `https://api.contifico.com/sistema/api/v1/producto/${pid}/`);
        await pedir('v2_detalle', `https://api.contifico.com/sistema/api/v2/producto/${pid}/`);
      }
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, codigo:q, resultados: salida }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/ventas-hoy' && req.method === 'GET') {
    // Si el caché tiene más de 2 minutos, refrescarlo antes de responder: es una consulta
    // corta y garantiza que una factura recién emitida se vea al abrir el panel.
    const edad = cache.ultima_sync ? (Date.now() - new Date(cache.ultima_sync).getTime()) : Infinity;
    if (edad > 2 * 60 * 1000 && !cache.sincronizando) {
      try { await sincronizarHoy(); } catch(e) { console.error('sync hoy on-demand:', e.message); }
    }
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ total: cache.documentos.length, ultima_sync: cache.ultima_sync, sincronizando: cache.sincronizando, documentos: cache.documentos, nc_documentos: cache.nc_documentos || [] }));
    return;
  }

  // VENTAS DE UNA FECHA ESPECÍFICA (histórico, hasta 1 semana atrás) — consulta directa
  // a Contifico igual que sincronizarHoy() pero para cualquier día solicitado. No usa el
  // caché de "hoy" porque ese se sobreescribe constantemente; cada llamada aquí trae el
  // detalle real de facturas de ese día puntual.
  if (urlPath === '/api/ventas-fecha' && req.method === 'GET') {
    try {
      const fechaParam = urlObj.searchParams.get('fecha'); // YYYY-MM-DD
      if(!fechaParam){
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:'fecha es requerida (YYYY-MM-DD)'}));
        return;
      }

      // 1) Intentar leer desde la BD (historial guardado por sincronizarHoy cada hora) —
      // instantáneo y disponible para cualquier día ya sincronizado, sin pegarle a Contifico.
      const rDb = await pool.query(
        `SELECT documento_id, documento, cliente_nombre, vendedor_nombre, subtotal, total
         FROM facturas_detalle WHERE fecha=$1 ORDER BY id ASC`,
        [fechaParam]
      );

      if(rDb.rows.length > 0){
        const documentos = rDb.rows.map(row => ({
          id: row.documento_id,
          documento: row.documento,
          cliente_nombre: row.cliente_nombre,
          vendedor: { razon_social: row.vendedor_nombre },
          subtotal: parseFloat(row.subtotal),
          total: parseFloat(row.total)
        }));
        res.writeHead(200,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ fecha: fechaParam, total: documentos.length, documentos, fuente: 'bd' }));
        return;
      }

      // 2) Fallback: no hay nada guardado en la BD para ese día (ej. antes de implementar
      // este historial, o un día que el servidor estuvo caído) — consultar Contifico en vivo.
      const [y,m,d] = fechaParam.split('-');
      const fechaEC = `${d}/${m}/${y}`; // formato que usa Contifico (igual que fmtDateEC)
      const url = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${fechaEC}&fecha_final=${fechaEC}&page_size=100`;
      let todos = [];
      let nextUrl = url;
      let paginas = 0;
      while (nextUrl && paginas < 20) {
        const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        const data = await resp.json();
        todos = todos.concat(data.results || []);
        nextUrl = data.next || null;
        paginas++;
      }
      const clientes = todos.filter(doc => doc.tipo_registro === 'CLI' && !doc.anulado && !esNotaCredito(doc) && !noEsVenta(doc));
      clientes.forEach(doc => {
        doc.cliente_nombre = doc.cliente?.razon_social || doc.cliente?.nombre_comercial || doc.persona_id || '—';
      });
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ fecha: fechaParam, total: clientes.length, documentos: clientes, fuente: 'contifico' }));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error: e.message}));
    }
    return;
  }

  // BACKFILL: rellena facturas_detalle con el histórico de los últimos N días (por defecto 7)
  // consultando Contifico día por día. Se usa una sola vez para poblar los días anteriores
  // a que este historial existiera; después de eso sincronizarHoy() lo mantiene solo.
  if (urlPath === '/api/facturas-backfill' && req.method === 'GET') {
    try {
      const dias = parseInt(urlObj.searchParams.get('dias')) || 7;
      const resultado = [];
      const hoy = nowEC();
      for (let i = 0; i < dias; i++) {
        const d = new Date(hoy);
        d.setDate(d.getDate() - i);
        const fechaEC = fmtDateEC(d); // DD/MM/YYYY
        const fechaSQL = `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;

        const url = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${fechaEC}&fecha_final=${fechaEC}&page_size=100`;
        let todos = [];
        let nextUrl = url;
        let paginas = 0;
        while (nextUrl && paginas < 20) {
          const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
          const data = await resp.json();
          todos = todos.concat(data.results || []);
          nextUrl = data.next || null;
          paginas++;
        }
        const clientes = todos.filter(doc => doc.tipo_registro === 'CLI' && !doc.anulado && !esNotaCredito(doc) && !noEsVenta(doc));

        for (const doc of clientes) {
          const cliNom = doc.cliente?.razon_social || doc.cliente?.nombre_comercial || doc.persona_id || '—';
          const vendNom = doc.vendedor?.razon_social || doc.vendedor?.nombre || 'Sin asignar';
          await pool.query(
            `INSERT INTO facturas_detalle(documento_id, fecha, documento, cliente_nombre, vendedor_nombre, subtotal, total, cedula_ruc)
             VALUES($1,$2,$3,$4,$5,$6,$7,$8)
             ON CONFLICT (documento_id, fecha) DO UPDATE SET
               documento=$3, cliente_nombre=$4, vendedor_nombre=$5, subtotal=$6, total=$7, cedula_ruc=$8, actualizado_at=NOW()`,
            [
              String(doc.id || doc.documento),
              fechaSQL,
              doc.documento || '',
              cliNom,
              vendNom,
              parseFloat(doc.subtotal || (doc.total/1.15) || 0),
              parseFloat(doc.total || 0),
              String(doc.cliente?.cedula || doc.cliente?.ruc || doc.cliente?.identificacion || '').replace(/\D/g,'') || null
            ]
          );
        }
        resultado.push({ fecha: fechaSQL, facturas: clientes.length });
      }
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true, dias_procesados: resultado }));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error: e.message}));
    }
    return;
  }

  // VENTAS POR DÍA DE UN MES (para gráfico de líneas día 1 al último día del mes,
  // o hasta hoy si es el mes en curso). Acepta ?anio= y ?mes= opcionales; por defecto
  // usa el mes/año actuales del servidor (comportamiento original).
  // Lee de DATA_CACHE (ya mantenido por fusionarMesActualEnCache cada 15 min) — instantáneo,
  // sin pegarle a Contifico en vivo cada vez que alguien abre la pestaña Facturas.
  if (urlPath === '/api/ventas-mes-actual' && req.method === 'GET') {
    try {
      const ahora = nowEC();
      const anio = parseInt(urlObj.searchParams.get('anio')) || ahora.getFullYear();
      const mes = parseInt(urlObj.searchParams.get('mes')) || (ahora.getMonth() + 1); // 1-indexed, igual que frecuencia_dia
      const porDia = {}; // { dia: {total, subtotal} }
      const FUENTE = await dataCompleta();   // misma fuente única que /data.json
      Object.values(FUENTE||{}).forEach(clientes => {
        (clientes||[]).forEach(cli => {
          (cli.frecuencia_dia||[]).forEach(f => {
            if (f.anio !== anio || f.mes !== mes) return;
            if (!porDia[f.dia]) porDia[f.dia] = { total: 0, subtotal: 0 };
            porDia[f.dia].total += f.total;
            porDia[f.dia].subtotal += f.subtotal;
          });
        });
      });
      // Ya no hay nada que sumar aparte: dataCompleta() incluye el tramo pendiente.
      const diasArr = Object.keys(porDia).map(d=>parseInt(d)).sort((a,b)=>a-b).map(d=>({
        dia: d,
        total: Math.round(porDia[d].total*100)/100,
        subtotal: Math.round(porDia[d].subtotal*100)/100
      }));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ anio, mes, dias: diasArr }));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error: e.message}));
    }
    return;
  }

  // VENTAS POR DÍA POR MARCA (sin IVA) — sirve del caché precalculado
  if (urlPath === '/api/ventas-dia-marca' && req.method === 'GET') {
    try {
      const ahora = nowEC();
      const anio = parseInt(urlObj.searchParams.get('anio')) || ahora.getFullYear();
      const mes = parseInt(urlObj.searchParams.get('mes')) || (ahora.getMonth() + 1);
      const cacheKey = anio + '-' + mes;
      const esMesActual = (anio === ahora.getFullYear() && mes === ahora.getMonth() + 1);
      const hit = global._vdmCache[cacheKey];
      if (hit) {
        // Refrescar en segundo plano si está viejo (10 min mes actual, 6 h meses cerrados)
        const ttl = esMesActual ? 10 * 60 * 1000 : 6 * 60 * 60 * 1000;
        if (Date.now() - hit.ts > ttl) calcularVentasDiaMarca(anio, mes);
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(hit.data)); return;
      }
      calcularVentasDiaMarca(anio, mes);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:false, pending:true }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // SYNC MANUAL
  if (urlPath === '/api/sync' && req.method === 'GET') {
    sincronizarHoy().catch(e => console.error(e));
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({msg:'Sync iniciado', ultima_sync: cache.ultima_sync}));
    return;
  }

  // TEST V2
  if (urlPath === '/api/test-v2' && req.method === 'GET') {
    try {
      const now = nowEC();
      const testFecha = fmtDateEC(now);
      const testUrl = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${testFecha}&fecha_final=${testFecha}`;
      console.log('Testing v2:', testUrl);
      const inicio = Date.now();
      const response = await fetch(testUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      const tiempo = Date.now() - inicio;
      const texto = await response.text();
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ url_probada: testUrl, status: response.status, tiempo_ms: tiempo, tiempo_seg: (tiempo/1000).toFixed(1)+'s', respuesta_preview: texto.substring(0,500) }));
    } catch(e) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // CHAT
  if (urlPath === '/api/chat' && req.method === 'POST') {
    try {
      const body = await bodyJSON(req);
      const ANTHROPIC_KEY = process.env.ANTHROPIC_API_KEY;
      if (!ANTHROPIC_KEY) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:'Sin API Key'})); return; }
      const response = await fetch('https://api.anthropic.com/v1/messages', {
        method:'POST',
        headers:{'Content-Type':'application/json','x-api-key':ANTHROPIC_KEY,'anthropic-version':'2023-06-01'},
        body:JSON.stringify({model:'claude-haiku-4-5-20251001',max_tokens:1024,system:body.system||'',messages:body.messages||[]})
      });
      const data = await response.json();
      res.writeHead(response.status,{'Content-Type':'application/json'}); res.end(JSON.stringify(data));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // CATÁLOGO PRODUCTOS
  if (urlPath === '/api/productos-catalogo' && req.method === 'GET') {
    const porNombre = {};
    Object.values(catalogoProductos).forEach(p => { if(p.nombre && p.marca) porNombre[p.nombre] = p.marca; });
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ por_id: catalogoProductos, por_nombre: porNombre, total: Object.keys(catalogoProductos).length, synced_at: catalogoSyncedAt }));
    return;
  }

  // SYNC CATÁLOGO MANUAL
  if (urlPath === '/api/sync-catalogo' && req.method === 'GET') {
    sincronizarCatalogo().catch(e => console.error(e));
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ msg: 'Sync iniciado', total: Object.keys(catalogoProductos).length, synced_at: catalogoSyncedAt }));
    return;
  }

  // DIAGNÓSTICO DE TOTALES vs CONTIFICO
  if (urlPath === '/api/diagnostico-ventas' && req.method === 'GET') {
    try {
      const fi = urlObj.searchParams.get('desde') || '01/01/2026';
      const ff = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());
      let totalCLI=0, totalNC=0, totalFernando=0, totalAnulado=0;
      let countCLI=0, countNC=0, countFernando=0, countAnulado=0;
      let nextUrl = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${fi}&fecha_final=${ff}&page_size=100`;
      let paginas=0;
      while(nextUrl && paginas<200){
        const resp = await fetch(nextUrl, { headers:{'Authorization':API_KEY,'Accept':'application/json'} });
        const data = await resp.json();
        (data.results||[]).forEach(d=>{
          const total = parseFloat(d.total||0);
          if(d.anulado){ totalAnulado+=total; countAnulado++; return; }
          if(d.tipo_registro==='CLI'){
            const vend = d.vendedor?.razon_social||'';
            if(vend.includes('Fernando')||vend.includes('Espíndola')||vend.includes('Espindola')){
              totalFernando+=total; countFernando++;
            } else {
              totalCLI+=total; countCLI++;
            }
          } else if(esNotaCredito(d)||d.tipo_registro==='NC'){
            totalNC+=total; countNC++;
          }
        });
        nextUrl=data.next||null; paginas++;
      }
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({
        periodo: `${fi} → ${ff}`,
        ventas_clientes: {total: Math.round(totalCLI*100)/100, facturas: countCLI},
        ventas_fernando: {total: Math.round(totalFernando*100)/100, facturas: countFernando},
        notas_credito:   {total: Math.round(totalNC*100)/100, docs: countNC},
        anulados:        {total: Math.round(totalAnulado*100)/100, docs: countAnulado},
        neto_esperado:   Math.round((totalCLI)*100)/100
      },null,2));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error:e.message}));
    }
    return;
  }

  // COMPARADOR DE DIAGNÓSTICO: app vs Contifico por vendedora/mes, clienta por clienta
  // ─── CUADRE CONTIFICO: explica documento por documento cualquier diferencia ───
  if (urlPath === '/api/cuadre' && req.method === 'GET') {
    try {
      const anioC = parseInt(urlObj.searchParams.get('anio')) || nowEC().getFullYear();
      const mesC = parseInt(urlObj.searchParams.get('mes')) || (nowEC().getMonth() + 1);
      const mmC = String(mesC).padStart(2,'0');
      const hoyEC = nowEC();
      const esMesActual = (anioC === hoyEC.getFullYear() && mesC === (hoyEC.getMonth()+1));
      const ultC = esMesActual ? hoyEC.getDate() : new Date(anioC, mesC, 0).getDate();
      const desdeC = `01/${mmC}/${anioC}`;
      const hastaC = `${String(ultC).padStart(2,'0')}/${mmC}/${anioC}`;

      const razones = {};
      const add = (k, doc, monto) => {
        if (!razones[k]) razones[k] = { docs: 0, total: 0, ejemplos: [] };
        razones[k].docs++; razones[k].total += monto;
        if (razones[k].ejemplos.length < 20) razones[k].ejemplos.push({ doc: doc.documento, tipo: doc.tipo_documento, fecha: doc.fecha_emision, cliente: (doc.cliente && (doc.cliente.razon_social||doc.cliente.nombre_comercial)) || '—', identificacion: (doc.cliente && (doc.cliente.ruc||doc.cliente.cedula)) || '', vendedor: (doc.vendedor && doc.vendedor.razon_social) || null, total: Math.round(parseFloat(doc.total||0)*100)/100 });
      };

      let nC = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desdeC}&fecha_final=${hastaC}&page_size=100`;
      let pgC = 0; const vistosC = new Set();
      let contTotal = 0, contFac = 0, contNC = 0, brutoFac = 0, subFac = 0, brutoNC = 0, subNC = 0;
      let aceptTotal = 0, aceptSub = 0, aceptDocs = 0;
      while (nC && pgC < 200) {
        const rC = await fetch(nC, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        if (!rC.ok) { razones['error_api'] = { docs:0, total:0, ejemplos:[{ doc:'HTTP '+rC.status }] }; break; }
        const dC = await rC.json();
        (dC.results || []).forEach(d => {
          const tot = parseFloat(d.total || 0);
          const sub = parseFloat(d.subtotal || 0);
          const esNC = esNotaCredito(d);
          // Panorama de lo que hay en Contifico (facturas vivas)
          if (d.tipo_registro === 'CLI' && !noEsVenta(d) && !d.anulado) {
            contTotal++;
            if (esNC) { contNC++; brutoNC += tot; subNC += sub; } else { contFac++; brutoFac += tot; subFac += sub; }
          }
          // Ahora, las mismas reglas del pipeline, anotando por qué se descarta
          if (d.tipo_registro !== 'CLI') return add('proveedor_o_no_cliente', d, tot);
          if (d.anulado) return add('anulado', d, tot);
          if (noEsVenta(d)) return add(String(d.tipo_documento||'').toUpperCase()==='DAC' ? 'anticipo_de_cliente' : 'cotizacion_proforma_o_prefactura', d, tot);
          if (!d.vendedor && !d.vendedor_id && !d.vendedor_identificacion) return add('SIN_VENDEDOR_ASIGNADO', d, tot);
          const idCli = String((d.cliente && (d.cliente.ruc || d.cliente.cedula)) || '').trim();
          if (idCli === '1793143660001') return add('autoconsumo_cosetika', d, tot);
          const dk = d.id || d.documento;
          if (vistosC.has(dk)) return add('duplicado_en_paginacion', d, tot);
          vistosC.add(dk);
          const cid = (d.cliente && d.cliente.id) ? d.cliente.id : d.persona_id;
          if (!cid) return add('SIN_ID_DE_CLIENTE', d, tot);
          if (tot === 0) return add('total_cero', d, tot);
          const sg = esNC ? -1 : 1;
          aceptDocs++; aceptTotal += sg * tot; aceptSub += sg * sub;
        });
        nC = dC.next || null; pgC++;
      }

      // Lado app: exactamente lo que recibe el navegador (caché + tramo pendiente fusionado)
      let appSub = 0, appTot = 0, appCompras = 0;
      const FUENTE_APP = await dataCompleta();
      Object.values(FUENTE_APP || {}).forEach(clientes => {
        (clientes || []).forEach(c => {
          (c.frecuencia || []).forEach(f => {
            if (f.mes !== mesC) return;
            if (f.anio && f.anio !== anioC) return;
            appSub += (f.subtotal || 0); appTot += (f.total || 0); appCompras += (f.compras || 0);
          });
        });
      });

      const r2 = x => Math.round(x*100)/100;
      Object.keys(razones).forEach(k => { razones[k].total = r2(razones[k].total); });
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({
        ok: true, rango: { desde: desdeC, hasta: hastaC }, paginas_leidas: pgC,
        contifico_vivo: { facturas: contFac, notas_credito: contNC, documentos: contTotal,
          total_facturas_con_iva: r2(brutoFac), subtotal_facturas: r2(subFac),
          total_nc_con_iva: r2(brutoNC), subtotal_nc: r2(subNC),
          neto_con_iva: r2(brutoFac - brutoNC), neto_subtotal: r2(subFac - subNC) },
        pipeline_app: { documentos_aceptados: aceptDocs, neto_con_iva: r2(aceptTotal), neto_subtotal: r2(aceptSub) },
        lo_que_ve_la_app: { subtotal: r2(appSub), total_con_iva: r2(appTot), facturas: appCompras,
          ultimo_dia_en_cache: (function(){ const u = ultimoDiaEnCache(); return u ? fmtDateEC(u) : null; })() },
        diferencia_pipeline_vs_contifico: { con_iva: r2(aceptTotal - (brutoFac - brutoNC)), subtotal: r2(aceptSub - (subFac - subNC)) },
        DIFERENCIA_APP_VS_CONTIFICO: { subtotal: r2(appSub - (subFac - subNC)), con_iva: r2(appTot - (brutoFac - brutoNC - 0)), facturas: appCompras - contFac },
        cuadrado: Math.abs(appSub - (subFac - subNC)) < 0.5,
        descartados_por_razon: razones
      }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false, error:e.message})); }
    return;
  }

  if (urlPath === '/api/debug-vendedora-mes' && req.method === 'GET') {
    try {
      const vendQ = (urlObj.searchParams.get('vendedora') || 'Liseth').toUpperCase();
      const anioQ = parseInt(urlObj.searchParams.get('anio')) || nowEC().getFullYear();
      const mesQ = parseInt(urlObj.searchParams.get('mes')) || (nowEC().getMonth() + 1);
      const mmQ = String(mesQ).padStart(2,'0');
      const ultQ = new Date(anioQ, mesQ, 0).getDate();
      // 1. Lado Contifico: todos los documentos del mes de esa vendedora
      const liveCli = {}; const docsVend = [];
      const vistosQ = new Set();
      let nextQ = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=01/${mmQ}/${anioQ}&fecha_final=${String(ultQ).padStart(2,'0')}/${mmQ}/${anioQ}&page_size=100`;
      let pagsQ = 0;
      while (nextQ && pagsQ < 60) {
        const respQ = await fetch(nextQ, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        if (!respQ.ok) break;
        const dataQ = await respQ.json();
        (dataQ.results || []).forEach(d => {
          if (d.tipo_registro !== 'CLI') return;
          if (noEsVenta(d)) return;
          if (String(d.cliente?.ruc || d.cliente?.cedula || '').trim() === '1793143660001') return;
          const vN = String(d.vendedor?.razon_social || '').toUpperCase();
          if (!vN.includes(vendQ)) return;
          const dk = d.id || d.documento;
          if (vistosQ.has(dk)) return; vistosQ.add(dk);
          const signoQ = esNotaCredito(d) ? -1 : 1;
          const subQ = signoQ * parseFloat(d.subtotal || 0);
          const cliN = (d.cliente && (d.cliente.razon_social || d.cliente.nombre_comercial)) || '—';
          docsVend.push({ doc: d.documento, tipo: d.tipo_documento, fecha: d.fecha_emision, cliente: cliN, subtotal: Math.round(subQ*100)/100, anulado: !!d.anulado, estado: d.estado, autorizado_sri: d.autorizado_sri, firmado: d.firmado, electronico: d.electronico });
          if (d.anulado) return; // los anulados se listan arriba pero no suman
          if (!liveCli[cliN]) liveCli[cliN] = 0;
          liveCli[cliN] += subQ;
        });
        nextQ = dataQ.next || null;
        pagsQ++;
      }
      // 2. Lado app: DATA_CACHE de esa vendedora, frecuencia del mes (filtro tolerante, igual que los gráficos)
      const appCli = {};
      Object.entries(DATA_CACHE || {}).forEach(([vend, clientes]) => {
        if (!String(vend).toUpperCase().includes(vendQ)) return;
        (clientes || []).forEach(c => {
          (c.frecuencia || []).forEach(f => {
            if (f.mes !== mesQ) return;
            if (f.anio && f.anio !== anioQ) return;
            appCli[c.nombre] = (appCli[c.nombre] || 0) + (f.subtotal || 0);
          });
        });
      });
      // 3. Diferencias por clienta
      const nombres = new Set([...Object.keys(liveCli), ...Object.keys(appCli)]);
      const difs = [];
      nombres.forEach(n => {
        const lv = Math.round((liveCli[n] || 0)*100)/100;
        const ap = Math.round((appCli[n] || 0)*100)/100;
        if (Math.abs(lv - ap) > 0.5) difs.push({ cliente: n, contifico: lv, app: ap, diferencia: Math.round((ap - lv)*100)/100 });
      });
      difs.sort((a,b) => Math.abs(b.diferencia) - Math.abs(a.diferencia));
      const totLive = Math.round(Object.values(liveCli).reduce((a,b)=>a+b,0)*100)/100;
      const totApp = Math.round(Object.values(appCli).reduce((a,b)=>a+b,0)*100)/100;
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, vendedora: vendQ, mes: `${anioQ}-${mmQ}`,
        total_contifico: totLive, total_app: totApp, diferencia_total: Math.round((totApp-totLive)*100)/100,
        clientas_con_diferencia: difs,
        total_docs_validos: docsVend.filter(d=>!d.anulado).length,
        docs_sin_autorizacion_sri: docsVend.filter(d=>!d.anulado && d.autorizado_sri === false),
        docs_anulados_del_mes: docsVend.filter(d=>d.anulado),
        docs_del_mes: docsVend.filter(d=>!d.anulado).sort((a,b)=>String(a.doc).localeCompare(String(b.doc))).map(d=>`${d.doc} · ${d.fecha} · ${d.cliente} · $${d.subtotal}${d.tipo!=='FAC'?' ('+d.tipo+')':''}${d.autorizado_sri===false?' (SIN AUT. SRI)':''}`) }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // DIAGNÓSTICO: sondear rutas de la API de Contifico que podrían exponer el token del POS
  if (urlPath === '/api/debug-contifico-pos' && req.method === 'GET') {
    try {
      const rutas = ['pos/', 'caja/', 'punto-venta/', 'punto_venta/', 'puntoventa/', 'punto-emision/', 'establecimiento/', 'empresa/', 'configuracion/'];
      const resultados = {};
      for (const ruta of rutas) {
        try {
          const rr = await fetch('https://api.contifico.com/sistema/api/v1/' + ruta, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
          const texto = await rr.text();
          resultados[ruta] = { status: rr.status, body: texto.substring(0, 600) };
        } catch(e) { resultados[ruta] = { error: e.message }; }
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(resultados, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // REGENERAR DATA.JSON
  if (urlPath === '/api/regenerar-data' && req.method === 'GET') {
    const desdeParam = urlObj.searchParams.get('desde');
    const anioActual = nowEC().getFullYear();
    const fi = desdeParam || '01/01/2022';
    const ff = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());
    // El rango solicitado empieza en el año en curso (o después) → fusión segura, no toca
    // años anteriores. Si el rango pedido incluye años anteriores (ej. desde 2025), se
    // interpreta como intención deliberada de corregir histórico y se reemplaza todo el rango.
    // Siempre reemplazo completo — la fusión parcial quedó desactivada por duplicar datos
    const usarSoloAnioActual = false;
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({
      msg: usarSoloAnioActual
        ? `Regenerando año ${anioActual} (${fi} al ${ff}) — años anteriores no se tocan`
        : `Regenerando data.json del ${fi} al ${ff} (rango completo, reemplaza todo)`,
      ok: true
    }));
    generarDataJson(fi, ff).then(async data => {
      regenerandoEnProceso = true;
      if (usarSoloAnioActual && DATA_CACHE && Object.keys(DATA_CACHE).length > 0) {
        await fusionarAnioActualEnCache(anioActual, data);
        await guardarDataEnDB(DATA_CACHE);
        try { fs.writeFileSync(path.join(__dirname, 'data.json'), JSON.stringify(DATA_CACHE, null, 2)); } catch(e) {}
        console.log(`✓ Regeneración (solo año ${anioActual}) completada — años anteriores intactos`);
      } else {
        if (!Object.keys(data||{}).length && DATA_CACHE && Object.keys(DATA_CACHE).length) {
          console.error('Regeneración devolvió vacío: NO se guarda encima del histórico bueno');
          regenerandoEnProceso = false; return;
        }
        await guardarDataEnDB(data);
        try { fs.writeFileSync(path.join(__dirname, 'data.json'), JSON.stringify(data, null, 2)); } catch(e) {}
        console.log('✓ Regeneración completa (rango total) completada: ' + Object.keys(data).length + ' vendedoras');
      }
      regenerandoEnProceso = false;
    }).catch(e => { console.error('Error regenerar:', e.message); regenerandoEnProceso = false; });
    return;
  }

  // DATA.JSON desde caché en memoria (PostgreSQL)
  if (urlPath === '/data.json') {
    const completo = await dataCompleta();
    const cuerpo = JSON.stringify(completo || {});
    // Comprimir: el histórico son varios MB de JSON y el gzip lo reduce cerca de diez veces,
    // que es la mayor parte del tiempo de espera al abrir la app desde el móvil.
    if (/gzip/.test(req.headers['accept-encoding'] || '')) {
      zlib.gzip(cuerpo, (err, buf) => {
        if (err) { res.writeHead(200, {'Content-Type':'application/json'}); res.end(cuerpo); return; }
        res.writeHead(200, {'Content-Type':'application/json', 'Content-Encoding':'gzip', 'Vary':'Accept-Encoding'});
        res.end(buf);
      });
    } else {
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(cuerpo);
    }
    return;
  }

  // VER VENDEDORES EN CONTIFICO
  if (urlPath === '/api/ver-vendedores' && req.method === 'GET') {
    try {
      const desde = urlObj.searchParams.get('desde') || '01/01/2026';
      const hasta = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());
      const url = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desde}&fecha_final=${hasta}&page_size=100`;
      const resp = await fetch(url, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      const data = await resp.json();
      const vendedores = {};
      (data.results||[]).filter(d=>d.tipo_registro==='CLI'&&!d.anulado&&!esNotaCredito(d)).forEach(d=>{
        const vNom = d.vendedor?.razon_social || 'SIN VENDEDOR';
        if(!vendedores[vNom]) vendedores[vNom]={facturas:0,total:0};
        vendedores[vNom].facturas++;
        vendedores[vNom].total+=parseFloat(d.total||0);
      });
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({periodo:`${desde}→${hasta}`,vendedores},null,2));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error:e.message}));
    }
    return;
  }

  // VER DESCRIPCIÓN DE FACTURAS DE FERNANDO A ASESORAS
  if (urlPath === '/api/ver-facturas-fernando-desc' && req.method === 'GET') {
    try {
      const desde = urlObj.searchParams.get('desde') || '01/01/2026';
      const hasta = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());
      let encontrados = [];
      let nextUrl = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desde}&fecha_final=${hasta}&page_size=100`;
      let paginas = 0;
      while(nextUrl && paginas < 10) {
        const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        const data = await resp.json();
        const filtrados = (data.results||[]).filter(d => {
          const vendNom = (d.vendedor?.razon_social || '').toLowerCase();
          return vendNom.includes('fernando') && d.tipo_registro === 'CLI' && !d.anulado;
        }).map(d => ({
          documento: d.documento,
          tipo_doc: d.tipo_documento,
          fecha: d.fecha_emision,
          cliente: d.cliente?.razon_social,
          descripcion: d.descripcion,
          referencia: d.referencia,
          total: d.total,
          detalles: (d.detalles||[]).map(det=>det.producto_nombre)
        }));
        encontrados = encontrados.concat(filtrados);
        nextUrl = data.next || null;
        paginas++;
      }
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ total: encontrados.length, encontrados }, null, 2));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error: e.message}));
    }
    return;
  }

  // VER FACTURAS DE UN VENDEDOR A UN CLIENTE ESPECÍFICO (rápido, usa caché)
  if (urlPath === '/api/ver-facturas-fernando-daniela' && req.method === 'GET') {
    try {
      const clientes = DATA_CACHE['Fernando Espíndola'] || [];
      const daniela = clientes.find(c => c.nombre.includes('Daniela Villegas'));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({
        encontrado: !!daniela,
        detalle: daniela || null
      }, null, 2));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error:e.message}));
    }
    return;
  }

  // BUSCAR DOCUMENTO EXACTO POR NÚMERO (diagnóstico puntual)
  if (urlPath === '/api/ver-documento' && req.method === 'GET') {
    try {
      const numDoc = urlObj.searchParams.get('numero') || '';
      const desde = urlObj.searchParams.get('desde') || '01/06/2026';
      const hasta = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());
      let encontrados = [];
      let nextUrl = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desde}&fecha_final=${hasta}&page_size=100`;
      let paginas = 0;
      while(nextUrl && paginas < 50) {
        const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        const data = await resp.json();
        const filtrados = (data.results||[]).filter(d => (d.documento||'').includes(numDoc));
        encontrados = encontrados.concat(filtrados.map(d => ({
          documento: d.documento,
          tipo_doc: d.tipo_documento,
          cliente: d.cliente?.razon_social,
          anulado: d.anulado,
          total: d.total,
          subtotal: d.subtotal,
          subtotal_0: d.subtotal_0,
          subtotal_12: d.subtotal_12,
          subtotal_15: d.subtotal_15,
          iva: d.iva,
          descuento: d.descuento,
          detalles: (d.detalles||[]).map(det=>({
            producto: det.producto_nombre,
            cantidad: det.cantidad,
            precio: det.precio,
            porcentaje_iva: det.porcentaje_iva,
            base_gravable: det.base_gravable,
            base_cero: det.base_cero,
            base_no_objeto: det.base_no_objeto
          })),
          campos_raiz_disponibles: Object.keys(d)
        })));
        nextUrl = data.next || null;
        paginas++;
        if(encontrados.length>0 && paginas>5) break; // ya encontramos, no seguir innecesariamente
      }
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ numero: numDoc, paginas_revisadas: paginas, encontrados }, null, 2));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error: e.message}));
    }
    return;
  }

  // DIAGNÓSTICO TEMPORAL: comparar totales/conteos del dashboard vs Contifico para un rango
  if (urlPath === '/api/diagnostico-mes' && req.method === 'GET') {
    try {
      const desde = urlObj.searchParams.get('desde') || '01/06/2026';
      const hasta = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());
      let todos = [];
      let nextUrl = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desde}&fecha_final=${hasta}&page_size=100`;
      let paginas = 0;
      while (nextUrl && paginas < 500) {
        const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        if (!resp.ok) break;
        const data = await resp.json();
        todos = todos.concat(data.results || []);
        nextUrl = data.next || null;
        paginas++;
      }

      const porTipo = {}; // conteo y suma cruda por tipo_documento, sin filtrar nada
      let totalAnulados = 0, sumaAnulados = 0;
      todos.forEach(d => {
        const t = d.tipo_documento || '—';
        if (!porTipo[t]) porTipo[t] = { count: 0, total: 0, subtotal: 0 };
        porTipo[t].count++;
        porTipo[t].total += parseFloat(d.total || 0);
        porTipo[t].subtotal += parseFloat(d.subtotal || d.subtotal_12 || 0);
        if (d.anulado) { totalAnulados++; sumaAnulados += parseFloat(d.total||0); }
      });

      // Aplicar EXACTAMENTE el mismo filtro que generarDataJson
      const documentosVistos = new Set();
      let duplicados = 0;
      let sinVendedor = 0, sumaSinVendedor = 0;
      let cosetikaExcluidos = 0, sumaCosetika = 0;
      let usaronFallbackSubtotal12 = 0;
      const filtrados = todos.filter(d => {
        if (d.tipo_registro !== 'CLI') return false;
        if (d.anulado) return false;
        if (esNotaCredito(d)) return false;
        if (noEsVenta(d)) return false;
        if (!d.vendedor && !d.vendedor_id && !d.vendedor_identificacion) { sinVendedor++; sumaSinVendedor += parseFloat(d.total||0); return false; }
        const cliRuc = (d.cliente?.ruc || d.cliente?.cedula || '').trim();
        if (cliRuc === '1793143660001') { cosetikaExcluidos++; sumaCosetika += parseFloat(d.total||0); return false; }
        const docKey = d.id || d.documento;
        if (documentosVistos.has(docKey)) { duplicados++; return false; }
        documentosVistos.add(docKey);
        if (!d.subtotal && d.subtotal_12) usaronFallbackSubtotal12++;
        return true;
      });

      const sumaTotalFiltrado = filtrados.reduce((a,d)=>a+parseFloat(d.total||0),0);
      const sumaSubtotalFiltrado = filtrados.reduce((a,d)=>a+parseFloat(d.subtotal||d.subtotal_12||0),0);

      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({
        rango: { desde, hasta },
        total_documentos_crudos_api: todos.length,
        por_tipo_documento_crudo: porTipo,
        anulados_en_crudo: { count: totalAnulados, suma_total: Math.round(sumaAnulados*100)/100 },
        despues_de_filtros: {
          count: filtrados.length,
          suma_total_con_iva: Math.round(sumaTotalFiltrado*100)/100,
          suma_subtotal_sin_iva: Math.round(sumaSubtotalFiltrado*100)/100
        },
        excluidos_por_filtro: {
          duplicados_omitidos: duplicados,
          sin_vendedor: { count: sinVendedor, suma_total: Math.round(sumaSinVendedor*100)/100 },
          cosetika_autoconsumo: { count: cosetikaExcluidos, suma_total: Math.round(sumaCosetika*100)/100 }
        },
        documentos_que_usaron_fallback_subtotal_12: usaronFallbackSubtotal12
      }, null, 2));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error: e.message}));
    }
    return;
  }


  // DIAGNÓSTICO POR PRODUCTO: compara unidades crudas de Contifico vs. las que sobreviven
  // el filtro de generarDataJson (cantidad===0 || base===0), para un nombre de producto dado.
  if (urlPath === '/api/diagnostico-producto' && req.method === 'GET') {
    try {
      const nombreBuscado = (urlObj.searchParams.get('nombre') || '').toUpperCase().trim().replace(/\s+/g,' ');
      const desde = urlObj.searchParams.get('desde') || '01/01/2026';
      const hasta = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());
      let todos = [];
      let nextUrl = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desde}&fecha_final=${hasta}&page_size=100`;
      let paginas = 0;
      while (nextUrl && paginas < 500) {
        const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        if (!resp.ok) break;
        const data = await resp.json();
        todos = todos.concat(data.results || []);
        nextUrl = data.next || null;
        paginas++;
      }
      // Mismo filtro de documento que generarDataJson (sin excluir por base/cantidad todavía)
      const documentosVistos = new Set();
      const docsFiltrados = todos.filter(d => {
        if (d.tipo_registro !== 'CLI') return false;
        if (d.anulado) return false;
        if (esNotaCredito(d)) return false;
        if (noEsVenta(d)) return false;
        if (!d.vendedor && !d.vendedor_id && !d.vendedor_identificacion) return false;
        const cliRuc = (d.cliente?.ruc || d.cliente?.cedula || '').trim();
        if (cliRuc === '1793143660001') return false;
        const docKey = d.id || d.documento;
        if (documentosVistos.has(docKey)) return false;
        documentosVistos.add(docKey);
        return true;
      });

      // Resolver el/los producto_id correspondientes al nombre buscado, usando el MISMO
      // catálogo que usa generarDataJson (no el nombre crudo de la línea de detalle, que
      // puede venir vacío o distinto — el nombre real que se muestra en el dashboard sale
      // de catalogoProductos[producto_id].nombre).
      const idsCoincidentes = Object.entries(catalogoProductos)
        .filter(([id, info]) => {
          const nombreCat = (info.nombre||'').toUpperCase().trim().replace(/\s+/g,' ');
          return nombreCat.includes(nombreBuscado) || nombreBuscado.includes(nombreCat);
        })
        .map(([id, info]) => ({ id, nombre: info.nombre, marca: info.marca, codigo: info.codigo }));

      let cantidadTotalCruda = 0, cantidadConFiltroNuevo = 0, cantidadExcluidaPorCantidadCero = 0;
      let lineasCrudas = 0, lineasExcluidas = 0;
      const productIdsVistos = new Set();
      const ejemplosExcluidos = [];
      const porMesCrudo = {}, porMesFiltrado = {};
      const docsConEsteProducto = new Set();
      const idsBuscados = new Set(idsCoincidentes.map(x=>x.id));
      // Líneas que mencionan este nombre por texto (det.producto_nombre) pero cuyo producto_id
      // NO está en el catálogo resuelto arriba — estas se pierden silenciosamente en generarDataJson,
      // que también resuelve el nombre vía catalogoProductos[producto_id], no por texto crudo.
      let cantidadPorNombreSinIdEnCatalogo = 0;
      const ejemplosPorNombreSinIdEnCatalogo = [];
      docsFiltrados.forEach(doc => {
        const mes = parseInt((doc.fecha_emision || '').split('/')[1]) || 0;
        (doc.detalles || []).forEach(det => {
          const nombreDetNorm = (det.producto_nombre||'').toUpperCase().trim().replace(/\s+/g,' ');
          const coincidePorId = idsBuscados.has(det.producto_id);
          const coincidePorNombre = nombreDetNorm === nombreBuscado;
          if (!coincidePorId && coincidePorNombre) {
            cantidadPorNombreSinIdEnCatalogo += parseFloat(det.cantidad||0);
            if (ejemplosPorNombreSinIdEnCatalogo.length < 5) {
              ejemplosPorNombreSinIdEnCatalogo.push({ doc: doc.documento||doc.id, fecha: doc.fecha_emision, cantidad: det.cantidad, producto_id: det.producto_id||null, producto_nombre_crudo: det.producto_nombre });
            }
          }
          if (!coincidePorId) return;
          lineasCrudas++;
          const cantidad = parseFloat(det.cantidad || 0);
          const base = parseFloat(det.base_gravable || det.base_cero || 0);
          productIdsVistos.add(det.producto_id || '(sin id)');
          cantidadTotalCruda += cantidad;
          porMesCrudo[mes] = (porMesCrudo[mes]||0) + cantidad;
          docsConEsteProducto.add(doc.documento || doc.id);
          // Filtro ACTUAL (ya corregido): solo se excluye si no hay producto_id o cantidad===0
          if (!det.producto_id || cantidad === 0) {
            lineasExcluidas++;
            cantidadExcluidaPorCantidadCero += cantidad;
            if (ejemplosExcluidos.length < 8) {
              ejemplosExcluidos.push({ doc: doc.documento || doc.id, fecha: doc.fecha_emision, cantidad, base_gravable: det.base_gravable, base_cero: det.base_cero, producto_id: det.producto_id||null });
            }
          } else {
            cantidadConFiltroNuevo += cantidad;
            porMesFiltrado[mes] = (porMesFiltrado[mes]||0) + cantidad;
          }
        });
      });

      // Comparar contra lo que HOY tiene DATA_CACHE para este mismo producto (post-fusión),
      // para ver si la pérdida ocurre en generarDataJson o después (fusión incremental/anual).
      let cantidadEnCacheActual = 0;
      const anioConsulta = parseInt(desde.split('/')[2]) || new Date().getFullYear();
      Object.values(DATA_CACHE||{}).forEach(clientes=>{
        (clientes||[]).forEach(cli=>{
          (cli.productos_mes||[]).forEach(pm=>{
            const nombrePmNorm = (pm.nombre||'').toUpperCase().trim().replace(/\s+/g,' ');
            if (pm.anio===anioConsulta && nombrePmNorm===nombreBuscado) {
              cantidadEnCacheActual += pm.cantidad||0;
            }
          });
        });
      });

      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({
        producto_buscado: nombreBuscado,
        productos_en_catalogo_que_coinciden: idsCoincidentes,
        rango: { desde, hasta },
        producto_ids_distintos_encontrados: [...productIdsVistos],
        documentos_distintos_con_este_producto: docsConEsteProducto.size,
        lineas_de_detalle_encontradas: lineasCrudas,
        cantidad_total_cruda_sin_filtrar: cantidadTotalCruda,
        cantidad_que_SOBREVIVE_filtro_actual_en_vivo: cantidadConFiltroNuevo,
        cantidad_excluida_por_cantidad_cero_o_sin_id: cantidadExcluidaPorCantidadCero,
        lineas_excluidas_count: lineasExcluidas,
        ejemplos_de_lineas_excluidas: ejemplosExcluidos,
        cantidad_actualmente_en_DATA_CACHE_productos_mes: cantidadEnCacheActual,
        diferencia_entre_calculo_en_vivo_y_DATA_CACHE: Math.round((cantidadConFiltroNuevo - cantidadEnCacheActual)*100)/100,
        cantidad_con_nombre_coincidente_pero_SIN_id_en_catalogo: cantidadPorNombreSinIdEnCatalogo,
        ejemplos_nombre_coincidente_sin_id_en_catalogo: ejemplosPorNombreSinIdEnCatalogo,
        por_mes_cantidad_cruda: porMesCrudo,
        por_mes_cantidad_que_sobrevive_filtro: porMesFiltrado
      }, null, 2));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error: e.message}));
    }
    return;
  }


  // BUSCAR CLIENTE O VENDEDOR EN CONTIFICO
  if (urlPath === '/api/buscar-cliente' && req.method === 'GET') {
    try {
      const nombre = urlObj.searchParams.get('q') || 'cosetika';
      const desde = urlObj.searchParams.get('desde') || '01/06/2026';
      const hasta = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());
      // Paginar para obtener más resultados
      let encontrados = [];
      let nextUrl = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desde}&fecha_final=${hasta}&page_size=100`;
      let paginas = 0;
      while(nextUrl && paginas < 30) {
        const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        const data = await resp.json();
        const filtrados = (data.results||[]).filter(d => {
          const cliNom = (d.cliente?.razon_social || d.cliente?.nombre_comercial || '').toLowerCase();
          const vendNom = (d.vendedor?.razon_social || '').toLowerCase();
          return cliNom.includes(nombre.toLowerCase()) || vendNom.includes(nombre.toLowerCase());
        }).map(d => ({
          documento: d.documento,
          tipo_registro: d.tipo_registro,
          tipo_doc: d.tipo_documento,
          fecha: d.fecha_emision,
          cliente: d.cliente?.razon_social,
          cliente_ruc: d.cliente?.ruc || d.cliente?.cedula,
          vendedor: d.vendedor?.razon_social,
          vendedor_obj: d.vendedor ? 'existe' : 'NULL',
          total: d.total,
          anulado: d.anulado
        }));
        encontrados = encontrados.concat(filtrados);
        nextUrl = data.next || null;
        paginas++;
      }
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ busqueda: nombre, encontrados }, null, 2));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error: e.message}));
    }
    return;
  }

  // VER DATA DE UN VENDEDOR ESPECÍFICO
  if (urlPath === '/api/ver-vendedor' && req.method === 'GET') {
    const nombre = urlObj.searchParams.get('nombre') || 'Fernando';
    const encontrado = Object.entries(DATA_CACHE||{}).find(([k])=>k.toLowerCase().includes(nombre.toLowerCase()));
    res.writeHead(200,{'Content-Type':'application/json'});
    if(!encontrado){
      const vendedores = Object.keys(DATA_CACHE||{});
      res.end(JSON.stringify({error:'No encontrado', vendedores_disponibles: vendedores}));
    } else {
      const [nombre_real, clientes] = encontrado;
      const total2026 = clientes.reduce((a,c)=>a+c.frecuencia.filter(f=>f.anio===2026).reduce((s,f)=>s+f.total,0),0);
      const total2025 = clientes.reduce((a,c)=>a+c.frecuencia.filter(f=>f.anio===2025).reduce((s,f)=>s+f.total,0),0);
      // Clientes con ventas en 2026
      const clis2026 = clientes.filter(c=>c.frecuencia.some(f=>f.anio===2026&&f.total>0));
      res.end(JSON.stringify({
        vendedor: nombre_real,
        total_clientes: clientes.length,
        total_2026: Math.round(total2026*100)/100,
        total_2025: Math.round(total2025*100)/100,
        clientes_con_ventas_2026: clis2026.length,
        detalle_2026: clis2026.map(c=>({
          nombre: c.nombre,
          frecuencia_2026: c.frecuencia.filter(f=>f.anio===2026)
        }))
      }));
    }
    return;
  }

  // VER CAMPOS DE CLIENTE EN CONTIFICO
  if (urlPath === '/api/ver-cliente-campos' && req.method === 'GET') {
    try {
      // Buscar persona por cédula para ver campos provincia/canton
      const urls = [
        'https://api.contifico.com/sistema/api/v1/persona/?cedula=1207822287&page_size=1',
        'https://api.contifico.com/sistema/api/v2/persona/?cedula=1207822287&page_size=1',
        'https://api.contifico.com/sistema/api/v1/persona/BleXkGyPWij1JdrN/',
        'https://api.contifico.com/sistema/api/v2/persona/BleXkGyPWij1JdrN/',
      ];
      // Buscar todos los campos del endpoint de persona v1
      const url = 'https://api.contifico.com/sistema/api/v1/persona/?es_cliente=true&page_size=2';
      const respP = await fetch(url, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      const dataP = await respP.json();
      const primer = Array.isArray(dataP) ? dataP[0] : dataP.results?.[0] || dataP[0];
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({
        campos: primer ? Object.keys(primer) : [],
        primer_cliente: primer,
        total: dataP.count || (Array.isArray(dataP) ? dataP.length : '?')
      }, null, 2));
      return;
      const url2 = url;
      const resp = await fetch(url, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      const data = await resp.json();
      const cli = (data.results||[]).find(d=>d.tipo_registro==='CLI'&&d.cliente);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({
        cliente_completo: cli?.cliente,
        campos_cliente: cli?.cliente ? Object.keys(cli.cliente) : []
      }, null, 2));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({error:e.message}));
    }
    return;
  }

  // LISTAR VENDEDORES EXACTOS EN DATA_CACHE
  if (urlPath === '/api/lista-vendedores') {
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({
      vendedores: Object.keys(DATA_CACHE||{}),
      totales: Object.entries(DATA_CACHE||{}).map(([v,clientes])=>({
        vendedor: v,
        clientes: clientes.length,
        total_2026: Math.round(clientes.reduce((a,c)=>a+c.frecuencia.filter(f=>f.anio===2026).reduce((s,f)=>s+f.total,0),0)*100)/100
      }))
    }));
    return;
  }

  // ESTADO DE LA DATA
  // DIAGNÓSTICO TEMPORAL: sumar lo que HAY GUARDADO en DATA_CACHE para un mes/año (sin llamar a Contifico)
  if (urlPath === '/api/diagnostico-cache' && req.method === 'GET') {
    const anio = parseInt(urlObj.searchParams.get('anio')) || new Date().getFullYear();
    const mes = parseInt(urlObj.searchParams.get('mes')) || (new Date().getMonth()+1);
    let totalConIva = 0, totalSinIva = 0, totalCompras = 0;
    const porVendedora = {};
    Object.entries(DATA_CACHE||{}).forEach(([vendNom, clientes]) => {
      let vConIva=0, vSinIva=0, vCompras=0;
      clientes.forEach(cli => {
        (cli.frecuencia||[]).forEach(f => {
          if (f.anio===anio && f.mes===mes) {
            vConIva += f.total||0; vSinIva += f.subtotal||0; vCompras += f.compras||0;
          }
        });
      });
      if (vConIva>0 || vSinIva>0) {
        porVendedora[vendNom] = { con_iva: Math.round(vConIva*100)/100, sin_iva: Math.round(vSinIva*100)/100, compras: vCompras };
        totalConIva += vConIva; totalSinIva += vSinIva; totalCompras += vCompras;
      }
    });
    res.writeHead(200, {'Content-Type':'application/json'});
    res.end(JSON.stringify({
      mes, anio,
      total_en_cache: {
        con_iva: Math.round(totalConIva*100)/100,
        sin_iva: Math.round(totalSinIva*100)/100,
        compras: totalCompras
      },
      por_vendedora: porVendedora,
      cache_actualizado: DATA_CACHE_TS
    }, null, 2));
    return;
  }

  if (urlPath === '/api/data-status') {
    const muestra = {};
    Object.entries(DATA_CACHE||{}).slice(0,2).forEach(([v,clientes])=>{
      muestra[v] = {
        clientes: clientes.length,
        ejemplo_frecuencia: clientes[0]?.frecuencia?.slice(0,3) || []
      };
    });
    const anioActual = nowEC().getFullYear();
    let totalLineasProductosMes = 0, totalLineasProductosMesAnioActual = 0, clientesConProductosMes = 0;
    Object.values(DATA_CACHE||{}).forEach(clientes=>{
      (clientes||[]).forEach(cli=>{
        const pm = cli.productos_mes||[];
        if (pm.length>0) clientesConProductosMes++;
        totalLineasProductosMes += pm.length;
        totalLineasProductosMesAnioActual += pm.filter(x=>x.anio===anioActual).length;
      });
    });
    res.writeHead(200, {'Content-Type':'application/json'});
    res.end(JSON.stringify({
      vendedoras: Object.keys(DATA_CACHE||{}).length,
      actualizado: DATA_CACHE_TS,
      fuente: DATA_CACHE && Object.keys(DATA_CACHE).length > 0 ? 'postgresql' : 'vacia',
      regenerando_en_proceso_AHORA: regenerandoEnProceso,
      total_lineas_productos_mes_TODOS_los_anios: totalLineasProductosMes,
      total_lineas_productos_mes_anio_actual: totalLineasProductosMesAnioActual,
      clientes_con_al_menos_una_linea_productos_mes: clientesConProductosMes,
      muestra_estructura: muestra
    }));
    return;
  }

  // SUBIR EXCEL DE INVENTARIO (multipart/form-data, campo 'file')
  if (urlPath === '/api/inventario/subir' && req.method === 'POST') {
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) {
        res.writeHead(400, {'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok:false, error: 'No se encontró el archivo en la solicitud (campo "file")' }));
        return;
      }
      const { fechaCorte, filasProducto } = parsearExcelInventario(archivo.buffer);
      const { productos, sinMatch } = resolverInventarioContraCatalogo(filasProducto);
      const data = { fecha_corte: fechaCorte, productos };
      await guardarInventarioEnDB(data);
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({
        ok: true,
        fecha_corte: fechaCorte,
        productos_cargados: Object.keys(productos).length,
        productos_sin_match: sinMatch.length,
        ejemplos_sin_match: sinMatch.slice(0, 10)
      }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error: e.message }));
    }
    return;
  }

  // SUBIR EXCEL DE PROVINCIAS POR CLIENTE (multipart/form-data, campo 'file')
  if (urlPath === '/api/provincias/subir' && req.method === 'POST') {
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) {
        res.writeHead(400, {'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok:false, error: 'No se encontró el archivo en la solicitud (campo "file")' }));
        return;
      }
      const { overrides, filasConProvincia, filasSinIdentificador, totalFilas, clientesPorVendedor } = parsearExcelProvincias(archivo.buffer);
      await guardarProvinciasOverrideEnDB(overrides);

      // Guardar el conteo de clientes por asesora como el acumulado del mes EN CURSO
      // (fecha real del servidor al momento de subir el Excel) — mismo patrón que
      // mercately_registros: cada subida reemplaza el acumulado de este mes, nunca de
      // meses anteriores ya cerrados.
      const ahora = nowEC();
      const anioActual = ahora.getFullYear(), mesActual = ahora.getMonth()+1;
      const asesorasGuardadas = [];
      for (const [asesora, cantidad] of Object.entries(clientesPorVendedor||{})) {
        await pool.query(`
          INSERT INTO contifico_clientes_registros (asesora, anio, mes, cantidad, actualizado_at) VALUES ($1, $2, $3, $4, NOW())
          ON CONFLICT (asesora, anio, mes) DO UPDATE SET cantidad = $4, actualizado_at = NOW()
        `, [asesora, anioActual, mesActual, cantidad]);
        asesorasGuardadas.push({ asesora, cantidad });
      }

      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({
        ok: true,
        clientes_cargados: filasConProvincia,
        filas_sin_identificador: filasSinIdentificador,
        total_filas_excel: totalFilas,
        clientes_por_asesora_guardados: asesorasGuardadas,
        mes_actualizado: `${mesActual}/${anioActual}`
      }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error: e.message }));
    }
    return;
  }

  // TESTERS — registro de testers entregados a clientes
  // PERSONAS — directorio de clientes cargado desde el Excel mensual de Contifico
  // GET /api/personas/buscar?q=nombre_o_cedula → busca por nombre, cédula o RUC
  if (urlPath === '/api/personas/buscar' && req.method === 'GET') {
    try {
      const q = (urlObj.searchParams.get('q')||'').trim();
      if (!q || q.length < 2) {
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify([])); return;
      }
      const r = await pool.query(
        `SELECT razon_social, cedula, ruc, telefono, direccion, email, vendedor
         FROM personas
         WHERE LOWER(razon_social) LIKE LOWER($1) OR cedula LIKE $1 OR ruc LIKE $1
         LIMIT 5`,
        [`%${q}%`]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/personas/subir → carga masiva del Excel Personas.xls
  if (urlPath === '/api/personas/telefonos' && req.method === 'GET') {
    try {
      const r = await pool.query("SELECT cedula, ruc, telefono FROM personas WHERE telefono IS NOT NULL AND telefono <> ''");
      const mapa = {};
      r.rows.forEach(p => {
        [p.cedula, p.ruc].forEach(v => {
          const d = String(v||'').replace(/\D/g,'');
          if (d) { mapa[d] = p.telefono; if (d.length === 13) mapa[d.substring(0,10)] = p.telefono; }
        });
      });
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(mapa));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({})); }
    return;
  }
  if (urlPath === '/api/personas/subir' && req.method === 'POST') {
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'No se encontró archivo'})); return;
      }
      // Parsear con xlsx (xlrd no disponible en Node — usamos xlsx que soporta .xls)
      const wb = XLSX.read(archivo.buffer, { type: 'buffer' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const filas = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
      // Buscar la fila que contiene 'Razón Social' — puede estar en índice 2 o variar
      let iHdr = -1;
      for(let i = 0; i < Math.min(10, filas.length); i++){
        const fila = filas[i] || [];
        if(fila.some(c => String(c||'').includes('Raz') && String(c||'').includes('Social'))){
          iHdr = i; break;
        }
      }
      if(iHdr === -1){
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'No se encontró fila de encabezados con Razón Social'})); return;
      }
      const hdrs = (filas[iHdr]||[]).map(h => String(h||'').trim());
      const iRuc   = hdrs.findIndex(h => h === 'RUC');
      const iCed   = hdrs.findIndex(h => h.includes('dula'));
      const iNom   = hdrs.findIndex(h => h.includes('Raz') && h.includes('Social'));
      const iTel   = hdrs.findIndex(h => h.includes('fono'));
      const iDir   = hdrs.findIndex(h => h.includes('irecci'));
      const iEmail = hdrs.findIndex(h => h.toLowerCase().includes('email') || h.toLowerCase().includes('correo'));
      const iVend  = hdrs.findIndex(h => h.includes('Vendedor'));
      // La categoría es el código de la asesora (Ase.MFG). Se lee aunque la columna
      // venga con o sin tilde, y aunque el encabezado diga "Categoria Cliente".
      const iCat   = hdrs.findIndex(h => h.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().startsWith('categor'));
      if(iNom === -1){
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'No se encontró columna Razón Social'})); return;
      }
      // NO destructivo: la lista SOLO actualiza datos (provincia/dirección/teléfono).
      // La base histórica del conteo de clientas nuevas NUNCA se toca:
      //  - clientas ya existentes → se actualizan sus datos (conservan su origen)
      //  - clientas que no estaban → se insertan como 'excel_nuevo', que NO forma
      //    parte de la base del conteo (así siguen contando como nuevas)
      const rEx = await pool.query('SELECT id, cedula, ruc, razon_social FROM personas');
      const normP = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/[^A-Z ]/g,' ').replace(/\s+/g,' ').trim();
      const porCedEx = {}; const porNomEx = {};
      rEx.rows.forEach(p => {
        [p.cedula, p.ruc].forEach(v => { const d = String(v||'').replace(/\D/g,''); if (d) { porCedEx[d] = p.id; if (d.length === 13) porCedEx[d.substring(0,10)] = p.id; } });
        const nN = normP(p.razon_social); if (nN && !porNomEx[nN]) porNomEx[nN] = p.id;
      });
      let insertados = 0, actualizados = 0;
      const conteoCat = {};   // cuántas clientas trae cada código de categoría
      const datos = filas.slice(iHdr + 1).filter(r => r && r[iNom]);
      for (const r of datos) {
        const ced = String(r[iCed]||'').trim() || null;
        const ruc = String(r[iRuc]||'').trim() || null;
        const nom = String(r[iNom]||'').trim();
        const tel = String(r[iTel]||'').trim() || null;
        const dir = String(r[iDir]||'').trim() || null;
        const email = String(r[iEmail]||'').trim() || null;
        const vend = String(r[iVend]||'').trim() || null;
        const cat  = iCat === -1 ? null : (String(r[iCat]||'').trim() || null);
        if (cat) { conteoCat[cat.toUpperCase()] = (conteoCat[cat.toUpperCase()]||0) + 1; }
        const dCed = String(ced||'').replace(/\D/g,'');
        const dRuc = String(ruc||'').replace(/\D/g,'');
        let idEx = (dCed && porCedEx[dCed]) || (dRuc && porCedEx[dRuc]) || (dRuc.length === 13 && porCedEx[dRuc.substring(0,10)]) || porNomEx[normP(nom)] || null;
        if (idEx) {
          await pool.query(
            'UPDATE personas SET cedula=COALESCE($1,cedula), ruc=COALESCE($2,ruc), razon_social=$3, telefono=COALESCE($4,telefono), direccion=COALESCE($5,direccion), email=COALESCE($6,email), vendedor=COALESCE($7,vendedor), categoria=COALESCE($9,categoria) WHERE id=$8',
            [ced, ruc, nom, tel, dir, email, vend, idEx, cat]);
          actualizados++;
        } else {
          await pool.query(
            "INSERT INTO personas(cedula,ruc,razon_social,telefono,direccion,email,vendedor,categoria,origen) VALUES($1,$2,$3,$4,$5,$6,$7,$8,'excel_nuevo')",
            [ced, ruc, nom, tel, dir, email, vend, cat]);
          insertados++;
        }
      }
      const categorias = Object.entries(conteoCat).sort((a,b)=>b[1]-a[1]).map(([codigo,clientas])=>({codigo, clientas}));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, insertados, actualizados,
        leyo_categoria: iCat !== -1,
        categorias,
        aviso: iCat === -1 ? 'El Excel no trae columna Categoría: no se pudo asignar cartera por código.' : null }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // GET /api/testers/resumen → clientes agrupados con conteo y última entrega (rápido)
  if (urlPath === '/api/testers/resumen' && req.method === 'GET') {
    try {
      const r = await pool.query(
        `SELECT cliente_id, MAX(cliente_nombre) AS cliente_nombre, MAX(cliente_cedula) AS cliente_cedula,
                COUNT(*) AS total,
                TO_CHAR(MAX(fecha_entrega), 'YYYY-MM-DD') AS ultima_entrega
         FROM testers
         GROUP BY cliente_id
         ORDER BY MAX(cliente_nombre)`
      );
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/testers/bulk → carga masiva en lotes de 200 filas por INSERT
  if (urlPath === '/api/testers/bulk' && req.method === 'POST') {
    try {
      const { registros, limpiar } = await bodyJSON(req);
      if (!Array.isArray(registros)) {
        res.writeHead(400,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ok:false,error:'registros debe ser array'}));
        return;
      }
      if (limpiar) await pool.query('TRUNCATE TABLE testers RESTART IDENTITY');
      const LOTE = 200;
      let insertados = 0;
      for (let i = 0; i < registros.length; i += LOTE) {
        const lote = registros.slice(i, i + LOTE);
        const valores = [];
        const params = [];
        lote.forEach((r, j) => {
          const b = j * 6;
          valores.push(`($${b+1},$${b+2},$${b+3},$${b+4},$${b+5},$${b+6})`);
          params.push(
            r.clienteNombre||r.cliente_nombre||'',
            r.clienteNombre||r.cliente_nombre||'',
            r.categoria||null,
            r.producto||'',
            r.codigo||null,
            r.fechaEntrega||r.fecha_entrega||null
          );
        });
        await pool.query(
          `INSERT INTO testers(cliente_id,cliente_nombre,categoria,producto,codigo,fecha_entrega) VALUES ${valores.join(',')}`,
          params
        );
        insertados += lote.length;
      }
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ok:true, insertados}));
    } catch(e) {
      res.writeHead(500,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ok:false,error:e.message}));
    }
    return;
  }
  // GET /api/testers                      → todos los testers
  // GET /api/testers?clienteId=XXX        → testers de un cliente específico
  if (urlPath === '/api/testers' && req.method === 'GET') {
    try {
      const clienteId  = urlObj.searchParams.get('clienteId');
      const nombre     = urlObj.searchParams.get('nombre');
      const cedula     = urlObj.searchParams.get('cedula');
      let r;
      if (cedula) {
        // Búsqueda por cédula/RUC — más precisa que por nombre
        r = await pool.query(
          `SELECT * FROM testers WHERE cliente_cedula=$1 ORDER BY fecha_entrega DESC NULLS LAST`,
          [cedula]
        );
      } else if (clienteId || nombre) {
        const palabras = (nombre||clienteId||'')
          .toUpperCase().replace(/[^A-ZÁÉÍÓÚÑ ]/gi,'').split(' ').filter(p=>p.length>=4);
        if (palabras.length > 0) {
          const conds = palabras.map((_,i)=>`UPPER(cliente_id) LIKE $${i+2} OR UPPER(cliente_nombre) LIKE $${i+2}`);
          r = await pool.query(
            `SELECT * FROM testers WHERE cliente_id=$1 OR ${conds.join(' OR ')} ORDER BY fecha_entrega DESC NULLS LAST`,
            [clienteId||'', ...palabras.map(p=>`%${p}%`)]
          );
        } else {
          r = await pool.query(`SELECT * FROM testers WHERE cliente_id=$1 ORDER BY fecha_entrega DESC NULLS LAST`,[clienteId||'']);
        }
      } else {
        r = await pool.query('SELECT * FROM testers ORDER BY cliente_nombre, fecha_entrega DESC NULLS LAST');
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/testers → registrar un nuevo tester entregado
  if (urlPath === '/api/testers' && req.method === 'POST') {
    try {
      const { clienteId, clienteNombre, clienteCedula, categoria, producto, codigo, fechaEntrega } = await bodyJSON(req);
      if (!clienteId || !producto) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Faltan datos'})); return;
      }
      // Si viene con cédula, actualizar la cédula en todos los registros previos del cliente
      if (clienteCedula) {
        await pool.query(
          `UPDATE testers SET cliente_cedula=$1 WHERE (cliente_id=$2 OR LOWER(cliente_nombre)=LOWER($2)) AND cliente_cedula IS NULL`,
          [clienteCedula, clienteId]
        );
      }
      await pool.query(
        `INSERT INTO testers(cliente_id, cliente_nombre, cliente_cedula, categoria, producto, codigo, fecha_entrega) VALUES($1,$2,$3,$4,$5,$6,$7)`,
        [clienteId, clienteNombre||'', clienteCedula||null, categoria||null, producto, codigo||null, fechaEntrega||null]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // POST /api/testers/enlazar -> enlaza testers huerfanos con un cliente real por cedula/RUC
  if (urlPath === '/api/testers/enlazar' && req.method === 'POST') {
    try {
      const { clienteId, clienteNombre, cedula } = await bodyJSON(req);
      const digits = String(cedula||'').replace(/\D/g,'');
      if ((digits.length !== 10 && digits.length !== 13) || (!clienteId && !clienteNombre)) {
        res.writeHead(400,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ok:false,error:'Se requiere cliente y cedula (10 digitos) o RUC (13)'}));
        return;
      }
      // Candidatos: tal cual, base del RUC (10 primeros) o RUC derivado (cedula+001)
      const candidatos = [digits];
      if (digits.length === 13) candidatos.push(digits.substring(0,10));
      if (digits.length === 10) candidatos.push(digits + '001');
      const rp = await pool.query(
        'SELECT razon_social, cedula, ruc FROM personas WHERE cedula = ANY($1) OR ruc = ANY($1) LIMIT 1',
        [candidatos]
      );
      const persona = rp.rows[0] || null;
      const ru = await pool.query(
        'UPDATE testers SET cliente_cedula=$1 WHERE cliente_id=$2 OR LOWER(cliente_nombre)=LOWER($3)',
        [digits, clienteId||'', clienteNombre||clienteId||'']
      );
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ok:true, actualizados: ru.rowCount, persona}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // DELETE /api/testers/:id → eliminar un tester específico
  if (urlPath.startsWith('/api/testers/') && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      await pool.query('DELETE FROM testers WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }


  // ─── DOCUMENTOS (PDFs guardados en PostgreSQL) ─────────────────────────────
  // GET /api/documentos → lista de documentos (sin el binario)
  if (urlPath === '/api/documentos' && req.method === 'GET') {
    try {
      const r = await pool.query(
        `SELECT id, nombre, tamano, subido_por, TO_CHAR(created_at,'DD/MM/YYYY HH24:MI') AS subido_el
         FROM documentos ORDER BY created_at DESC`
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/documentos?usuario=X → subir un PDF (multipart, campo 'file')
  if (urlPath === '/api/documentos' && req.method === 'POST') {
    if (await bloquearSiNoPuedeDocumentos(req, res)) return;
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo || !archivo.buffer || archivo.buffer.length === 0) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'No se encontró archivo'})); return;
      }
      const esPdf = archivo.buffer.slice(0,5).toString('latin1').startsWith('%PDF') || /\.pdf$/i.test(archivo.filename||'');
      if (!esPdf) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Solo se permiten archivos PDF'})); return;
      }
      if (archivo.buffer.length > 20*1024*1024) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'El archivo supera el máximo de 20 MB'})); return;
      }
      const usuario = urlObj.searchParams.get('usuario') || '';
      const nombre = (archivo.filename || 'documento.pdf').substring(0, 490);
      const r = await pool.query(
        'INSERT INTO documentos(nombre,tamano,subido_por,archivo) VALUES($1,$2,$3,$4) RETURNING id',
        [nombre, archivo.buffer.length, usuario, archivo.buffer]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, id:r.rows[0].id}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // GET /api/documentos/:id/archivo → ver/descargar el PDF
  if (/^\/api\/documentos\/\d+\/archivo$/.test(urlPath) && req.method === 'GET') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const r = await pool.query('SELECT nombre, archivo FROM documentos WHERE id=$1', [id]);
      if (!r.rows.length) { res.writeHead(404,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:'No existe'})); return; }
      const nombreAscii = String(r.rows[0].nombre||'documento.pdf').replace(/[^\x20-\x7E]/g,'_').replace(/["\\]/g,'');
      const forzarDescarga = urlObj.searchParams.get('descargar') === '1';
      res.writeHead(200,{
        'Content-Type':'application/pdf',
        'Content-Disposition':(forzarDescarga?'attachment':'inline')+'; filename="'+nombreAscii+'"',
        'Cache-Control':'no-cache'
      });
      res.end(r.rows[0].archivo);
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // DELETE /api/documentos/:id → eliminar documento
  if (/^\/api\/documentos\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    if (await bloquearSiNoPuedeDocumentos(req, res)) return;
    try {
      const id = parseInt(urlPath.split('/').pop());
      await pool.query('DELETE FROM documentos WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── NSOs (Notificaciones Sanitarias Obligatorias) ─────────────────────────
  // GET /api/nsos → lista completa
  if (urlPath === '/api/nsos' && req.method === 'GET') {
    try {
      const r = await pool.query(`SELECT id, marca, nombre, nso, cert_nombre, cert_bytes, etiqueta,
        (certificado IS NOT NULL) AS tiene_certificado,
        (etiqueta_pdf IS NOT NULL) AS tiene_etiqueta_pdf, etq_nombre, etq_bytes
        FROM nsos ORDER BY marca, nombre`);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/nsos/:id/marca → asignar a mano la marca de una NSO.
  // Muchas filas se cargaron desde Excel sin marca y quedaban agrupadas en "OTRAS".
  if (/^\/api\/nsos\/\d+\/marca$/.test(urlPath) && req.method === 'POST') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const b = await bodyJSON(req);
      const marca = String(b.marca||'').trim().toUpperCase().substring(0,90);
      await pool.query('UPDATE nsos SET marca=NULLIF($1,\'\') WHERE id=$2', [marca, id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, marca: marca || null}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // POST /api/nsos/:id/nombre → corregir el nombre del producto de una NSO.
  // Los nombres vinieron de un Excel y algunos están mal escritos o incompletos.
  if (/^\/api\/nsos\/\d+\/nombre$/.test(urlPath) && req.method === 'POST') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const b = await bodyJSON(req);
      const nombre = String(b.nombre||'').trim().substring(0,490);
      if (!nombre) {
        res.writeHead(400,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ok:false, error:'El nombre no puede quedar vacío'}));
        return;
      }
      await pool.query('UPDATE nsos SET nombre=$1 WHERE id=$2', [nombre, id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, nombre}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // POST /api/nsos/:id/nso → actualizar el código de NSO (renovación del registro)
  if (/^\/api\/nsos\/\d+\/nso$/.test(urlPath) && req.method === 'POST') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const b = await bodyJSON(req);
      const nso = String(b.nso||'').toUpperCase().replace(/\s+/g,'').substring(0,90);
      if (!nso) throw new Error('El código de NSO no puede quedar vacío');
      const ya = await pool.query("SELECT nombre FROM nsos WHERE UPPER(REPLACE(nso,' ',''))=$1 AND id<>$2 LIMIT 1", [nso, id]);
      if (ya.rows.length) throw new Error('Ese código ya lo tiene: ' + ya.rows[0].nombre);
      await pool.query('UPDATE nsos SET nso=$1 WHERE id=$2', [nso, id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, nso}));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── ETIQUETA: comentario y PDF por producto ──────────────────────────────────
  // La etiqueta es otro documento distinto del certificado de NSO, así que vive aparte.
  if (/^\/api\/nsos\/\d+\/etiqueta$/.test(urlPath) && req.method === 'POST') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const b = await bodyJSON(req);
      await pool.query('UPDATE nsos SET etiqueta=$1 WHERE id=$2', [String(b.etiqueta||'').substring(0,2000), id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (/^\/api\/nsos\/\d+\/etiqueta-pdf$/.test(urlPath) && req.method === 'POST') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) throw new Error('No se encontró el archivo (campo "file")');
      const cab = archivo.buffer.slice(0, 1024).toString('latin1');
      if (!cab.includes('%PDF') && !/\.pdf$/i.test(archivo.filename||'')) throw new Error('El archivo no parece un PDF');
      await pool.query('UPDATE nsos SET etiqueta_pdf=$1, etq_nombre=$2, etq_bytes=$3, etq_subido_at=NOW() WHERE id=$4',
        [archivo.buffer, String(archivo.filename||'etiqueta.pdf').substring(0,390), archivo.buffer.length, id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, bytes: archivo.buffer.length}));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (/^\/api\/nsos\/\d+\/etiqueta-pdf$/.test(urlPath) && req.method === 'GET') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const r = await pool.query('SELECT etiqueta_pdf, etq_nombre, nombre FROM nsos WHERE id=$1', [id]);
      const f = r.rows[0];
      if (!f || !f.etiqueta_pdf) { res.writeHead(404,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:'Sin etiqueta'})); return; }
      res.writeHead(200, {
        'Content-Type':'application/pdf',
        'Content-Disposition': (urlObj.searchParams.get('descargar') ? 'attachment' : 'inline') +
          '; filename="' + String(f.etq_nombre || ('etiqueta - ' + (f.nombre||'') + '.pdf')).replace(/"/g,'') + '"',
        'Content-Length': f.etiqueta_pdf.length
      });
      res.end(f.etiqueta_pdf);
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  if (/^\/api\/nsos\/\d+\/etiqueta-pdf$/.test(urlPath) && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      await pool.query('UPDATE nsos SET etiqueta_pdf=NULL, etq_nombre=NULL, etq_bytes=NULL, etq_subido_at=NULL WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // ─── CERTIFICADOS DE NSO EN PDF ───────────────────────────────────────────────
  // Del nombre del archivo se deducen el producto y el código de NSO. El formato que usa
  // Cosétika es "NOMBRE DEL PRODUCTO - NSOC12345-26EC.pdf", pero también se acepta el
  // código en cualquier parte del nombre.
  function datosDelCertificado(nombreArchivo){
    const limpio = String(nombreArchivo||'').replace(/\.pdf$/i,'').trim();
    const mNso = /(NSOC?\s*[-–]?\s*\d{3,}\s*[-–]\s*\d{2}[A-Z]{2})/i.exec(limpio)
              || /(NSO[A-Z0-9\-–]{5,})/i.exec(limpio);
    const nso = mNso ? mNso[1].replace(/\s+/g,'').replace(/–/g,'-').toUpperCase() : '';
    let nombre = limpio;
    if (nso) {
      // Quitar el código y el separador que lo une al nombre
      nombre = limpio.replace(mNso[1], '').replace(/[\s\-–_]+$/,'').replace(/^[\s\-–_]+/,'').trim();
    }
    return { nombre: nombre || limpio, nso };
  }

  // Sube (o reemplaza) el certificado. Si el NSO no existe todavía, lo crea en la lista.
  if (urlPath === '/api/nsos/certificado' && req.method === 'POST') {
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) throw new Error('No se encontró el archivo (campo "file")');
      // La firma %PDF no siempre está en el byte 0: el formato permite basura previa y
      // algunos generadores dejan saltos de línea al inicio. Se busca en el primer KB, y
      // si no aparece pero la extensión es .pdf, se acepta igual.
      const cabecera = archivo.buffer.slice(0, 1024).toString('latin1');
      const pareceP = cabecera.includes('%PDF');
      const extP = /\.pdf$/i.test(archivo.filename || '');
      if (!pareceP && !extP) {
        throw new Error('El archivo no parece un PDF (empieza con "' +
          cabecera.slice(0,12).replace(/[^\x20-\x7e]/g,'·') + '")');
      }

      const det = datosDelCertificado(archivo.filename);
      const nsoParam = String(urlObj.searchParams.get('nso') || det.nso || '').trim().toUpperCase();
      const nombreParam = String(urlObj.searchParams.get('nombre') || det.nombre || '').trim();
      const marcaParam = String(urlObj.searchParams.get('marca') || '').trim();
      const idParam = parseInt(urlObj.searchParams.get('id')) || null;
      if (!nsoParam && !idParam) throw new Error('No se pudo leer el código de NSO del nombre del archivo. Renómbralo como "PRODUCTO - NSOC12345-26EC.pdf" o elige el producto de la lista.');

      // Buscar a qué registro pertenece: por id, o por código de NSO
      let fila = null;
      if (idParam) {
        const r = await pool.query('SELECT id, nombre, nso, marca FROM nsos WHERE id=$1', [idParam]);
        fila = r.rows[0] || null;
      }
      if (!fila && nsoParam) {
        const r = await pool.query("SELECT id, nombre, nso, marca FROM nsos WHERE UPPER(REPLACE(nso,' ','')) = $1", [nsoParam]);
        fila = r.rows[0] || null;
      }

      let creado = false;
      if (!fila) {
        // NSO nueva: entra a la lista con lo que dice el nombre del archivo
        const ins = await pool.query(
          'INSERT INTO nsos(marca, nombre, nso) VALUES($1,$2,$3) RETURNING id, nombre, nso, marca',
          [marcaParam || null, nombreParam || nsoParam, nsoParam]
        );
        fila = ins.rows[0]; creado = true;
      }

      await pool.query(
        'UPDATE nsos SET certificado=$1, cert_nombre=$2, cert_bytes=$3, cert_subido_at=NOW() WHERE id=$4',
        [archivo.buffer, String(archivo.filename||'certificado.pdf').substring(0,390), archivo.buffer.length, fila.id]
      );
      // Certificado nuevo de un producto escogido (renovación): si el nombre del archivo trae
      // un código de NSO distinto, ese pasa a ser el código vigente del producto
      if (idParam && det.nso && String(det.nso).toUpperCase().replace(/\s+/g,'') !== String(fila.nso||'').toUpperCase().replace(/\s+/g,'')) {
        await pool.query('UPDATE nsos SET nso=$1 WHERE id=$2', [String(det.nso).toUpperCase().replace(/\s+/g,''), fila.id]);
        fila.nso = String(det.nso).toUpperCase().replace(/\s+/g,'');
      }

      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, creado, id: fila.id, nombre: fila.nombre, nso: fila.nso,
        marca: fila.marca, bytes: archivo.buffer.length }));
    } catch(e) {
      res.writeHead(400,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error: e.message }));
    }
    return;
  }

  // Ver el certificado en el navegador (o descargarlo con ?descargar=1)
  if (/^\/api\/nsos\/\d+\/certificado$/.test(urlPath) && req.method === 'GET') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const r = await pool.query('SELECT certificado, cert_nombre, nombre, nso FROM nsos WHERE id=$1', [id]);
      const f = r.rows[0];
      if (!f || !f.certificado) { res.writeHead(404,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:'Sin certificado'})); return; }
      const nombreArch = f.cert_nombre || ((f.nombre||'certificado') + ' - ' + (f.nso||'') + '.pdf');
      res.writeHead(200, {
        'Content-Type': 'application/pdf',
        'Content-Disposition': (urlObj.searchParams.get('descargar') ? 'attachment' : 'inline') + '; filename="' + nombreArch.replace(/"/g,'') + '"',
        'Content-Length': f.certificado.length
      });
      res.end(f.certificado);
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // Quitar el certificado sin borrar el registro de NSO
  if (/^\/api\/nsos\/\d+\/certificado$/.test(urlPath) && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      await pool.query('UPDATE nsos SET certificado=NULL, cert_nombre=NULL, cert_bytes=NULL, cert_subido_at=NULL WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // POST /api/nsos/completar-marcas → rellena la marca de las NSOS que no la tienen.
  // Las ventas sí saben la marca (viene en cada factura de Contifico), pero la tabla de
  // NSOS se cargó desde un Excel y muchas filas quedaron sin marca. Aquí se cruzan esas
  // filas contra dos catálogos que sí la tienen: el de Contifico (ya en memoria) y el de
  // la tienda web, donde cada producto está en una categoría con el nombre de la marca.
  // ?todas=1 vuelve a evaluar también las que ya tienen marca.
  if (urlPath === '/api/nsos/completar-marcas' && req.method === 'POST') {
    try {
      const todas = urlObj.searchParams.get('todas') === '1';
      const MARCAS = ['BIOSKIN','ERAYBA','ZIAJA PRO','ZIAJA'];   // ZIAJA PRO antes que ZIAJA: "ZiajaPRO" también contiene "ZIAJA"
      const limpiar = s => String(s||'')
        .replace(/&#(\d+);/g, (m,d)=>String.fromCharCode(+d)).replace(/&amp;/g,'&')
        .normalize('NFD').replace(/[̀-ͯ]/g,'')
        .toUpperCase().replace(/[^A-Z0-9 ]+/g,' ').replace(/\s+/g,' ').trim();
      const marcaDeTexto = t => { const n = limpiar(t).replace(/ /g,''); return MARCAS.find(m => n === m.replace(/ /g,'')) || null; };

      // ── Catálogo 1: Contifico (en memoria) ──
      const catalogo = [];   // {codigo, nombre, marca}
      Object.values(catalogoProductos || {}).forEach(p => {
        const m = marcaDeTexto(p.marca);
        if (m && p.nombre) catalogo.push({ codigo: limpiar(p.codigo), nombre: limpiar(p.nombre), marca: m, origen: 'contifico' });
      });

      // ── Catálogo 2: tienda web (Store API, pública, no necesita llaves) ──
      let webOk = 0, webError = null;
      try {
        let base = (process.env.WOO_URL || 'https://cosetika.com').trim();
        const mU = base.match(/https?:\/\/[^\s"']+/); base = (mU ? mU[0] : base).replace(/\/+$/, '');
        for (let pagina = 1; pagina <= 10; pagina++) {
          const r = await fetch(`${base}/wp-json/wc/store/v1/products?per_page=100&page=${pagina}`, { headers:{'Accept':'application/json'} });
          if (!r.ok) { if (pagina === 1) webError = 'La tienda respondió ' + r.status; break; }
          const lista = await r.json();
          if (!Array.isArray(lista) || !lista.length) break;
          lista.forEach(p => {
            let m = null;
            (p.categories || []).forEach(c => { if (!m) m = marcaDeTexto(c.name); });
            if (m && p.name) { catalogo.push({ codigo: limpiar(p.sku), nombre: limpiar(p.name), marca: m, origen: 'web' }); webOk++; }
          });
          if (lista.length < 100) break;
        }
      } catch(e) { webError = e.message; }

      if (!catalogo.length) {
        res.writeHead(200,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ok:false, error:'No se pudo leer ningún catálogo con marcas' + (webError ? ' (web: '+webError+')' : '')}));
        return;
      }

      // ── Filas de NSOS a resolver ──
      const rN = await pool.query(todas
        ? 'SELECT id, nombre, marca FROM nsos ORDER BY id'
        : "SELECT id, nombre, marca FROM nsos WHERE marca IS NULL OR TRIM(marca) = '' ORDER BY id");

      // Decide la marca de un nombre de NSO. Solo asigna cuando NO hay ambigüedad:
      // dejar una NSO sin marca es molesto, ponerle la marca equivocada es peor.
      const resolver = (nombreNso) => {
        const n = limpiar(nombreNso);
        if (!n) return null;
        const palabras = n.split(' ').filter(w => w.length > 2);
        const primera = n.split(' ')[0] || '';
        const porMarca = new Map();   // marca → cómo se encontró
        const anotar = (m, via) => { if (!porMarca.has(m)) porMarca.set(m, via); };

        // 1) Por código: casi todas las NSOS empiezan por el SKU ("BSK2 - FIRMPRO", "M12 …")
        catalogo.forEach(p => { if (p.codigo && p.codigo === primera) anotar(p.marca, 'código ' + p.codigo); });
        if (porMarca.size === 1) return { marca:[...porMarca.keys()][0], via:[...porMarca.values()][0] };
        if (porMarca.size > 1) return null;

        // 2) Por nombre, cuando uno contiene al otro entero
        catalogo.forEach(p => { if (p.nombre && (p.nombre.includes(n) || n.includes(p.nombre))) anotar(p.marca, 'nombre «' + p.nombre + '»'); });
        if (porMarca.size === 1) return { marca:[...porMarca.keys()][0], via:[...porMarca.values()][0] };
        if (porMarca.size > 1) return null;

        // 3) Por coincidencia fuerte de palabras (al menos 3, y más de la mitad del nombre)
        if (palabras.length >= 3){
          catalogo.forEach(p => {
            const pw = (p.nombre||'').split(' ').filter(w => w.length > 2);
            if (!pw.length) return;
            const comunes = palabras.filter(w => pw.includes(w)).length;
            if (comunes >= 3 && comunes >= Math.ceil(palabras.length * 0.6)) anotar(p.marca, comunes + ' palabras de «' + p.nombre + '»');
          });
          if (porMarca.size === 1) return { marca:[...porMarca.keys()][0], via:[...porMarca.values()][0] };
        }
        return null;
      };

      const asignadas = [], sinResolver = [];
      for (const fila of rN.rows) {
        const hit = resolver(fila.nombre);
        if (!hit) { sinResolver.push({ id: fila.id, nombre: fila.nombre }); continue; }
        if (todas && String(fila.marca||'').trim().toUpperCase() === hit.marca) continue;   // ya estaba bien
        await pool.query('UPDATE nsos SET marca=$1 WHERE id=$2', [hit.marca, fila.id]);
        asignadas.push({ id: fila.id, nombre: fila.nombre, marca: hit.marca, por: hit.via, antes: fila.marca || null });
      }

      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({
        ok: true,
        revisadas: rN.rows.length,
        asignadas: asignadas.length,
        sin_resolver: sinResolver.length,
        catalogo: { contifico: catalogo.filter(c=>c.origen==='contifico').length, web: webOk, web_error: webError },
        detalle: asignadas,
        pendientes: sinResolver
      }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // POST /api/nsos/bulk → carga masiva {registros:[{marca,nombre,nso}], limpiar}
  if (urlPath === '/api/nsos/bulk' && req.method === 'POST') {
    try {
      const { registros, limpiar } = await bodyJSON(req);
      if (!Array.isArray(registros)) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'registros debe ser array'})); return;
      }
      if (limpiar) await pool.query('TRUNCATE TABLE nsos RESTART IDENTITY');
      let insertados = 0;
      const LOTE = 200;
      for (let i = 0; i < registros.length; i += LOTE) {
        const lote = registros.slice(i, i + LOTE);
        const valores = []; const params = [];
        lote.forEach((r, j) => {
          const b = j * 3;
          valores.push(`($${b+1},$${b+2},$${b+3})`);
          params.push(r.marca||'', r.nombre||'', r.nso||'');
        });
        await pool.query(`INSERT INTO nsos(marca,nombre,nso) VALUES ${valores.join(',')}`, params);
        insertados += lote.length;
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, insertados}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // POST /api/nsos → agregar una NSO manualmente
  if (urlPath === '/api/nsos' && req.method === 'POST') {
    try {
      const { marca, nombre, nso } = await bodyJSON(req);
      if (!nombre || !String(nombre).trim()) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'El nombre del producto es obligatorio'})); return;
      }
      const r = await pool.query(
        'INSERT INTO nsos(marca,nombre,nso) VALUES($1,$2,$3) RETURNING id',
        [String(marca||'').trim().substring(0,90), String(nombre).trim().substring(0,490), String(nso||'').trim().substring(0,90)]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, id:r.rows[0].id}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // DELETE /api/nsos/:id → eliminar una NSO
  if (/^\/api\/nsos\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      await pool.query('DELETE FROM nsos WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // POST /api/nsos/subir → reemplaza todo con un Excel (multipart campo 'file')
  if (urlPath === '/api/nsos/subir' && req.method === 'POST') {
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'No se encontró archivo'})); return;
      }
      const wb = XLSX.read(archivo.buffer, { type: 'buffer' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const filas = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
      // Detectar fila de encabezado y columnas por nombre (tolera plantillas con o sin
      // encabezado en la columna de marca)
      let headerIdx = -1, nombreIdx = -1, nsoIdx = -1;
      for (let i = 0; i < Math.min(filas.length, 10); i++) {
        const f = filas[i] || [];
        const nI = f.findIndex(c => typeof c === 'string' && /nombre/i.test(c));
        const sI = f.findIndex(c => typeof c === 'string' && /nso/i.test(c));
        if (nI !== -1 && sI !== -1) { headerIdx = i; nombreIdx = nI; nsoIdx = sI; break; }
      }
      if (headerIdx === -1) { headerIdx = 0; nombreIdx = 2; nsoIdx = 3; }
      const marcaIdx = Math.max(0, nombreIdx - 1);
      const registros = [];
      for (let i = headerIdx + 1; i < filas.length; i++) {
        const f = filas[i] || [];
        const nombre = f[nombreIdx] != null ? String(f[nombreIdx]).trim() : '';
        if (!nombre) continue;
        registros.push({
          marca: f[marcaIdx] != null ? String(f[marcaIdx]).trim() : '',
          nombre,
          nso: f[nsoIdx] != null ? String(f[nsoIdx]).trim() : ''
        });
      }
      if (registros.length === 0) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'No se encontraron registros en el Excel'})); return;
      }
      // Conservar los certificados ya cargados: se vuelven a asociar por código de NSO
      const certs = await pool.query(`SELECT nso, certificado, cert_nombre, cert_bytes, cert_subido_at,
        etiqueta, etiqueta_pdf, etq_nombre, etq_bytes, etq_subido_at
        FROM nsos WHERE certificado IS NOT NULL OR etiqueta_pdf IS NOT NULL OR (etiqueta IS NOT NULL AND etiqueta <> '')`);
      await pool.query('TRUNCATE TABLE nsos RESTART IDENTITY');
      const LOTE = 200;
      for (let i = 0; i < registros.length; i += LOTE) {
        const lote = registros.slice(i, i + LOTE);
        const valores = []; const params = [];
        lote.forEach((r, j) => {
          const b = j * 3;
          valores.push(`($${b+1},$${b+2},$${b+3})`);
          params.push(r.marca, r.nombre, r.nso);
        });
        await pool.query(`INSERT INTO nsos(marca,nombre,nso) VALUES ${valores.join(',')}`, params);
      }
      // Devolver cada certificado a su NSO. Sin esto, subir el Excel consolidado borraba
      // todos los PDFs cargados, que es un trabajo que no se puede rehacer solo.
      let recuperados = 0;
      for (const c of certs.rows) {
        if (!c.nso) continue;
        const up = await pool.query(
          `UPDATE nsos SET certificado=$1, cert_nombre=$2, cert_bytes=$3, cert_subido_at=$4,
             etiqueta=$5, etiqueta_pdf=$6, etq_nombre=$7, etq_bytes=$8, etq_subido_at=$9
           WHERE UPPER(REPLACE(nso,' ','')) = $10`,
          [c.certificado, c.cert_nombre, c.cert_bytes, c.cert_subido_at,
           c.etiqueta, c.etiqueta_pdf, c.etq_nombre, c.etq_bytes, c.etq_subido_at,
           String(c.nso).replace(/\s/g,'').toUpperCase()]
        );
        recuperados += up.rowCount;
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, insertados: registros.length, certificados_conservados: recuperados}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // GET /api/nsos/descargar → genera el Excel consolidado
  if (urlPath === '/api/nsos/descargar' && req.method === 'GET') {
    try {
      const r = await pool.query('SELECT marca, nombre, nso FROM nsos ORDER BY marca, nombre');
      const filas = [['#','MARCA','Nombre (*)','NSO']];
      r.rows.forEach((row, i) => filas.push([i+1, row.marca, row.nombre, row.nso]));
      const ws = XLSX.utils.aoa_to_sheet(filas);
      ws['!cols'] = [{wch:5},{wch:14},{wch:50},{wch:18}];
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Plantilla');
      const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
      res.writeHead(200,{
        'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition':'attachment; filename="ETIQUETAS_NSOS_CONSOLIDADO.xlsx"',
        'Cache-Control':'no-cache'
      });
      res.end(buf);
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // ─── COMPRAS CLIENTES: las mejores clientas del año ───────────────────────────
  // GET /api/compras-clientes?anio=2026&minimo=3000[&excel=1]
  // Suma lo que compró cada clienta en el año, juntando las compras que pueda tener
  // bajo dos asesoras distintas (una misma cédula aparece en las dos carteras si cambió
  // de manos). El corte se aplica sobre la venta SIN IVA, que es como se mide la venta
  // en todo el resto de la aplicación.
  if (urlPath === '/api/compras-clientes' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const anio = parseInt(urlObj.searchParams.get('anio')) || nowEC().getFullYear();
      const minimo = Math.max(0, parseFloat(urlObj.searchParams.get('minimo')) || 0);

      const porCliente = {};
      Object.entries(DATA_CACHE || {}).forEach(([vend, clientes]) => {
        (clientes || []).forEach(c => {
          const anual = (c.frecuencia || []).filter(f => f.anio === anio);
          if (!anual.length) return;
          const total    = anual.reduce((a,f) => a + (+f.total||0), 0);
          const subtotal = anual.reduce((a,f) => a + (+f.subtotal||0), 0);
          const compras  = anual.reduce((a,f) => a + (+f.compras||0), 0);
          if (total <= 0 && subtotal <= 0) return;
          // Clave por cédula/RUC; si no la hay, por nombre normalizado
          const dig = String(c.ruc || '').replace(/\D/g,'');
          const k = dig || ('n:' + String(c.nombre||'').toUpperCase().replace(/\s+/g,' ').trim());
          if (!porCliente[k]) porCliente[k] = { nombre: c.nombre, ruc: c.ruc || '',
            provincia: c.provincia || '', total:0, subtotal:0, compras:0, porVend:{} };
          const p = porCliente[k];
          p.total += total; p.subtotal += subtotal; p.compras += compras;
          p.porVend[vend] = (p.porVend[vend] || 0) + subtotal;
          if (!p.ruc && c.ruc) p.ruc = c.ruc;
          if (!p.provincia && c.provincia) p.provincia = c.provincia;
        });
      });

      const r2 = x => Math.round(x*100)/100;
      const lista = Object.values(porCliente)
        .map(p => {
          // La asesora que le vendió más en el año es la que se muestra
          const asesora = Object.entries(p.porVend).sort((a,b)=>b[1]-a[1])[0];
          return { nombre: p.nombre, ruc: p.ruc, provincia: p.provincia,
                   asesora: asesora ? asesora[0] : '—',
                   compras: p.compras, total: r2(p.total), subtotal: r2(p.subtotal) };
        })
        .filter(p => p.subtotal >= minimo)
        .sort((a,b) => b.subtotal - a.subtotal);

      if (urlObj.searchParams.get('excel') === '1') {
        const filas = [['#','Cliente','Cédula / RUC','Provincia','Asesora','Compras','Venta sin IVA','Total con IVA']];
        lista.forEach((p,i) => filas.push([i+1, p.nombre, p.ruc, p.provincia, p.asesora, p.compras, p.subtotal, p.total]));
        const sumS = lista.reduce((a,p)=>a+p.subtotal,0), sumT = lista.reduce((a,p)=>a+p.total,0);
        filas.push([]); filas.push(['', 'TOTAL — ' + lista.length + ' clientas', '', '', '', '', r2(sumS), r2(sumT)]);
        const ws = XLSX.utils.aoa_to_sheet(filas);
        ws['!cols'] = [{wch:5},{wch:42},{wch:16},{wch:16},{wch:24},{wch:9},{wch:15},{wch:15}];
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Compras ' + anio);
        const buf = XLSX.write(wb, { type:'buffer', bookType:'xlsx' });
        res.writeHead(200,{
          'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          'Content-Disposition':`attachment; filename="COMPRAS_CLIENTES_${anio}.xlsx"`,
          'Cache-Control':'no-cache'
        });
        res.end(buf);
        return;
      }

      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, anio, minimo, clientes: lista,
        total: r2(lista.reduce((a,p)=>a+p.total,0)),
        subtotal: r2(lista.reduce((a,p)=>a+p.subtotal,0)) }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // GET /api/sidebar-badges → conteo de pedidos/referidos nuevos desde una fecha dada
  if (urlPath === '/api/sidebar-badges' && req.method === 'GET') {
    try {
      const pd = urlObj.searchParams.get('pedidos_desde');
      const rd = urlObj.searchParams.get('referidos_desde');
      let pedidos = 0, referidos = 0;
      if (pd) {
        const r1 = await pool.query('SELECT COUNT(*) AS n FROM pedidos_web WHERE created_at > $1', [pd]);
        pedidos = parseInt(r1.rows[0].n) || 0;
      }
      if (rd) {
        const r2 = await pool.query('SELECT COUNT(*) AS n FROM referidos WHERE created_at > $1', [rd]);
        referidos = parseInt(r2.rows[0].n) || 0;
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({pedidos, referidos}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // ─── PROVINCIAS VISIBLES EN CLIENTES → PROVINCIA (asignadas por asesora) ────
  if (urlPath === '/api/clientes-provincias' && req.method === 'GET') {
    try {
      const uid = parseInt(urlObj.searchParams.get('usuario_id')) || null;
      const r = uid
        ? await pool.query('SELECT usuario_id, provincia FROM clientes_provincias WHERE usuario_id=$1 ORDER BY provincia', [uid])
        : await pool.query('SELECT usuario_id, provincia FROM clientes_provincias ORDER BY usuario_id, provincia');
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/clientes-provincias' && req.method === 'POST') {
    try {
      const { usuario_id, provincia } = await bodyJSON(req);
      if (!usuario_id || !provincia) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Faltan datos'})); return; }
      await pool.query('INSERT INTO clientes_provincias(usuario_id,provincia) VALUES($1,$2) ON CONFLICT DO NOTHING', [usuario_id, provincia]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/clientes-provincias' && req.method === 'DELETE') {
    try {
      const { usuario_id, provincia } = await bodyJSON(req);
      await pool.query('DELETE FROM clientes_provincias WHERE usuario_id=$1 AND provincia=$2', [usuario_id, provincia]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── BODEGAS (stock POS y Casa) ─────────────────────────────────────────────
  // GET /api/bodegas-stock → productos con cantidad por bodega + estado del sync
  if (urlPath === '/api/bodegas-stock' && req.method === 'GET') {
    try {
      const r = await pool.query('SELECT producto_id, codigo, nombre, marca, bodega, cantidad FROM stock_bodegas ORDER BY marca, nombre');
      const porProducto = {};
      r.rows.forEach(row => {
        if (!porProducto[row.producto_id]) porProducto[row.producto_id] = {
          producto_id: row.producto_id, codigo: row.codigo, nombre: row.nombre, marca: row.marca, pos: null, casa: null
        };
        const p = porProducto[row.producto_id];
        if (/pos/i.test(row.bodega)) p.pos = parseFloat(row.cantidad);
        else if (/casa/i.test(row.bodega)) p.casa = parseFloat(row.cantidad);
      });
      const productosFiltrados = filtrarProductosBodega(Object.values(porProducto));
      // Mínimo AUTOMÁTICO: rotación mensual × (días de provisión ÷ 30) para cada bodega
      const diasProv = parseInt(await getConfigApp('bodegas_dias_provision', '15')) || 15;
      let rotBod = {};
      try { rotBod = rotacionParaBodegas(); } catch(e) {}
      productosFiltrados.forEach(pr => {
        const rot = rotBod[pr.producto_id] || 0;
        pr.rotacion = Math.round(rot*100)/100;
        pr.minimo = rot > 0 ? Math.ceil(rot * diasProv / 30) : 0;
      });
      const ultima = await getConfigApp('bodegas_ultima_sync', null);
      let resultado = null;
      try { const raw = await getConfigApp('bodegas_ultimo_resultado', null); if (raw) resultado = JSON.parse(raw); } catch(e) {}
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ productos: productosFiltrados, ultima_sync: ultima, sync: BODEGAS_SYNC,
        resultado, dias_provision: diasProv }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/bodegas/config → días de provisión para el mínimo automático (5/10/15)
  if (urlPath === '/api/bodegas/config' && req.method === 'POST') {
    try {
      const { dias } = await bodyJSON(req);
      const d = parseInt(dias);
      if (![5,10,15].includes(d)) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Días inválidos (5, 10 o 15)'})); return; }
      await setConfigApp('bodegas_dias_provision', String(d));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, dias:d}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // PUT /api/bodegas/minimo → guardar el mínimo de un producto
  if (urlPath === '/api/bodegas/minimo' && req.method === 'PUT') {
    try {
      const { producto_id, minimo } = await bodyJSON(req);
      if (!producto_id) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Falta producto_id'})); return; }
      const m = Math.max(0, parseFloat(minimo) || 0);
      await pool.query(
        `INSERT INTO stock_minimos(producto_id, minimo, actualizado_at) VALUES($1,$2,NOW())
         ON CONFLICT (producto_id) DO UPDATE SET minimo=$2, actualizado_at=NOW()`,
        [String(producto_id).substring(0,29), m]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, minimo:m}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // GET /api/bodegas/diagnostico?sku=BSK9 → qué devuelve Contifico para ese producto y
  // qué tiene guardado la app. Sirve para resolver un descuadre sin adivinar.
  if (urlPath === '/api/bodegas/diagnostico' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const sku = String(urlObj.searchParams.get('sku')||'').trim().toUpperCase();
      if (!sku) throw new Error('Falta ?sku=');
      const hit = Object.entries(catalogoProductos||{})
        .find(([,p]) => String(p.codigo||'').trim().toUpperCase() === sku);
      if (!hit) throw new Error('No encontré el SKU ' + sku + ' en el catálogo de Contifico');
      const [pid, info] = hit;
      const r = await fetch(`https://api.contifico.com/sistema/api/v1/producto/${pid}/stock/`, {
        headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
      const crudo = r.ok ? await r.json() : null;
      const g = await pool.query('SELECT bodega, cantidad, actualizado_at FROM stock_bodegas WHERE producto_id=$1 ORDER BY bodega', [pid]);

      // Rotación: de dónde sale el número que muestra el panel. Se listan las unidades
      // vendidas mes a mes de este producto, para poder ver si el problema es que no hay
      // ventas registradas, que están bajo otro id, o que se están contando otros meses.
      const porMes = {};
      Object.values(DATA_CACHE||{}).forEach(clientes => (clientes||[]).forEach(cli => {
        (cli.productos_mes||[]).forEach(pm => {
          if ((pm.id || pm.nombre) !== pid) return;
          const k = pm.anio + '-' + String(pm.mes).padStart(2,'0');
          porMes[k] = (porMes[k]||0) + (pm.cantidad||0);
        });
      }));
      const fcR = new Date().toLocaleDateString('en-CA',{timeZone:'America/Guayaquil'});
      const rot = rotacionParaBodegas();

      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, sku, producto_id: pid, nombre: info.nombre, marca: info.marca,
        http: r.status,
        contifico_todas_las_bodegas: crudo,
        contifico_total: Array.isArray(crudo) ? crudo.reduce((a,b)=>a+(parseFloat(b.cantidad)||0),0) : null,
        guardado_en_la_app: g.rows,
        rotacion: {
          fecha_corte_usada: fcR,
          valor_que_muestra_el_panel: Math.round((rot[pid]||0)*100)/100,
          unidades_vendidas_por_mes: Object.fromEntries(Object.entries(porMes).sort()),
          nota: 'Promedio mensual de 3 meses: los 2 cerrados anteriores más el mes en curso proyectado a mes completo (unidades vendidas x 30 / dia de hoy). Antes del dia 8 del mes no se proyecta y solo cuentan los meses cerrados.'
        } }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // POST /api/bodegas/sync → dispara la sincronización en segundo plano
  if (urlPath === '/api/bodegas/sync' && req.method === 'POST') {
    try {
      if (BODEGAS_SYNC.enCurso) {
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, iniciado:false, sync:BODEGAS_SYNC})); return;
      }
      sincronizarBodegas().catch(e => console.error('Error sync bodegas manual:', e.message));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, iniciado:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // GET /api/bodegas-excel?marca=TODAS|BIOSKIN|... → Excel del stock (solo cantidades)
  if (urlPath === '/api/bodegas-excel' && req.method === 'GET') {
    try {
      const marcaSel = (urlObj.searchParams.get('marca') || 'TODAS').toUpperCase();
      const r = await pool.query('SELECT producto_id, codigo, nombre, marca, bodega, cantidad FROM stock_bodegas ORDER BY marca, nombre');
      const porProducto = {};
      r.rows.forEach(row => {
        if (!porProducto[row.producto_id]) porProducto[row.producto_id] = {
          producto_id: row.producto_id, codigo: row.codigo, nombre: row.nombre, marca: row.marca, pos: null, casa: null
        };
        const pr = porProducto[row.producto_id];
        if (/pos/i.test(row.bodega)) pr.pos = parseFloat(row.cantidad);
        else if (/casa/i.test(row.bodega)) pr.casa = parseFloat(row.cantidad);
      });
      let lista = filtrarProductosBodega(Object.values(porProducto));
      if (marcaSel !== 'TODAS') {
        lista = lista.filter(pr => String(pr.marca||'').toUpperCase() === marcaSel || String(pr.marca||'').toUpperCase().replace(/\s+/g,'') === marcaSel.replace(/\s+/g,''));
      }
      const diasProvX = parseInt(await getConfigApp('bodegas_dias_provision', '15')) || 15;
      let rotX = {};
      try { rotX = rotacionParaBodegas(); } catch(e) {}
      const filas = [['Código','Producto','Marca','Rotación /mes',`Mínimo (${diasProvX}d)`,'Bodega POS','Bodega Casa']];
      lista.forEach(pr => {
        const rot = rotX[pr.producto_id] || 0;
        const minA = rot > 0 ? Math.ceil(rot * diasProvX / 30) : 0;
        filas.push([pr.codigo||'', pr.nombre||'', pr.marca||'', Math.round(rot*100)/100, minA, pr.pos!=null?pr.pos:'', pr.casa!=null?pr.casa:'']);
      });
      const ws = XLSX.utils.aoa_to_sheet(filas);
      ws['!cols'] = [{wch:12},{wch:55},{wch:14},{wch:12},{wch:12},{wch:12},{wch:12}];
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Stock');
      const buf = XLSX.write(wb, { type:'buffer', bookType:'xlsx' });
      const nombreArchivo = 'STOCK_BODEGAS' + (marcaSel!=='TODAS' ? '_'+marcaSel.replace(/[^A-Z0-9]/g,'_') : '') + '.xlsx';
      res.writeHead(200,{
        'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition':'attachment; filename="'+nombreArchivo+'"',
        'Cache-Control':'no-cache'
      });
      res.end(buf);
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  // ─── NOTAS DE KPIs CONTROL (una por panel y por mes) ────────────────────────
  if (urlPath === '/api/kpis-control-notas' && req.method === 'GET') {
    try {
      const mesK = urlObj.searchParams.get('mes') || '';
      const r = await pool.query('SELECT panel, texto FROM kpis_control_notas WHERE mes_key=$1', [mesK]);
      const notas = {};
      r.rows.forEach(x => { notas[x.panel] = x.texto || ''; });
      // Herencia: los paneles sin nota propia en este mes muestran la última nota escrita
      // en cualquier mes anterior (las reglas siguen vigentes hasta que se cambien)
      try {
        const rPrev = await pool.query(
          `SELECT DISTINCT ON (panel) panel, texto FROM kpis_control_notas
           WHERE mes_key < $1 AND texto <> '' ORDER BY panel, mes_key DESC`, [mesK]);
        rPrev.rows.forEach(x => { if (!notas[x.panel]) notas[x.panel] = x.texto || ''; });
      } catch(e) {}
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, notas }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/kpis-control-notas' && req.method === 'POST') {
    try {
      const { mes, panel, texto } = await bodyJSON(req);
      if (!mes || !panel) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Faltan datos'})); return; }
      await pool.query(
        `INSERT INTO kpis_control_notas(mes_key, panel, texto, actualizado_at) VALUES($1,$2,$3,NOW())
         ON CONFLICT (mes_key, panel) DO UPDATE SET texto=$3, actualizado_at=NOW()`,
        [String(mes).substring(0,7), String(panel).substring(0,29), String(texto||'').substring(0,2000)]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── VIÁTICOS: tarifario por provincia/ciudad (solo admin edita) ────────────
  // Clientas de Contifico (ya compraron) por provincia, para el panel de Viáticos.
  // Provincia: Excel de provincias (RUC) > dirección de la ficha > su ficha de Mercately.
  if (urlPath === '/api/contifico/clientes-por-provincia' && req.method === 'GET') {
    try {
      const rc = await pool.query(`SELECT p.id, p.ident, p.direccion,
          (SELECT COALESCE(et.provincia, mc.provincia) FROM contifico_tel t JOIN mercately_clientes mc ON mc.tel_norm = t.tel_norm
             LEFT JOIN mcy_etiquetas et ON et.cliente_id = mc.id
            WHERE t.persona_id = p.id AND COALESCE(et.provincia, mc.provincia) IS NOT NULL LIMIT 1) AS prov_mcy
        FROM contifico_personas p`);
      const out = {};
      rc.rows.forEach(x => { const pv = resolverProvinciaCliente(x.ident, x.id, x.direccion) || x.prov_mcy || 'SIN PROVINCIA'; out[pv] = (out[pv] || 0) + 1; });
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, porProvincia: out, provincias: PROVINCIAS_NOMBRE, total: rc.rows.length }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/viaticos-tarifas' && req.method === 'GET') {
    try {
      const r = await pool.query('SELECT id, provincia, ciudad, googlemaps, dias, desayuno, almuerzo, cena, hotel, transporte, taxi FROM viaticos_tarifas ORDER BY provincia, ciudad');
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/viaticos-tarifas' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      if (!String(b.provincia||'').trim() || !String(b.ciudad||'').trim()) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Provincia y ciudad son obligatorias'})); return;
      }
      const n = v => Math.max(0, parseFloat(v) || 0);
      const r = await pool.query(
        `INSERT INTO viaticos_tarifas(provincia,ciudad,googlemaps,dias,desayuno,almuerzo,cena,hotel,transporte,taxi)
         VALUES($1,$2,$3,$4,$5,$6,$7,$8,$9,$10) RETURNING id`,
        [String(b.provincia).trim().substring(0,90), String(b.ciudad).trim().substring(0,190),
         n(b.googlemaps), n(b.dias), n(b.desayuno), n(b.almuerzo), n(b.cena), n(b.hotel), n(b.transporte), n(b.taxi)]
      );
      if (n(b.googlemaps) > 0) await pool.query('INSERT INTO googlemaps_historial(tarifa_id,valor) VALUES($1,$2)', [r.rows[0].id, n(b.googlemaps)]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, id:r.rows[0].id}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (/^\/api\/viaticos-tarifas\/\d+$/.test(urlPath) && req.method === 'PUT') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      const b = await bodyJSON(req);
      const CAMPOS = ['provincia','ciudad','googlemaps','dias','desayuno','almuerzo','cena','hotel','transporte','taxi'];
      const sets = []; const params = []; let i = 1;
      CAMPOS.forEach(c => {
        if (c in b) {
          sets.push(c+'=$'+(i++));
          params.push(['provincia','ciudad'].includes(c) ? String(b[c]).trim().substring(0,190) : Math.max(0, parseFloat(b[c])||0));
        }
      });
      if (sets.length === 0) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Sin campos'})); return; }
      // Historial GoogleMaps: registrar solo si el valor cambia
      let gmapsNuevo = null;
      if ('googlemaps' in b) {
        const nv = Math.max(0, parseFloat(b.googlemaps) || 0);
        const cur = await pool.query('SELECT googlemaps FROM viaticos_tarifas WHERE id=$1', [id]);
        if (cur.rows.length && parseFloat(cur.rows[0].googlemaps || 0) !== nv) gmapsNuevo = nv;
      }
      params.push(id);
      await pool.query('UPDATE viaticos_tarifas SET '+sets.join(', ')+' WHERE id=$'+i, params);
      if (gmapsNuevo !== null) await pool.query('INSERT INTO googlemaps_historial(tarifa_id,valor) VALUES($1,$2)', [id, gmapsNuevo]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (/^\/api\/googlemaps-historial\/\d+$/.test(urlPath) && req.method === 'GET') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      const r = await pool.query(
        "SELECT valor, TO_CHAR(fecha AT TIME ZONE 'America/Guayaquil','DD/MM/YYYY HH24:MI') AS fecha, TO_CHAR(fecha AT TIME ZONE 'America/Guayaquil','DD/MM') AS fecha_corta FROM googlemaps_historial WHERE tarifa_id=$1 ORDER BY id ASC",
        [id]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (/^\/api\/viaticos-tarifas\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      await pool.query('DELETE FROM viaticos_tarifas WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── TESTERS ENTREGADOS A ASESORAS (con histórico) ──────────────────────────
  if (urlPath === '/api/testers-asesoras' && req.method === 'GET') {
    try {
      const r = await pool.query(
        `SELECT id, producto_id, asesora, TO_CHAR(entregado_at,'YYYY-MM-DD') AS fecha
         FROM testers_asesoras ORDER BY entregado_at ASC, id ASC`);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/testers-asesoras' && req.method === 'POST') {
    try {
      const { producto_id, asesora } = await bodyJSON(req);
      if (!producto_id || !String(asesora||'').trim()) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Faltan datos'})); return;
      }
      const info = catalogoProductos[producto_id] || {};
      const hoyE = new Date().toLocaleDateString('en-CA',{timeZone:'America/Guayaquil'});
      const r = await pool.query(
        `INSERT INTO testers_asesoras(producto_id, codigo, nombre, marca, asesora, entregado_at)
         VALUES($1,$2,$3,$4,$5,$6) RETURNING id, TO_CHAR(entregado_at,'YYYY-MM-DD') AS fecha`,
        [String(producto_id).substring(0,29), info.codigo||'', info.nombre||'', info.marca||'',
         String(asesora).trim().substring(0,250), hoyE]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, id:r.rows[0].id, fecha:r.rows[0].fecha}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (/^\/api\/testers-asesoras\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      await pool.query('DELETE FROM testers_asesoras WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── LOTES (caducidades con baja FIFO automática contra el stock real) ──────
  // GET /api/lotes → lotes por producto con restante FIFO, meses para agotar y semáforo
  if (urlPath === '/api/lotes' && req.method === 'GET') {
    try {
      const rl = await pool.query(
        `SELECT id, producto_id, codigo, nombre, marca, lote, TO_CHAR(fecha_caducidad,'YYYY-MM-DD') AS caduca, cantidad,
                TO_CHAR(COALESCE(cantidad_desde, created_at) AT TIME ZONE 'America/Guayaquil','YYYY-MM-DD') AS desde,
                TO_CHAR(created_at AT TIME ZONE 'America/Guayaquil','YYYY-MM-DD') AS ingreso
         FROM lotes
         -- FIFO: el lote que ENTRÓ primero es el que sale primero. Se ordena por la fecha en
         -- que se registró (no por la de la última corrección de cantidad, que no lo hace
         -- más nuevo); a igual fecha de entrada, el que caduca antes.
         ORDER BY producto_id, created_at ASC, fecha_caducidad ASC, id ASC`);
      // Stock actual por producto (POS + Casa)
      const rs = await pool.query('SELECT producto_id, cantidad FROM stock_bodegas');
      const stockPor = {};
      rs.rows.forEach(x => { stockPor[x.producto_id] = (stockPor[x.producto_id]||0) + (parseFloat(x.cantidad)||0); });
      // Rotación mensual (misma que Proyección)
      let rotacion = {};
      try {
        // Para caducidades el corte relevante es HOY, no la fecha del Excel de inventario:
        // se está decidiendo qué promocionar ahora.
        const fc = new Date().toLocaleDateString('en-CA',{timeZone:'America/Guayaquil'});
        rotacion = calcularRotacionMensual(fc, {
          meses: parseInt(urlObj.searchParams.get('meses')) || 3,
          incluirMesActual: urlObj.searchParams.get('proyectar') === '1'
        });
      } catch(e) {}
      const hoyMs = new Date(new Date().toLocaleDateString('en-CA',{timeZone:'America/Guayaquil'}) + 'T12:00:00').getTime();
      // Unidades vendidas por producto y mes (las mismas ventas que usa la rotación)
      const vendidoMes = {};
      Object.values(DATA_CACHE||{}).forEach(cl => (cl||[]).forEach(c => (c.productos_mes||[]).forEach(pm => {
        const k = pm.id || pm.nombre; if (!k) return;
        const m = pm.anio + '-' + String(pm.mes).padStart(2,'0');
        (vendidoMes[k] = vendidoMes[k] || {})[m] = (vendidoMes[k][m] || 0) + (+pm.cantidad || 0);
      })));
      const hoyISO = new Date().toLocaleDateString('en-CA',{timeZone:'America/Guayaquil'});
      // Agrupar lotes por producto
      const porLote = {};
      rl.rows.forEach(l => { (porLote[l.producto_id] = porLote[l.producto_id] || []).push(l); });
      // Base: TODOS los productos del catálogo de las 4 marcas (mismo filtro que Bodegas),
      // tengan o no lotes registrados
      const baseCatalogo = filtrarProductosBodega(
        Object.entries(catalogoProductos || {}).map(([id, info]) => ({
          producto_id: id, codigo: info.codigo||'', nombre: info.nombre||'', marca: info.marca||''
        }))
      );
      // Incluir también productos con lotes que ya no estén en el catálogo (no perder datos)
      const idsBase = new Set(baseCatalogo.map(b => b.producto_id));
      Object.keys(porLote).forEach(pid => {
        if (!idsBase.has(pid)) {
          const l0 = porLote[pid][0];
          baseCatalogo.push({ producto_id: pid, codigo: l0.codigo, nombre: l0.nombre, marca: l0.marca });
        }
      });
      const productos = baseCatalogo.map(base => {
        const pid = base.producto_id;
        const lts = porLote[pid] || [];
        const stock = Math.max(0, stockPor[pid] || 0);
        const rot = rotacion[pid] || 0;
        // BAJA DÍA A DÍA (FIFO: sale primero el lote que entró primero; los lotes ya vienen
        // en ese orden desde la consulta).
        // Antes el stock se repartía del lote más nuevo al más viejo y lo que sobraba se
        // daba por "sin lote". Cuando había stock sin lote, ESO absorbía todas las ventas
        // y los lotes registrados nunca bajaban (BSK23: lote 983 siempre en 210).
        // Ahora cada lote empieza con su cantidad en la fecha en que se registró y, día a
        // día, las ventas posteriores salen del lote que caduca primero. Las ventas de cada
        // mes se reparten parejo entre sus días (Contifico las da por mes y producto).
        // (Primera versión usaba FEFO —el que caduca primero—; se cambió a FIFO a pedido.)
        // Al final se cuadra contra el stock real de Bodegas, que es la verdad física.
        const restantes = lts.map(l => parseFloat(l.cantidad) || 0);
        const vendidoLote = new Array(lts.length).fill(0);
        if (lts.length) {
          const vm = vendidoMes[pid] || {};
          const inicio = lts.reduce((a, l) => (l.desde && l.desde < a ? l.desde : a), hoyISO);
          const d = new Date(inicio + 'T12:00:00'); d.setDate(d.getDate() + 1);   // desde el día siguiente al registro
          const [hA, hM, hD] = hoyISO.split('-').map(Number);
          while (true) {
            const iso = d.toLocaleDateString('en-CA');
            if (iso > hoyISO) break;
            const mk = iso.substring(0,7);
            const esMesActual = (d.getFullYear() === hA && d.getMonth()+1 === hM);
            const diasActivos = esMesActual ? hD : new Date(d.getFullYear(), d.getMonth()+1, 0).getDate();
            let delDia = (vm[mk] || 0) / diasActivos;
            for (let i = 0; i < lts.length && delDia > 1e-9; i++) {
              if (!(lts[i].desde < iso) || restantes[i] <= 0) continue;     // aún no existía, o ya se acabó (FIFO: i=0 es el más antiguo)
              const s = Math.min(restantes[i], delDia);
              restantes[i] -= s; vendidoLote[i] += s; delDia -= s;
            }
            d.setDate(d.getDate() + 1);
          }
        }
        // Cuadre con el stock físico: si quedan más unidades en los lotes que en bodega,
        // la diferencia salió (muestras, testers, ajustes) y se descuenta también del lote
        // más antiguo. Si en bodega hay más, ese excedente es stock sin lote registrado.
        let enLotes = restantes.reduce((a,b)=>a+b, 0);
        let exceso = enLotes - stock;
        const ajusteLote = new Array(lts.length).fill(0);   // lo que se quitó para cuadrar con bodega
        for (let i = 0; i < lts.length && exceso > 1e-9; i++) {
          const s = Math.min(restantes[i], exceso); restantes[i] -= s; exceso -= s; ajusteLote[i] += s;
        }
        enLotes = restantes.reduce((a,b)=>a+b, 0);
        const porAsignar = Math.max(0, stock - enLotes);
        // porAsignar > 0 = hay stock sin lote registrado (se informa aparte)
        let acumulado = 0;
        const MARGEN_COMERCIAL_MESES = 4; // los productos deben venderse 4 meses antes de caducar
        const lotes = lts.map((l, i) => {
          const restante = restantes[i];
          acumulado += restante;
          const fechaCad = new Date(l.caduca + 'T12:00:00');
          const mesesCaducidad = (fechaCad.getTime() - hoyMs) / (30.44*24*60*60*1000);
          // Límite de venta: 4 meses antes de la caducidad
          const fechaLimite = new Date(fechaCad); fechaLimite.setMonth(fechaLimite.getMonth() - MARGEN_COMERCIAL_MESES);
          const mesesLimite = mesesCaducidad - MARGEN_COMERCIAL_MESES;
          const mesesAgotar = restante === 0 ? 0 : (rot > 0 ? acumulado / rot : 99);
          let estado = 'verde';
          if (restante === 0) estado = 'agotado';
          else if (mesesCaducidad < 0) estado = 'caducado';
          else if (mesesAgotar > mesesLimite) estado = 'rojo';       // no alcanza antes del límite de venta
          else if (mesesAgotar > mesesLimite * 0.75) estado = 'amarillo';
          return {
            id: l.id, lote: l.lote, caduca: l.caduca,
            limite_venta: fechaLimite.toISOString().substring(0,10),
            cantidad: parseFloat(l.cantidad)||0,
            desde: l.desde, ingreso: l.ingreso,
            vendido: Math.round(vendidoLote[i]),
            ajuste: Math.round(ajusteLote[i]),
            restante: Math.round(restante),                 // unidades enteras
            meses_agotar: Math.round(mesesAgotar*10)/10,
            meses_caducidad: Math.round(mesesCaducidad*10)/10,
            meses_limite: Math.round(mesesLimite*10)/10,
            estado
          };
        });
        return {
          producto_id: pid, codigo: base.codigo, nombre: base.nombre, marca: base.marca,
          stock, rotacion: Math.round(rot*100)/100,
          sin_lote: lts.length ? Math.round(porAsignar) : 0,
          lotes
        };
      }).sort((a,b) => String(a.nombre||'').localeCompare(String(b.nombre||'')));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ productos, rotacion_meta: rotacion.__meta || null }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  function normalizarFechaCaducidad(f){
    const str = String(f||'').trim();
    if (/^\d{4}-\d{2}$/.test(str)) {
      const [a, m] = str.split('-').map(Number);
      const ultimoDia = new Date(a, m, 0).getDate();
      return `${a}-${String(m).padStart(2,'0')}-${ultimoDia}`;
    }
    return str;
  }
  // POST /api/lotes → registrar un lote
  if (urlPath === '/api/lotes' && req.method === 'POST') {
    try {
      const { producto_id, lote, fecha_caducidad, cantidad } = await bodyJSON(req);
      const cant = parseFloat(cantidad) || 0;
      if (!producto_id || !String(lote||'').trim() || !fecha_caducidad || cant <= 0) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Se requiere producto, número de lote, fecha de caducidad y cantidad mayor a 0'})); return;
      }
      const info = catalogoProductos[producto_id] || {};
      await pool.query(
        `INSERT INTO lotes(producto_id, codigo, nombre, marca, lote, fecha_caducidad, cantidad, cantidad_desde)
         VALUES($1,$2,$3,$4,$5,$6,$7,NOW())`,
        [String(producto_id).substring(0,29), info.codigo||'', info.nombre||'', info.marca||'',
         String(lote).trim().substring(0,90), normalizarFechaCaducidad(fecha_caducidad), cant]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // PUT /api/lotes/:id → editar lote (número, caducidad, cantidad — dinámico)
  if (/^\/api\/lotes\/\d+$/.test(urlPath) && req.method === 'PUT') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      const body = await bodyJSON(req);
      const sets = []; const params = []; let i = 1;
      if ('lote' in body) {
        if (!String(body.lote||'').trim()) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'El número de lote es obligatorio'})); return; }
        sets.push('lote=$'+(i++)); params.push(String(body.lote).trim().substring(0,90));
      }
      if ('fecha_caducidad' in body && body.fecha_caducidad) { sets.push('fecha_caducidad=$'+(i++)); params.push(normalizarFechaCaducidad(body.fecha_caducidad)); }
      if ('cantidad' in body) {
        const c = parseFloat(body.cantidad)||0;
        if (c <= 0) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Cantidad inválida'})); return; }
        sets.push('cantidad=$'+(i++)); params.push(c);
        // Corregir la cantidad = "hoy quedan estas": las ventas se vuelven a contar desde hoy
        sets.push('cantidad_desde=NOW()');
      }
      if (sets.length === 0) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Sin campos'})); return; }
      params.push(id);
      await pool.query('UPDATE lotes SET '+sets.join(', ')+' WHERE id=$'+i, params);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // DELETE /api/lotes/:id
  if (/^\/api\/lotes\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      await pool.query('DELETE FROM lotes WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── CLIENTES REASIGNADOS (historial bajo otra vendedora) ───────────────────
  if (urlPath === '/api/clientes-reasignados' && req.method === 'GET') {
    try {
      const r = await pool.query('SELECT id, cliente_ruc, cliente_nombre, vendedora_destino FROM clientes_reasignados ORDER BY id DESC');
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/clientes-reasignados' && req.method === 'POST') {
    try {
      const { cliente_ruc, cliente_nombre, vendedora_destino } = await bodyJSON(req);
      const digits = String(cliente_ruc||'').replace(/\D/g,'');
      if ((digits.length !== 10 && digits.length !== 13) || !vendedora_destino) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Se requiere cédula (10) o RUC (13) y vendedora destino'})); return;
      }
      await pool.query(
        `INSERT INTO clientes_reasignados(cliente_ruc, cliente_nombre, vendedora_destino) VALUES($1,$2,$3)
         ON CONFLICT (cliente_ruc) DO UPDATE SET cliente_nombre=$2, vendedora_destino=$3`,
        [digits, String(cliente_nombre||'').substring(0,490), String(vendedora_destino).substring(0,250)]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (/^\/api\/clientes-reasignados\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      await pool.query('DELETE FROM clientes_reasignados WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── INSTITUTOS (compras de alumnas) ────────────────────────────────────────
  // GET /api/institutos-compras?anio=&mes= → compras del mes de las alumnas con instituto
  if (urlPath === '/api/institutos-compras' && req.method === 'GET') {
    try {
      const anio = parseInt(urlObj.searchParams.get('anio')) || new Date().getFullYear();
      const mes = parseInt(urlObj.searchParams.get('mes')) || (new Date().getMonth() + 1);
      const inicio = `${anio}-${String(mes).padStart(2,'0')}-01`;
      const ra = await pool.query("SELECT cedula, ruc, razon_social, instituto FROM personas WHERE instituto IS NOT NULL AND instituto<>''");
      const alumnas = ra.rows;
      const rf = await pool.query(
        `SELECT TO_CHAR(fecha,'YYYY-MM-DD') AS fecha_dia, documento, cliente_nombre, cedula_ruc, subtotal
         FROM facturas_detalle
         WHERE fecha >= $1::date AND fecha < ($1::date + INTERVAL '1 month')
         ORDER BY fecha DESC, id DESC`, [inicio]);
      const norm = x => String(x||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().replace(/[^A-Z ]/g,' ').replace(/\s+/g,' ').trim();
      const porCed = {}; const porNombre = [];
      alumnas.forEach(a => {
        const ced = String(a.cedula||'').replace(/\D/g,'');
        const ruc = String(a.ruc||'').replace(/\D/g,'');
        if (ced) porCed[ced] = a;
        if (ruc) { porCed[ruc] = a; if (ruc.length === 13) porCed[ruc.substring(0,10)] = a; }
        const n = norm(a.razon_social);
        if (n) porNombre.push({ n, ancla: n.split(' ').slice(0,2).join(' '), a });
      });
      const compras = [];
      rf.rows.forEach(f => {
        let alum = null;
        const ced = String(f.cedula_ruc||'').replace(/\D/g,'');
        if (ced) alum = porCed[ced] || (ced.length === 13 ? porCed[ced.substring(0,10)] : null);
        if (!alum) {
          const n = norm(f.cliente_nombre);
          if (n) {
            const anclaF = n.split(' ').slice(0,2).join(' ');
            const m = porNombre.find(x => x.n === n || (anclaF.length >= 7 && (x.n.startsWith(anclaF) || n.startsWith(x.ancla))));
            if (m) alum = m.a;
          }
        }
        if (alum) compras.push({ fecha: f.fecha_dia, documento: f.documento, cliente: f.cliente_nombre, instituto: alum.instituto, subtotal: parseFloat(f.subtotal||0) });
      });
      const totales = {};
      compras.forEach(c => { if(!totales[c.instituto]) totales[c.instituto] = { total:0, compras:0 }; totales[c.instituto].total += c.subtotal; totales[c.instituto].compras++; });
      const campo = await getConfigApp('instituto_campo', 'adicional2_cliente');
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ alumnas: alumnas.length, compras, totales, campo, ultima_sync: INSTITUTOS_ULTIMA_SYNC }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/institutos/sync → sincronizar alumnas desde Contifico ahora
  if (urlPath === '/api/institutos/sync' && req.method === 'POST') {
    try {
      const resultado = await sincronizarInstitutos();
      res.writeHead(resultado.ok ? 200 : 500,{'Content-Type':'application/json'}); res.end(JSON.stringify(resultado));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // POST /api/institutos/campo {campo} → configurar cuál adicional*_cliente es "Instituto"
  if (urlPath === '/api/institutos/campo' && req.method === 'POST') {
    try {
      const { campo } = await bodyJSON(req);
      if (!CAMPOS_ADICIONALES.includes(campo)) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Campo inválido'})); return;
      }
      await setConfigApp('instituto_campo', campo);
      const resultado = await sincronizarInstitutos();
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, ...resultado}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── ARTÍCULOS Y SUMINISTROS DE OFICINA (kardex simple) ──
  if (urlPath === '/api/articulos' && req.method === 'GET') {
    try {
      const r = await pool.query(`
        SELECT a.id, a.nombre, a.categoria,
          COALESCE(SUM(m.cantidad),0) AS stock,
          TO_CHAR(MAX(CASE WHEN m.tipo='ajuste' THEN m.fecha END) AT TIME ZONE 'America/Guayaquil','DD/MM/YYYY') AS ultima_revision
        FROM articulos a
        LEFT JOIN articulos_movimientos m ON m.articulo_id = a.id
        WHERE a.activo = true
        GROUP BY a.id, a.nombre, a.categoria
        ORDER BY a.categoria, a.nombre`);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (urlPath === '/api/articulos' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const nombre = String(b.nombre||'').trim().substring(0,290);
      if (!nombre) throw new Error('El nombre es obligatorio');
      const r = await pool.query('INSERT INTO articulos(nombre, categoria) VALUES($1,$2) RETURNING id',
        [nombre, String(b.categoria||'').trim().substring(0,90)]);
      const inicial = parseFloat(b.stock_inicial);
      if (!isNaN(inicial) && inicial > 0) {
        await pool.query("INSERT INTO articulos_movimientos(articulo_id,tipo,cantidad,nota,usuario) VALUES($1,'entrada',$2,'Stock inicial',$3)",
          [r.rows[0].id, inicial, String(b.usuario||'').substring(0,250)]);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, id:r.rows[0].id}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (/^\/api\/articulos\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      await pool.query('UPDATE articulos SET activo=false WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (/^\/api\/articulos\/\d+\/movimientos$/.test(urlPath) && req.method === 'GET') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const r = await pool.query(
        "SELECT tipo, cantidad, nota, usuario, TO_CHAR(fecha AT TIME ZONE 'America/Guayaquil','DD/MM/YYYY HH24:MI') AS fecha FROM articulos_movimientos WHERE articulo_id=$1 ORDER BY id DESC LIMIT 100", [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  if (/^\/api\/articulos\/\d+\/movimiento$/.test(urlPath) && req.method === 'POST') {
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const b = await bodyJSON(req);
      const cant = parseFloat(b.cantidad);
      if (isNaN(cant) || cant <= 0) throw new Error('Cantidad inválida');
      await pool.query("INSERT INTO articulos_movimientos(articulo_id,tipo,cantidad,nota,usuario) VALUES($1,'entrada',$2,$3,$4)",
        [id, cant, String(b.nota||'').substring(0,490), String(b.usuario||'').substring(0,250)]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/articulos/revision' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const conteos = b.conteos || {};
      const usuario = String(b.usuario||'').substring(0,250);
      let ajustes = 0;
      for (const [idStr, cantStr] of Object.entries(conteos)) {
        const id = parseInt(idStr);
        const conteo = parseFloat(cantStr);
        if (isNaN(id) || isNaN(conteo) || conteo < 0) continue;
        const rs = await pool.query('SELECT COALESCE(SUM(cantidad),0) AS stock FROM articulos_movimientos WHERE articulo_id=$1', [id]);
        const stock = parseFloat(rs.rows[0].stock) || 0;
        const dif = Math.round((conteo - stock) * 100) / 100;
        await pool.query("INSERT INTO articulos_movimientos(articulo_id,tipo,cantidad,nota,usuario) VALUES($1,'ajuste',$2,$3,$4)",
          [id, dif, `Revisión física: contado ${conteo}, teórico ${stock}` + (dif !== 0 ? ` (diferencia ${dif > 0 ? '+' : ''}${dif})` : ' (sin diferencia)'), usuario]);
        ajustes++;
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, ajustes}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/articulos-excel' && req.method === 'GET') {
    try {
      const r = await pool.query(`
        SELECT a.nombre, a.categoria, COALESCE(SUM(m.cantidad),0) AS stock,
          TO_CHAR(MAX(CASE WHEN m.tipo='ajuste' THEN m.fecha END) AT TIME ZONE 'America/Guayaquil','DD/MM/YYYY') AS ultima_revision
        FROM articulos a LEFT JOIN articulos_movimientos m ON m.articulo_id = a.id
        WHERE a.activo = true GROUP BY a.id, a.nombre, a.categoria ORDER BY a.categoria, a.nombre`);
      const filas = [['Artículo','Categoría','Stock actual','Última revisión','Conteo físico']];
      r.rows.forEach(x => filas.push([x.nombre, x.categoria||'', parseFloat(x.stock), x.ultima_revision||'', '']));
      const ws = XLSX.utils.aoa_to_sheet(filas);
      ws['!cols'] = [{wch:45},{wch:18},{wch:12},{wch:14},{wch:14}];
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Articulos');
      const buf = XLSX.write(wb, { type:'buffer', bookType:'xlsx' });
      res.writeHead(200,{
        'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition':'attachment; filename="ARTICULOS_OFICINA.xlsx"',
        'Cache-Control':'no-cache'
      });
      res.end(buf);
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }

  if (urlPath === '/api/pedidos-web/completar-cedulas' && req.method === 'POST') {
    try {
      const lim = parseInt(urlObj.searchParams.get('limite')) || 50;
      const r = await completarPedidosDesdeWoo(lim);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  
// ─── IMPORTACIONES ────────────────────────────────────────────────────────────────
// Lee la liquidación de importación (un Excel por marca y por embarque) y deja resueltos
// los totales, el desglose por categoría de gasto y el detalle por producto.
//
// La pregunta que responde todo esto: un euro de producto en origen, ¿cuántos dólares
// cuesta puesto en bodega? De ahí sale el % de encarecimiento.

// Los nombres de las líneas de gasto cambian entre marcas y entre embarques, así que se
// normalizan contra ocho categorías. Lo que no cruza NO se descarta: cae en "Sin clasificar"
// y se muestra en pantalla, porque un gasto perdido en silencio desvía el costo real.
const CATEGORIAS_IMPO = [
  ['Producto (FOB)',        /PRODUCTO.*FOB|^FOB/],
  ['Flete internacional',   /TRANSPORTE Y EMBALAJE|EMBALAJE EXTERIOR|^BL$|FLETE INTERNACIONAL|FLETE AEREO|AEREO INTERNACIONAL|GASTOS EN ORIGEN|MARITIMO|MARÍTIMO/],
  ['Tributos aduaneros',    /ADVALOREM|AD VALOREM|FODINFA|ARANCEL|SALVAGUARDIA/],
  ['Impuestos financieros', /SALIDA DE DIVISAS|\bISD\b|SERVICIOS FINANCIEROS|BANCARIO/],
  ['Seguro',                /POLIZA|PÓLIZA|SEGURO/],
  ['Agenciamiento y aduana',/AGENDAMIENTO|AGENCIAMIENTO|BODEGAJE|DESCONSOLIDACION|DESCONSOLIDACIÓN|ADUANA|NACIONALIZACION|NACIONALIZACIÓN|SERVICIOS LOGISTICOS|SERVICIOS LOGÍSTICOS/],
  ['Gastos portuarios',     /PORTUARIO|OPERATIVO|ADMINISTRACION|ADMINISTRACIÓN|RECARGO|NAVIERA|MANEJO DE CARGA|GASTOS LOCALES|COLLECT FEE|^SELLO/],
  ['Transporte interno',    /FLETE INTERNO|TRANSPORTE INTERNO|TRANSPORTE LOCAL/]
];

const NOMBRES_CATEGORIA_IMPO = CATEGORIAS_IMPO.map(x => x[0]);

// Clave con la que se recuerda un nombre de gasto: sin tildes, en mayúsculas y sin
// espacios de más. Así "Flete Interno " y "FLETE  INTERNO" son el mismo nombre.
function claveGasto(txt){
  return String(txt||'').normalize('NFD').replace(/[̀-ͯ]/g,'')
    .toUpperCase().replace(/\s+/g,' ').trim();
}

// mapa = nombres que el usuario ya clasificó a mano. Manda sobre las reglas automáticas,
// porque él sabe mejor que un patrón qué es cada gasto de su contadora.
function categoriaDeGasto(txt, mapa){
  const t = claveGasto(txt);
  if (!t) return null;
  if (/^TOTAL/.test(t)) return null;                       // fila de totales, no es gasto
  // Descuentos y compensaciones del proveedor: NO son un costo. El FOB en dólares que
  // trae la liquidación ya viene neto de ellos, así que contarlos sumaría dos veces.
  if (/DESCUENTO|COMPENSACION|NOTA DE CREDITO|TITULO GRATUITO|GRATUITO|BONIFICACION/.test(t)) return 'DESCUENTO';
  if (mapa && mapa[t]) return mapa[t];
  if (/IVA/.test(t) && /IMPORTACION/.test(t)) return 'IVA';  // crédito tributario
  for (const [nombre, re] of CATEGORIAS_IMPO) if (re.test(t)) return nombre;
  return 'Sin clasificar';
}

// Recalcula el desglose desde las líneas originales. Se hace en cada lectura, no al subir:
// así, cuando se clasifica un nombre nuevo, TODAS las importaciones viejas que lo traían
// se recategorizan solas, sin volver a subir nada.
function categoriasDesdeGastos(gastos, mapa){
  const out = {}; let iva = 0, descuento = 0;
  (gastos || []).forEach(g => {
    const cat = categoriaDeGasto(g.nombre, mapa);
    if (!cat) return;
    // El signo lo escribe cada contadora a su manera: unas ponen el descuento en
    // positivo y otras en negativo ("DESCUENTO NSOs  -5943.33"). Un descuento SIEMPRE
    // rebaja el producto, así que se toma su valor absoluto. Sin esto, un descuento
    // negativo se sumaba al FOB y la importación salía por el doble de lo que costó.
    if (cat === 'DESCUENTO') { descuento += Math.abs(+g.total || 0); return; }
    if (cat === 'IVA' || cat === 'IVA (crédito tributario)') { iva += (+g.iva || +g.valor || 0); return; }
    iva += (+g.iva || 0);
    const monto = (+g.total || 0) || (+g.valor || 0);
    if (monto) out[cat] = (out[cat] || 0) + monto;
  });
  // El descuento del proveedor rebaja el producto, no es un gasto aparte
  if (descuento && out['Producto (FOB)']) out['Producto (FOB)'] = Math.max(out['Producto (FOB)'] - descuento, 0);
  return { categorias: out, iva_recuperable: Math.round(iva*100)/100 };
}

const _num = v => {
  if (v === null || v === undefined) return 0;
  const n = parseFloat(String(v).replace(/[^0-9.\-]/g,''));
  return isNaN(n) ? 0 : n;
};

function parsearLiquidacion(buffer, mapaAprendido, nombreArchivo){
  const wb = XLSX.read(buffer, { type:'buffer', cellDates:true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const F = XLSX.utils.sheet_to_json(ws, { header:1, defval:null, raw:true });
  const txt = (r,c) => String((F[r] && F[r][c]) != null ? F[r][c] : '').trim();

  // ── Cabecera: se busca por etiqueta en CUALQUIER columna de las primeras filas ──
  // Cada contadora arma el encabezado a su manera (a veces la etiqueta no está en la
  // columna A, a veces el valor está dos celdas más allá), así que se rastrea todo.
  const norm = t => String(t==null?'':t).normalize('NFD').replace(/[̀-ͯ]/g,'')
                     .toUpperCase().replace(/\s+/g,' ').trim();
  const cab = { marca:'', numero:'', fecha:null, unidades:0 };
  const filasCab = Math.min(40, F.length);
  for (let i = 0; i < filasCab; i++) {
    const fila = F[i] || [];
    for (let j = 0; j < fila.length; j++) {
      const et = norm(fila[j]).replace(/[:.]+$/,'');
      if (!et) continue;
      // valor = primera celda no vacía a la derecha de la etiqueta
      let val = null;
      for (let k = j + 1; k < fila.length; k++) {
        if (fila[k] !== null && String(fila[k]).trim() !== '') { val = fila[k]; break; }
      }
      if (val == null) continue;
      if (/LIQUIDACION DE IMPORTACION|^N.? ?LIQUIDACION|^LIQUIDACION$|IMPORTACION N/.test(et) && !cab.numero)
        cab.numero = String(val).trim();
      else if (/FECHA DE LIQUIDACION|^FECHA$/.test(et) && !cab.fecha) {
        const d = (val instanceof Date) ? val : new Date(String(val));
        if (!isNaN(d)) cab.fecha = d.toISOString().substring(0,10);
      }
      else if (/^MA+RCA$|^MA+RCAS$|^MARCA DEL PRODUCTO$|^PROVEEDOR$/.test(et) && !cab.marca)
        cab.marca = String(val).trim();
      else if (/UNIDADES IMPORTADAS|CANTIDAD(ES)? (DE )?UNIDADES|^TOTAL UNIDADES$|^UNIDADES$/.test(et) && !cab.unidades)
        cab.unidades = Math.round(_num(val));
    }
  }
  // Respaldo: si no vino la etiqueta MARCA, se busca el nombre de una marca conocida
  // en el encabezado o, en último caso, en el nombre del archivo (lo pone quien sube).
  if (!cab.marca) {
    const conocidas = ['ERAYBA','ZIAJA PRO','ZIAJA','BIOSKIN','ZENACTIVE'];
    let enc = '';
    for (let i = 0; i < filasCab; i++) enc += ' ' + (F[i]||[]).map(norm).join(' ');
    enc += ' ' + norm(nombreArchivo || '');
    const hit = conocidas.find(m => enc.includes(m));
    if (hit) cab.marca = hit === 'ZIAJA PRO' ? 'ZIAJA PRO' : hit;
  }
  // Respaldo del número: del nombre del archivo (ej. "LIQUIDACION I8 IMPORTACION ...")
  if (!cab.numero && nombreArchivo) {
    const m = norm(nombreArchivo).match(/\b([A-Z]?\d{1,4}[A-Z]?)\b/);
    if (m) cab.numero = m[1];
  }

  // ── Bloque de gastos: desde la fila de encabezados hasta TOTAL IMPORTACION ──
  let hg = -1;
  for (let i = 0; i < F.length; i++) {
    if (/TIPO DE GASTO/i.test(txt(i,0))) { hg = i; break; }
  }
  const cols = {};
  if (hg >= 0) (F[hg]||[]).forEach((c,j) => {
    const t = String(c||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase();
    if (/VALOR SIN IMP/.test(t)) cols.valor = j;
    if (/DATO PARA CIF|TIPO DE CAMBIO|^TC$/.test(t)) cols.tc = j;
    if (/IVA/.test(t)) cols.iva = j;
    if (/^TOTAL/.test(t)) cols.total = j;
  });

  const gastos = []; const porCat = {}; let ivaRec = 0, descuentoUsd = 0, tcDeclarado = 0;
  let productoEur = 0, productoUsd = 0, descuentoEur = 0; const lineasDesc = [];
  if (hg >= 0) {
    for (let i = hg + 1; i < F.length; i++) {
      const nom = txt(i,0);
      if (!nom) { if (gastos.length) break; else continue; }
      if (/^TOTAL/i.test(nom.normalize('NFD').replace(/[̀-ͯ]/g,''))) break;
      const cat = categoriaDeGasto(nom, mapaAprendido);
      if (!cat) continue;
      // La contadora escribe el tipo de cambio junto a la línea del producto
      if (cat === 'Producto (FOB)') {
        if (cols.tc != null && !tcDeclarado) tcDeclarado = _num(F[i][cols.tc]);
        productoEur += _num(F[i][cols.valor]);
        productoUsd += (cols.total != null ? _num(F[i][cols.total]) : 0) || _num(F[i][cols.valor]);
      }
      const valor = _num(F[i][cols.valor]);
      const total = cols.total != null ? _num(F[i][cols.total]) : valor;
      const iva   = cols.iva != null ? _num(F[i][cols.iva]) : 0;
      ivaRec += iva;
      if (cat === 'DESCUENTO') {
        // En valor absoluto: hay liquidaciones que escriben el descuento en negativo
        // (así viene de fábrica en las de ERAYBA) y otras en positivo. En los dos casos
        // significa lo mismo — menos producto — y el signo solo confundía la cuenta.
        const vD = Math.abs(valor), tD = Math.abs(total);
        descuentoEur += vD; descuentoUsd += tD;
        const ln = { nombre:nom, categoria: /GRATUIT|BONIFICAC/.test(claveGasto(nom)) ? 'Producto sin costo' : 'Descuento de factura', valor: vD, total: tD, iva:0 };
        lineasDesc.push(ln); gastos.push(ln); continue;
      }
      if (cat === 'IVA') { gastos.push({ nombre:nom, categoria:'IVA (crédito tributario)', valor, total:0, iva:valor }); continue; }
      const monto = total || valor;
      if (!monto) { gastos.push({ nombre:nom, categoria:cat, valor, total:0, iva }); continue; }
      porCat[cat] = (porCat[cat] || 0) + monto;
      gastos.push({ nombre:nom, categoria:cat, valor, total:monto, iva });
    }
  }

  // ¿La línea del producto ya viene neta del descuento, o hay que restárselo?
  // No hay forma de saberlo por el nombre: en unas liquidaciones el producto está neto y
  // en otras bruto. Lo resuelve la propia fila TOTAL del bloque de gastos: si el total
  // SUMA producto + descuento, el producto venía neto; si los RESTA, venía bruto.
  if ((descuentoEur > 0 || descuentoUsd > 0) && productoEur > 0 && hg >= 0) {
    let totEur = 0, totUsd = 0;
    for (let i = hg + 1; i < Math.min(F.length, hg + 60); i++) {
      if (!/^TOTAL/.test(claveGasto(txt(i,0)))) continue;
      totEur = _num(F[i][cols.valor]);
      totUsd = cols.total != null ? _num(F[i][cols.total]) : 0;
      break;
    }
    // Se compara en dólares si la fila TOTAL los trae; si no, en euros.
    const [tot_, prod_, desc_] = (totUsd > 0 && productoUsd > 0)
      ? [totUsd, productoUsd, descuentoUsd]
      : [totEur, productoEur, descuentoEur];
    if (tot_ > 0) {
      const dSuma  = Math.abs(tot_ - (prod_ + desc_));
      const dResta = Math.abs(tot_ - (prod_ - desc_));
      if (dSuma <= dResta) {                       // el producto ya estaba neto
        descuentoUsd = 0;
        lineasDesc.forEach(ln => { ln.total = 0; });  // así tampoco se resta al releer
      }
    }
  }

  // ── Detalle por producto ──
  let hd = -1;
  for (let i = 0; i < F.length; i++) {
    const fila = (F[i]||[]).map(c => String(c||'').toUpperCase());
    if (fila.some(c => /COSTO FOB\s+TOTAL/.test(c)) && fila.some(c => c.includes('DESCRIPCION') || c.includes('DESCRIPCIÓN'))) { hd = i; break; }
  }
  const dc = {};
  if (hd >= 0) (F[hd]||[]).forEach((c,j) => {
    const t = String(c||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().replace(/\s+/g,' ').trim();
    if (t === 'COD') dc.cod = j;
    else if (t === 'CATEGORIA') dc.cat = j;
    else if (t.startsWith('DESCRIPCION')) dc.desc = j;
    else if (/CANTIDAD(ES)? +(EN +)?UNIDADES/.test(t) || t === 'UNIDADES') dc.uni = j;
    else if (t === 'COSTO FOB TOTAL') dc.fobTot = j;
    else if (t === 'COSTO NETO FOB UNITARIO' && dc.fobUni == null) dc.fobUni = j;
    else if (t === 'TRANSPORTE DEL EXTERIOR') dc.transExt = j;
    else if (t === 'COSTO FOB NETO TOTAL') dc.fobNeto = j;
    else if (t === 'COSTO FOB NETO US DOLARES') dc.fobUsd = j;
    else if (t === 'COSTO CIF') dc.cif = j;
    else if (t === 'COSTO TOTAL FOB + CIF') dc.totUsd = j;
    else if (t === 'COSTO UNITARIO FOB + CIF') dc.totUni = j;
  });

  const detalle = []; const tot = { fob:0, transExt:0, fobNeto:0, fobUsd:0, cif:0, total:0, unidades:0 };
  let unidadesSachet = 0;
  if (hd >= 0) {
    for (let i = hd + 1; i < F.length; i++) {
      const cod = txt(i, dc.cod);
      const desc = txt(i, dc.desc);
      const uni = _num(F[i][dc.uni]);
      if (!cod && !desc && !uni) continue;
      // Fila de totales: sin código Y SIN descripción. La condición de la descripción
      // es la que importa: los packs "2 en 1" traen una segunda línea sin código pero con
      // producto, y sin esto se tomaba por el total y se perdían esas unidades.
      const esTotal = !cod && !desc && _num(F[i][dc.fobTot]) > 0;
      if (esTotal) {
        tot.fob = _num(F[i][dc.fobTot]); tot.transExt = _num(F[i][dc.transExt]);
        tot.fobNeto = _num(F[i][dc.fobNeto]); tot.fobUsd = _num(F[i][dc.fobUsd]);
        tot.cif = _num(F[i][dc.cif]); tot.total = _num(F[i][dc.totUsd]);
        tot.unidades = _num(F[i][dc.uni]);
        continue;
      }
      // T9792 / T9795: transporte y seguro repartidos, no son producto
      if (/^T\d/i.test(cod)) continue;
      // Sachets: son muestras, no mercadería que se venda. Vienen sin costo pero con
      // cantidad (500, 500, 500…), así que inflaban las unidades del embarque y bajaban
      // el costo por unidad. No cuentan en ninguna marca.
      if (/SACHET/i.test(desc) || /SACHET/i.test(cod)) { unidadesSachet += uni; continue; }
      if (!uni) continue;
      // El unitario se calcula, no se lee: en algunas liquidaciones la columna
      // "COSTO UNITARIO" viene por caja y no por unidad, y el costo salía multiplicado.
      const totRow = _num(F[i][dc.totUsd]);
      const fobRow = _num(F[i][dc.fobNeto]) || _num(F[i][dc.fobTot]);
      detalle.push({ codigo: cod || txt(i, dc.cat), categoria:txt(i, dc.cat), descripcion:desc.substring(0,300),
        unidades:uni, fob_unit_eur: uni ? fobRow/uni : 0,
        costo_unit_usd: uni ? totRow/uni : 0, costo_total_usd: totRow });
    }
  }
  // Si la fila de totales no venía, se suma el detalle
  if (!tot.total) {
    tot.fob = detalle.reduce((a,x)=>a+x.fob_unit_eur*x.unidades,0);
    tot.total = detalle.reduce((a,x)=>a+x.costo_total_usd,0);
    tot.unidades = detalle.reduce((a,x)=>a+x.unidades,0);
  }
  // El bloque de gastos es la lista completa de lo que se pagó, así que es el que fija
  // el costo total. El detalle por producto a veces reparte solo una parte del CIF, o
  // trae el FOB antes del descuento del proveedor, y entonces no cuadra con la realidad.
  if (porCat['Producto (FOB)'] > 0) {
    porCat['Producto (FOB)'] = Math.max(porCat['Producto (FOB)'] - descuentoUsd, 0);
    const sumaCat = Object.values(porCat).reduce((a,b)=>a+b, 0);
    if (sumaCat > 0) {
      // El FOB en dólares del detalle puede incluir el transporte del exterior (así lo
      // arma una contadora) o ser solo el producto (así lo arma la otra): se respeta.
      const fobUsdDet = tot.fobUsd || porCat['Producto (FOB)'];
      tot.total  = sumaCat;
      tot.fobUsd = fobUsdDet;
      tot.cif    = Math.max(sumaCat - fobUsdDet, 0);
    }
  }

  // Base del encarecimiento = lo que se paga al proveedor por el producto, nada más.
  // El dato que nunca falla es el propio tipo de cambio de la liquidación: el producto en
  // dólares dividido para el cambio da los euros que salieron del banco. Las columnas de
  // "FOB neto" del detalle no significan lo mismo en todas las liquidaciones (unas ya traen
  // restado el descuento del proveedor, otras no, otras le suman el transporte del exterior),
  // así que se prefiere esta cuenta y se dejan las columnas solo como respaldo.
  if (tcDeclarado > 0 && porCat['Producto (FOB)'] > 0) {
    tot.fob = porCat['Producto (FOB)'] / tcDeclarado;
    tot.fobNeto = tot.fob + tot.transExt;
  } else
  // Hay liquidaciones donde "COSTO FOB TOTAL" viene ANTES de descuentos (y el neto está
  // en la columna FOB NETO) y otras donde el FOB NETO ya trae sumado el transporte del
  // exterior. Restándole el transporte al neto se llega al mismo número en los dos casos.
  if (tot.fobNeto > 0) tot.fob = Math.max(tot.fobNeto - tot.transExt, 0);

  // Unidades del embarque, sin sachets. Normalmente la cabecera ya viene sin ellos
  // (la contadora los deja fuera), pero si el número de arriba coincide con el detalle
  // CON sachets, es que sí los contó y hay que descontarlos.
  const unidadesProducto = detalle.reduce((a,x)=>a+x.unidades, 0);
  if (!cab.unidades) cab.unidades = Math.round(unidadesProducto || tot.unidades);
  else if (unidadesSachet > 0 && unidadesProducto > 0
           && Math.abs(cab.unidades - (unidadesProducto + unidadesSachet)) < 1) {
    cab.unidades = Math.round(unidadesProducto);
  }

  return { cabecera:cab, gastos, categorias:porCat, iva_recuperable:Math.round(ivaRec*100)/100, totales:tot, detalle };
}

// Métricas de una importación ya guardada
// Tipo de cambio de la liquidación: el producto en dólares dividido para el mismo
// producto en euros, tal como los escribió la contadora en la línea "PRODUCTOS FOB".
// Sirve gross o net, porque las dos columnas están en la misma base.
function tcDeLosGastos(gastos, mapa){
  for (const g of (gastos || [])) {
    if (categoriaDeGasto(g.nombre, mapa) !== 'Producto (FOB)') continue;
    const usd = +g.total || 0, eur = +g.valor || 0;
    if (usd > 0 && eur > 0) return usd / eur;
  }
  return 0;
}

// Recalcula las bases de una importación ya guardada a partir de sus líneas originales.
// Se corre en cada lectura: así una corrección del criterio arregla también lo que ya
// estaba cargado, sin tener que volver a subir los Excel.
function rebasarImportacion(fila, mapa){
  const g = fila.gastos || [];
  if (!g.length) return;
  const cats = fila.categorias || {};
  const prod = +cats['Producto (FOB)'] || 0;
  const total = Object.values(cats).reduce((a,b) => a + (+b || 0), 0);
  if (total > 0) fila.total_usd = total;
  const tc = tcDeLosGastos(g, mapa);
  if (tc > 0 && prod > 0) {
    fila.fob_eur = prod / tc;
    fila.fob_neto_eur = fila.fob_eur + (parseFloat(fila.flete_ext_eur) || 0);
  }
  // El FOB en dólares se deriva del mismo tipo de cambio, no de la columna del detalle:
  // esa columna difiere entre liquidaciones y hacía que el "tipo de cambio implícito"
  // saliera disparatado (1.91 USD por euro) y que los tramos no sumaran el total.
  const fobUsd = (tc > 0 && fila.fob_neto_eur > 0)
    ? fila.fob_neto_eur * tc
    : (parseFloat(fila.fob_neto_usd) || prod);
  fila.fob_neto_usd = fobUsd;
  fila.cif_usd = Math.max((+fila.total_usd || 0) - fobUsd, 0);
}

function metricasImportacion(r){
  const fob = parseFloat(r.fob_eur) || 0, total = parseFloat(r.total_usd) || 0;
  const fobNeto = parseFloat(r.fob_neto_eur) || 0, fobUsd = parseFloat(r.fob_neto_usd) || 0;
  const uni = parseInt(r.unidades) || 0;
  const flete = parseFloat(r.flete_ext_eur) || 0, cif = parseFloat(r.cif_usd) || 0;
  const factor = fob ? total / fob : 0;
  // No todas las liquidaciones traen las mismas columnas: si falta el FOB neto en euros
  // o el FOB neto en dólares se deducen, si no la conversión se dispara (se estaría
  // contando el valor completo del producto como si fuera ganancia del tipo de cambio).
  const baseEur  = fobNeto || (fob + flete);          // costo en euros antes de convertir
  const usdDesp  = fobUsd  || Math.max(total - cif, 0); // el mismo costo ya en dólares
  const localesUsd = cif || Math.max(total - usdDesp, 0);
  const cambio = baseEur ? usdDesp / baseEur : 0;
  // ENCARECIMIENTO = dólares contra dólares. Antes se dividía el costo total (USD) para
  // el FOB (EUR), y eso metía dentro del porcentaje la conversión de moneda: un euro
  // cuesta $1.20 y eso no es que el producto se encarezca, es otra moneda. Ahora la base
  // es el mismo producto ya convertido a dólares al cambio real que se pagó, así que el
  // porcentaje es solo lo que cuesta TRAERLO: aduana, agenciamiento, flete, ISD, puerto.
  // Base: SOLO el producto, al cambio real que se pagó. El flete del exterior no va en
  // la base porque es parte de lo que cuesta traerlo, igual que la aduana.
  const prodUsd = fob * cambio;
  const factorUsd = prodUsd ? total / prodUsd : 0;
  return {
    // Lo que mide la tarjeta: cuánto crece el costo del producto desde su precio en
    // dólares hasta la bodega
    factor_usd: factorUsd,
    encarecimiento_pct: prodUsd ? (factorUsd - 1) * 100 : 0,
    producto_usd: prodUsd,
    // La vieja cuenta (dólares sobre euros) se conserva para poder mostrar aparte el
    // efecto del tipo de cambio, pero ya no es la que manda
    factor, encarecimiento_con_cambio_pct: fob ? (factor - 1) * 100 : 0,
    tipo_cambio: cambio,
    costo_unitario: uni ? total / uni : 0,
    // De dónde viene cada punto, medido sobre el producto en dólares. Suman el total.
    puntos: {
      flete_exterior: prodUsd ? flete * cambio / prodUsd * 100 : 0,
      gastos_locales: prodUsd ? localesUsd / prodUsd * 100 : 0
    }
  };
}

// ─── CARTERA ASIGNADA ─────────────────────────────────────────────────────────────
  // De quién es cada clienta, según el código de categoría de Contifico (Ase.MFG).
  // Es independiente del histórico de ventas: las facturas viejas siguen a nombre de
  // quien las hizo. Aquí solo se responde "a quién le toca atender a esta clienta hoy".
  //
  // El mapa código → asesora se guarda en app_config.categorias_asesora, así que cuando
  // entra alguien nuevo se cambia a dónde apunta el código y la cartera se mueve entera.
  // Mismo mapa, con la clave sin espacios/puntos/tildes (igual que cat_key() en SQL)
  const catKey = t => String(t||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/[^A-Z0-9]/g,'');
  // Deducir la asesora del nombre de la categoría de Contifico:
  //   "Ase. DanielaV" → Daniela V… · "Ase. MaFerG" → Ma… Fer… G… · "Prof. LisethG" → Liseth G…
  // Solo si calza con UNA sola usuaria (o su alias de Contifico). "Cliente PVP" no es de nadie.
  function levenshtein(a, b){
    const m = a.length, n = b.length; if (Math.abs(m - n) > 2) return 9;
    const d = Array.from({length:m+1}, (_,i) => [i, ...Array(n).fill(0)]); for (let j=1;j<=n;j++) d[0][j]=j;
    for (let i=1;i<=m;i++) for (let j=1;j<=n;j++) d[i][j] = Math.min(d[i-1][j]+1, d[i][j-1]+1, d[i-1][j-1] + (a[i-1]===b[j-1]?0:1));
    return d[m][n];
  }
  function deducirAsesoraCategoria(categoria, usuarios){
    const m = String(categoria||'').trim().match(/^(ase|asesora|prof|profesional|cap|capacitadora)\.?\s*(.+)$/i);
    if (!m) return null;
    const partes = (m[2].normalize('NFD').replace(/[\u0300-\u036f]/g,'').match(/[A-Z][a-z]*|[a-z]+/g) || []).map(x => x.toUpperCase());
    if (!partes.length) return null;
    const nz = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase();
    const calza = nombre => {
      const toks = nz(nombre).split(/[^A-Z]+/).filter(Boolean);
      let i = 0;
      for (let k = 0; k < partes.length; k++) {
        const p = partes[k];
        while (i < toks.length && !(toks[i].startsWith(p) || (k === 0 && p.length >= 5 && levenshtein(p, toks[i]) <= 1))) i++;
        if (i >= toks.length) return false;
        i++;
      }
      return true;
    };
    const hits = new Set();
    usuarios.forEach(u => {
      const variantes = [u.nombre, ...String(u.nombre_contifico||'').split(',')].map(x => x.trim()).filter(Boolean);
      if (variantes.some(calza)) hits.add(u.nombre);
    });
    return hits.size === 1 ? [...hits][0] : null;
  }
  async function usuariosParaCategorias(){
    try { return (await pool.query(`SELECT nombre, nombre_contifico, activo FROM usuarios WHERE rol IN ('asesora','jefa_ventas','admin','administrativo') ORDER BY activo DESC`)).rows; }
    catch(e) { return []; }
  }
  // Mapa clave → asesora: lo guardado manda; lo que no está guardado se deduce del nombre
  async function mapaCategoriasKey(){
    const m = await mapaCategorias(true), out = {}, deNadie = new Set();
    // "(nadie)" = se dijo a propósito que esa categoría no es de ninguna asesora
    Object.entries(m).forEach(([k,v]) => { const kk = catKey(k); if (!kk) return; if (v === '(nadie)') deNadie.add(kk); else out[kk] = v; });
    try {
      const cats = (await pool.query(`SELECT DISTINCT categoria FROM contifico_personas WHERE categoria IS NOT NULL`)).rows.map(r => r.categoria);
      const us = await usuariosParaCategorias();
      cats.forEach(c => { const k = catKey(c); if (k && !out[k] && !deNadie.has(k)) { const a = deducirAsesoraCategoria(c, us); if (a) out[k] = a; } });
    } catch(e) {}
    return out;
  }
  async function mapaCategorias(incluirNadie){
    try {
      const raw = await getConfigApp('categorias_asesora', null);
      const m = raw ? JSON.parse(raw) : {};
      const out = {};
      // "(nadie)" marca una categoría que a propósito no es de ninguna asesora
      Object.entries(m).forEach(([k,v]) => { if(k && (incluirNadie || v !== '(nadie)')) out[String(k).trim().toUpperCase()] = v; });
      return out;
    } catch(e) { return {}; }
  }

  // ── Integrantes históricos de un equipo ─────────────────────────────────────
  // Quien ya no trabaja aquí deja de ser miembro, pero sus ventas del año siguen
  // existiendo en Contifico. Sin esto desaparecían del panel del equipo en cuanto
  // se la quitaba de la lista o se renombraba su puesto, y los totales del año
  // dejaban de cuadrar. Cuentan para el HISTÓRICO de ventas, no para metas ni
  // mínimos ni comisiones: esas son de quien está hoy.
  if (urlPath === '/api/equipos-historicos' && req.method === 'GET') {
    try {
      const raw = await getConfigApp('equipos_historicos', null);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, mapa: raw ? JSON.parse(raw) : {} }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/equipos-historicos' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const body = await bodyJSON(req);
      const mapa = {};
      Object.entries(body.mapa || {}).forEach(([equipo, lista]) => {
        const eq = String(equipo||'').trim();
        const nombres = (Array.isArray(lista) ? lista : [lista])
          .map(x => String(x||'').trim()).filter(Boolean);
        if (eq && nombres.length) mapa[eq] = [...new Set(nombres)];
      });
      await setConfigApp('equipos_historicos', JSON.stringify(mapa));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, mapa }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ── Carteras heredadas ──────────────────────────────────────────────────────
  // Cuando una asesora reemplaza a otra, hereda el derecho a VER las clientas de la
  // anterior, sin que las facturas viejas cambien de dueña. Es solo permiso de lectura.
  if (urlPath === '/api/carteras-heredadas' && req.method === 'GET') {
    try {
      const raw = await getConfigApp('carteras_heredadas', null);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, mapa: raw ? JSON.parse(raw) : {} }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/carteras-heredadas' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const body = await bodyJSON(req);
      const mapa = {};
      Object.entries(body.mapa || {}).forEach(([k, v]) => {
        const quien = String(k||'').trim();
        const lista = (Array.isArray(v) ? v : [v])
          .map(x => String(x||'').trim())
          .filter(x => x && x !== quien);
        if (quien && lista.length) mapa[quien] = [...new Set(lista)];
      });
      await setConfigApp('carteras_heredadas', JSON.stringify(mapa));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, mapa }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/categorias-asesora' && req.method === 'GET') {
    try {
      const mapa = await mapaCategorias();
      // Códigos que existen en el directorio, con cuántas clientas tiene cada uno
      const r = await pool.query(
        `SELECT UPPER(TRIM(categoria)) AS codigo, COUNT(*)::int AS clientas
           FROM personas WHERE categoria IS NOT NULL AND TRIM(categoria) <> ''
          GROUP BY UPPER(TRIM(categoria)) ORDER BY 2 DESC`);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, mapa, codigos: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/categorias-asesora' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const body = await bodyJSON(req);
      const mapa = {};
      Object.entries(body.mapa || {}).forEach(([k,v]) => {
        const c = String(k||'').trim().toUpperCase();
        const n = String(v||'').trim();
        if (c && n) mapa[c] = n;
      });
      await setConfigApp('categorias_asesora', JSON.stringify(mapa));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, mapa }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // GET /api/cartera-asignada[?asesora=Nombre]
  // ─── IMPORTACIONES: subir, listar, borrar ─────────────────────────────────────
  async function mapaCatImpo(){
    try { const raw = await getConfigApp('categorias_importacion', null); return raw ? JSON.parse(raw) : {}; }
    catch(e) { return {}; }
  }

  // Nombres de gasto que el usuario ya clasificó a mano
  if (urlPath === '/api/importaciones/categorias' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const mapa = await mapaCatImpo();
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, mapa, categorias: NOMBRES_CATEGORIA_IMPO }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/importaciones/categorias' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const { nombre, categoria } = await bodyJSON(req);
      const k = claveGasto(nombre);
      if (!k) throw new Error('Falta el nombre del gasto');
      const mapa = await mapaCatImpo();
      if (categoria && categoria !== '') {
        if (!NOMBRES_CATEGORIA_IMPO.includes(categoria) && categoria !== 'IVA')
          throw new Error('Categoría desconocida: ' + categoria);
        mapa[k] = categoria;
      } else delete mapa[k];
      await setConfigApp('categorias_importacion', JSON.stringify(mapa));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, mapa }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/importaciones/subir' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) throw new Error('No llegó ningún archivo');
      const p = parsearLiquidacion(archivo.buffer, await mapaCatImpo(), archivo.filename);
      const c = p.cabecera;
      // La marca y el número se pueden forzar desde el panel cuando el Excel no los trae
      const qMarca  = urlObj.searchParams.get('marca');
      const qNumero = urlObj.searchParams.get('numero');
      if (qMarca)  c.marca  = qMarca.trim();
      if (qNumero) c.numero = qNumero.trim();
      if (!c.marca)  throw new Error('FALTA_MARCA');
      if (!c.numero) throw new Error('El Excel no trae el número de liquidación');
      if (!p.totales.total) throw new Error('No se encontró el bloque de detalle con los costos');

      const r = await pool.query(
        `INSERT INTO importaciones
           (marca, numero, fecha, unidades, fob_eur, flete_ext_eur, fob_neto_eur, fob_neto_usd,
            cif_usd, total_usd, iva_recuperable, categorias, gastos, archivo, subido_at)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,NOW())
         ON CONFLICT (marca, numero) DO UPDATE SET
           fecha=$3, unidades=$4, fob_eur=$5, flete_ext_eur=$6, fob_neto_eur=$7, fob_neto_usd=$8,
           cif_usd=$9, total_usd=$10, iva_recuperable=$11, categorias=$12, gastos=$13,
           archivo=$14, subido_at=NOW()
         RETURNING id`,
        [String(c.marca).trim().substring(0,200), String(c.numero).trim().substring(0,120), c.fecha, c.unidades,
         p.totales.fob, p.totales.transExt, p.totales.fobNeto, p.totales.fobUsd,
         p.totales.cif, p.totales.total, p.iva_recuperable,
         JSON.stringify(p.categorias), JSON.stringify(p.gastos),
         String(archivo.filename||'').substring(0,500)]);
      const id = r.rows[0].id;

      // El detalle se reemplaza entero: volver a subir el mismo archivo corrige, no duplica
      await pool.query('DELETE FROM importaciones_detalle WHERE importacion_id=$1', [id]);
      for (let k = 0; k < p.detalle.length; k += 200) {
        const lote = p.detalle.slice(k, k + 200);
        const vals = [], par = [];
        lote.forEach((d, j) => {
          const b = j * 8;
          vals.push(`($${b+1},$${b+2},$${b+3},$${b+4},$${b+5},$${b+6},$${b+7},$${b+8})`);
          const _t = (v,n) => String(v==null?'':v).trim().substring(0,n);
          par.push(id, _t(d.codigo,200), _t(d.categoria,200), _t(d.descripcion,1000),
                   d.unidades, d.fob_unit_eur, d.costo_unit_usd, d.costo_total_usd);
        });
        await pool.query(`INSERT INTO importaciones_detalle
          (importacion_id, codigo, categoria_prod, descripcion, unidades, fob_unit_eur, costo_unit_usd, costo_total_usd)
          VALUES ${vals.join(',')}`, par);
      }
      const sinCat = p.gastos.filter(g => g.categoria === 'Sin clasificar').map(g => g.nombre);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, id, marca:c.marca, numero:c.numero, unidades:c.unidades,
        productos:p.detalle.length, sin_clasificar:sinCat }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // DELETE /api/importaciones/:id → borrar una liquidación subida mal.
  // El detalle por producto se va solo (ON DELETE CASCADE).
  if (/^\/api\/importaciones\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const r = await pool.query('DELETE FROM importaciones WHERE id=$1 RETURNING marca, numero', [id]);
      if (!r.rowCount) {
        res.writeHead(404,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ok:false, error:'Esa importación ya no existe'}));
        return;
      }
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ok:true, marca:r.rows[0].marca, numero:r.rows[0].numero}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/importaciones' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const r = await pool.query('SELECT * FROM importaciones ORDER BY marca, fecha NULLS LAST, id');
      const mapa = await mapaCatImpo();
      const lista = r.rows.map(x => {
        // Se recalcula desde las líneas originales: clasificar un nombre nuevo arregla
        // también las importaciones viejas, sin volver a subir ningún archivo.
        const rec = categoriasDesdeGastos(x.gastos, mapa);
        const fila = Object.assign({}, x);
        if ((x.gastos||[]).length) { fila.categorias = rec.categorias; fila.iva_recuperable = rec.iva_recuperable; }
        rebasarImportacion(fila, mapa);
        fila.metricas = metricasImportacion(fila);
        // Nombres que siguen sin reconocerse, para poder clasificarlos desde el panel
        fila.sin_clasificar = (x.gastos||[])
          .filter(g => categoriaDeGasto(g.nombre, mapa) === 'Sin clasificar')
          .map(g => ({ nombre: g.nombre, monto: (+g.total||0)||(+g.valor||0) }));
        return fila;
      });
      // Cada importación se compara con la anterior de SU marca
      const porMarca = {};
      lista.forEach(x => { (porMarca[x.marca] = porMarca[x.marca] || []).push(x); });
      Object.values(porMarca).forEach(arr => arr.forEach((x, k) => {
        const prev = k > 0 ? arr[k-1] : null;
        x.anterior = prev ? { numero: prev.numero, fecha: prev.fecha } : null;
        if (!prev) { x.variacion = null; return; }
        const a = x.metricas, b = prev.metricas;
        const cats = {};
        const catA = x.categorias || {}, catB = prev.categorias || {};
        const todas = new Set(Object.keys(catA).concat(Object.keys(catB)));
        todas.forEach(cn => {
          // Cada categoría se mide como % del producto EN DÓLARES: así la comparación no
          // se distorsiona por el tamaño de la importación ni por el tipo de cambio.
          const fa = x.metricas.producto_usd||0, fb = prev.metricas.producto_usd||0;
          const pa = fa ? (catA[cn]||0) / fa * 100 : 0;
          const pb = fb ? (catB[cn]||0) / fb * 100 : 0;
          cats[cn] = { pct_actual: pa, pct_anterior: pb, delta_pts: pa - pb,
                       usd_actual: catA[cn]||0, usd_anterior: catB[cn]||0 };
        });
        x.variacion = {
          costo_unitario: { actual:a.costo_unitario, anterior:b.costo_unitario,
                            delta: a.costo_unitario - b.costo_unitario,
                            pct: b.costo_unitario ? (a.costo_unitario/b.costo_unitario-1)*100 : 0 },
          encarecimiento: { actual:a.encarecimiento_pct, anterior:b.encarecimiento_pct,
                            delta_pts: a.encarecimiento_pct - b.encarecimiento_pct },
          tipo_cambio: { actual:a.tipo_cambio, anterior:b.tipo_cambio },
          unidades: { actual:x.unidades, anterior:prev.unidades },
          categorias: cats
        };
      }));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, importaciones: lista }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (/^\/api\/importaciones\/\d+\/detalle$/.test(urlPath) && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const id = parseInt(urlPath.split('/')[3]);
      const r = await pool.query(
        'SELECT * FROM importaciones_detalle WHERE importacion_id=$1 ORDER BY costo_total_usd DESC', [id]);
      // El tipo de cambio de ESTA importación, para poder comparar el costo unitario
      // (dólares) contra el FOB unitario (euros) sin mezclar monedas.
      const rI = await pool.query('SELECT * FROM importaciones WHERE id=$1', [id]);
      let tc = 0;
      if (rI.rows.length) {
        const mapa = await mapaCatImpo();
        const fila = Object.assign({}, rI.rows[0]);
        const rec = categoriasDesdeGastos(fila.gastos, mapa);
        if ((fila.gastos||[]).length) fila.categorias = rec.categorias;
        rebasarImportacion(fila, mapa);
        tc = metricasImportacion(fila).tipo_cambio || 0;
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, detalle:r.rows, tipo_cambio: tc}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── ASIGNACIÓN → CONTIFICO: cambiar categoría y vendedora de UNA clienta ──────
  // Regla innegociable: en la ficha de Contifico solo pueden cambiar la CATEGORÍA y la
  // VENDEDORA. Todo lo demás (nombre, cupo, días, PVP, correo, dirección…) debe quedar
  // idéntico. Por eso:
  //   1. Se lee la ficha completa tal como la tiene Contifico.
  //   2. Lo que se envía es ESA MISMA ficha, copiada, con solo esos dos campos tocados.
  //   3. Los valores nuevos no se escriben a mano: se copian de una clienta que YA tiene
  //      esa categoría y esa vendedora en Contifico, así son exactamente los que usa él.
  //   4. Después de escribir se vuelve a leer y se compara campo por campo. Si cambió
  //      cualquier otra cosa, se devuelve la ficha original de inmediato.
  //   5. La ficha original queda guardada en la app, por si hay que restaurarla.
  // GET  /api/asignacion/contifico?ident=…&categoria=…&vendedora=…   → vista previa, NO escribe
  // POST /api/asignacion/contifico  {ident, categoria, vendedora, confirmar:true} → aplica
  const CTF = 'https://api.contifico.com/sistema/api/v1/persona/';
  const hdrCtf = { 'Authorization': API_KEY, 'Accept': 'application/json' };
  // Contifico limita las peticiones seguidas: con cientos de clientas, sin reintentos,
  // una parte fallaría solo por velocidad. Se reintenta con espera creciente.
  async function fetchCtf(url, opt){
    let ultimo = null;
    for (let i = 0; i < 3; i++) {
      if (i) await new Promise(r => setTimeout(r, [0, 1500, 4000][i]));
      try {
        const r = await fetch(url, opt || { headers: hdrCtf });
        if (r.ok || (r.status >= 400 && r.status < 429)) return r;   // 4xx real: no se reintenta
        ultimo = r;
      } catch(e) { ultimo = { ok:false, status:0, text: async()=>e.message, json: async()=>({}) }; }
    }
    return ultimo;
  }
  async function leerPersonaCtf(ident){
    const d = String(ident||'').replace(/\D/g,'');
    if (!d) return null;
    const intentos = d.length === 13 ? [['ruc', d], ['cedula', d.substring(0,10)]] : [['cedula', d], ['ruc', d + '001']];
    for (const [campo, val] of intentos) {
      const r = await fetchCtf(`${CTF}?${campo}=${val}&page_size=5`);
      if (!r.ok) continue;
      const j = await r.json();
      const lista = Array.isArray(j) ? j : (j.results || []);
      if (lista.length > 1) return { error: 'Hay ' + lista.length + ' fichas con la identificación ' + val + ' en Contifico. No se toca nada hasta que quede una sola.' };
      if (lista.length === 1) {
        // La ficha individual suele traer más campos que la búsqueda: se usa esa
        const rI = await fetchCtf(`${CTF}${lista[0].id}/`);
        if (rI.ok) { const jI = await rI.json(); const f = Array.isArray(jI) ? jI[0] : jI; if (f && f.id) return f; }
        return lista[0];
      }
    }
    return null;
  }
  // Campos que se permite cambiar: los de categoría y los de vendedor, sea cual sea el
  // nombre exacto con que Contifico los entregue
  const esCampoCategoria = k => /categoria/i.test(k);
  const esCampoVendedor  = k => /vendedor/i.test(k) && k !== 'es_vendedor';
  const diferencias = (a, b) => {
    const claves = [...new Set(Object.keys(a||{}).concat(Object.keys(b||{})))];
    return claves.filter(k => JSON.stringify((a||{})[k] ?? null) !== JSON.stringify((b||{})[k] ?? null))
      .map(k => ({ campo: k, antes: (a||{})[k] ?? null, despues: (b||{})[k] ?? null }));
  };
  async function planCambioCtf(ident, categoriaNueva, vendedoraNueva, cacheRef){
    const problemas = [];
    const actual = await leerPersonaCtf(ident);
    if (!actual) return { problemas: ['No encontré en Contifico una ficha con la identificación ' + ident] };
    if (actual.error) return { problemas: [actual.error] };
    // Clienta de referencia: alguien que YA tiene la categoría destino en Contifico
    const catN = String(categoriaNueva||'').trim();
    if (!catN) return { problemas: ['Falta la categoría nueva'] };
    // La API de Contifico NO entrega la vendedora de la ficha (comprobado con Doyse Ávila,
    // nov-2026): ese campo solo existe en la pantalla. Lo que no se puede leer no se
    // escribe a ciegas, así que en ese caso se cambia SOLO la categoría y la vendedora
    // queda en una lista para ponerla a mano.
    const soloCategoria = !Object.keys(actual).some(esCampoVendedor);
    // Se prefiere una clienta de referencia cuya vendedora sea la pedida: así la
    // categoría y la vendedora que se copian son, las dos, las correctas.
    const venN = String(vendedoraNueva||'').trim().split(/\s+/)[0] || '';
    const rRef = await pool.query(
      `SELECT ruc, cedula, razon_social, vendedor FROM personas
        WHERE UPPER(TRIM(categoria)) = UPPER($1) AND COALESCE(ruc, cedula, '') <> ''
          AND ($2::text = '' OR vendedor ILIKE ('%' || $2::text || '%'))
        ORDER BY updated_at DESC NULLS LAST LIMIT 12`, [catN, soloCategoria ? '' : venN]);
    // La referencia debe tener la categoría Y la vendedora pedidas. Si la vendedora del
    // Excel no coincide con ninguna clienta de esa categoría, no se adivina: se reporta.
    const nzV = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase();
    // Nombre de la vendedora tal como lo entrega Contifico, si lo entrega. Los ids de
    // Contifico son códigos sin espacios ("1mBdJ5jKhlRXb0J6"); un nombre tiene espacios.
    const vendedorDe = f => Object.keys(f).filter(esCampoVendedor).map(k => f[k])
      .filter(v => typeof v === 'string' && /\s/.test(v.trim())).join(' ');
    const claveRef = catN.toUpperCase() + '|' + (soloCategoria ? '*' : nzV(venN));
    let ref = cacheRef && cacheRef[claveRef] !== undefined ? cacheRef[claveRef] : undefined;
    if (ref === undefined) {
      ref = null;
      for (const p of rRef.rows) {
        const f = await leerPersonaCtf(p.ruc || p.cedula);
        if (!f || f.error || String(f.categoria_nombre||'').trim().toUpperCase() !== catN.toUpperCase()) continue;
        // La vendedora se comprueba con el nombre que da Contifico; si Contifico solo da
        // el código (sin nombre), con el directorio de clientas de la app, que viene del
        // propio Contifico (Personas.xls). Nunca se acepta una referencia sin comprobar.
        const nomApi = vendedorDe(f);
        const vendedoraOk = soloCategoria || !venN
          || (nomApi ? nzV(nomApi).includes(nzV(venN)) : nzV(p.vendedor).includes(nzV(venN)));
        if (!vendedoraOk) continue;
        ref = f; ref.__vendedora_local = p.vendedor || ''; break;
      }
      if (cacheRef) cacheRef[claveRef] = ref;
    }
    if (!ref) {
      const camposV = Object.keys(actual).filter(esCampoVendedor);
      return { actual, problemas: ['No encontré en Contifico ninguna clienta con categoría "' + catN + '"'
        + (venN && !soloCategoria ? ' y vendedora "' + vendedoraNueva + '"' : '') + ' para copiar sus valores exactos (revisé '
        + rRef.rows.length + ' candidatas del directorio). Revisa que la categoría y la vendedora vayan juntas.'
        + ' Campos de vendedor que entrega Contifico: ' + (camposV.length ? camposV.map(k => k + '=' + JSON.stringify(actual[k])).join(', ') : 'NINGUNO')] };
    }
    if (String(ref.id) === String(actual.id)) problemas.push('La clienta ya tiene esa categoría.');

    const vendedoraLocal = ref.__vendedora_local; delete ref.__vendedora_local;
    const camposCat = Object.keys(ref).filter(esCampoCategoria);
    const camposVen = Object.keys(ref).filter(esCampoVendedor);
    const nueva = JSON.parse(JSON.stringify(actual));            // copia EXACTA de la ficha
    camposCat.concat(camposVen).forEach(k => { nueva[k] = ref[k]; });
    const cambios = diferencias(actual, nueva);
    const prohibidos = cambios.filter(c => !esCampoCategoria(c.campo) && !esCampoVendedor(c.campo));
    if (prohibidos.length) problemas.push('El plan tocaría campos no permitidos: ' + prohibidos.map(c=>c.campo).join(', '));
    // (sin campos de vendedor: modo solo categoría, no es un problema)
    if (String(actual.razon_social||'').length > 50) problemas.push('El nombre tiene más de 50 caracteres y Contifico lo cortaría al modificar. No se toca.');
    return { actual, nueva, referencia: { nombre: ref.razon_social, ident: ref.ruc || ref.cedula,
      categoria: ref.categoria_nombre, vendedora: vendedorDe(ref) || vendedoraLocal || '',
      vendedor: camposVen.map(k => k + ' = ' + JSON.stringify(ref[k])).join(' · ') || '(no disponible)' },
      cambios, problemas, soloCategoria };
  }

  if (urlPath === '/api/asignacion/contifico' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const plan = await planCambioCtf(urlObj.searchParams.get('ident'), urlObj.searchParams.get('categoria'), urlObj.searchParams.get('vendedora'));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, modo:'VISTA PREVIA — no se escribió nada en Contifico',
        se_puede_aplicar: !!plan.nueva && !(plan.problemas||[]).length,
        clienta: plan.actual ? { nombre: plan.actual.razon_social, id: plan.actual.id,
          categoria_actual: plan.actual.categoria_nombre } : null,
        copiando_de: plan.referencia || null,
        campos_que_cambiarian: plan.cambios || [],
        problemas: plan.problemas || [],
        ficha_completa_actual: plan.actual || null }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Aplica el cambio a UNA clienta: respaldo → escribe → relee → compara → restaura si
  // algo indebido cambió. Lo usan tanto la prueba individual como el Excel masivo.
  async function aplicarUnaCtf(ident, categoria, vendedora, cacheRef){
    const plan = await planCambioCtf(ident, categoria, vendedora, cacheRef);
    if (!plan.nueva || (plan.problemas||[]).length)
      return { escrito:false, ok:false, problemas: plan.problemas || ['No se pudo armar el cambio'] };
    let log = [];
    try { log = JSON.parse(await getConfigApp('asignacion_contifico_log', '[]')) || []; } catch(e) {}
    log.push({ at: new Date().toISOString(), id: plan.actual.id, ident, original: plan.actual, cambios: plan.cambios });
    await setConfigApp('asignacion_contifico_log', JSON.stringify(log.slice(-2000)));

    const pos = String(process.env.CONTIFICO_POS || process.env.CONTIFICO_POS_ID || '').trim();
    const url = CTF + (pos ? '?pos=' + encodeURIComponent(pos) : '');
    const rP = await fetchCtf(url, { method:'PUT', headers: { 'Authorization': API_KEY, 'Content-Type':'application/json' },
      body: JSON.stringify(plan.nueva) });
    if (!rP || !rP.ok) {
      const txt = rP ? await rP.text() : 'sin respuesta';
      return { escrito:false, ok:false, http: rP ? rP.status : 0, problemas: ['Contifico rechazó el cambio: ' + String(txt).substring(0,300)] };
    }
    const despues = await leerPersonaCtf(ident);
    const real = diferencias(plan.actual, despues);
    const indebidos = real.filter(c => !esCampoCategoria(c.campo) && !esCampoVendedor(c.campo));
    let restaurado = null;
    if (indebidos.length) {
      const rR = await fetchCtf(url, { method:'PUT', headers: { 'Authorization': API_KEY, 'Content-Type':'application/json' },
        body: JSON.stringify(plan.actual) });
      restaurado = !!(rR && rR.ok);
    }
    return { escrito:true, soloCategoria: plan.soloCategoria, ok: !indebidos.length && real.length > 0,
      ignorado: !indebidos.length && real.length === 0,
      resultado: indebidos.length
        ? 'CAMBIARON CAMPOS QUE NO DEBÍAN. Ficha original ' + (restaurado ? 'restaurada.' : 'NO se pudo restaurar: revisar a mano.')
        : (real.length ? 'Listo: solo cambiaron categoría/vendedora.' : 'Contifico respondió bien pero la ficha no cambió (no acepta estos campos por la API).'),
      cambios_reales: real, campos_indebidos: indebidos, restaurado, ficha_despues: despues };
  }

  if (urlPath === '/api/asignacion/contifico' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      if (b.confirmar !== true) throw new Error('Falta confirmar:true. Revisa antes la vista previa.');
      const r = await aplicarUnaCtf(b.ident, b.categoria, b.vendedora, {});
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify(r, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── REASIGNACIÓN MASIVA DESDE EXCEL ───────────────────────────────────────────
  // POST /api/asignacion/excel   (multipart, campo file) → lee el Excel y hace la VISTA
  //                                PREVIA de todas las filas. No escribe nada.
  // POST /api/asignacion/aplicar {confirmar:true}        → aplica las filas que salieron
  //                                listas en la última vista previa.
  // GET  /api/asignacion/estado                          → avance y resultado por fila.
  // Frenos de seguridad al aplicar: si en UNA clienta cambia un campo que no debía, o si
  // Contifico ignora el cambio en la primera, o rechaza tres seguidas, se detiene todo.
  // ─── VENDEDORA A MANO: las clientas a las que ya se les cambió la categoría y falta
  // poner la vendedora en Contifico (la API no deja). Se guarda en la base para que la
  // lista sobreviva a reinicios y nadie se quede sin hacer.
  // GET  /api/asignacion/vendedora-pendiente[?excel=1]
  // POST /api/asignacion/vendedora-pendiente {ident, hecha}
  if (urlPath === '/api/asignacion/vendedora-pendiente' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const lista = JSON.parse(await getConfigApp('asignacion_vendedora_pendiente', '[]')) || [];
      if (urlObj.searchParams.get('excel') === '1') {
        const filas = [['Cliente','Cédula / RUC','Categoría (ya cambiada)','VENDEDORA A PONER','Hecha']];
        lista.slice().sort((a,b)=>String(a.vendedora).localeCompare(String(b.vendedora)) || String(a.nombre).localeCompare(String(b.nombre)))
          .forEach(x => filas.push([x.nombre, x.ident, x.categoria, x.vendedora, x.hecha ? 'Sí' : '']));
        const ws = XLSX.utils.aoa_to_sheet(filas);
        ws['!cols'] = [{wch:40},{wch:16},{wch:22},{wch:30},{wch:8}];
        ws['!autofilter'] = { ref: 'A1:E' + filas.length };
        const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Vendedora a mano');
        const buf = XLSX.write(wb, { type:'buffer', bookType:'xlsx' });
        res.writeHead(200,{ 'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          'Content-Disposition':'attachment; filename="VENDEDORA_A_MANO_CONTIFICO.xlsx"', 'Cache-Control':'no-cache' });
        res.end(buf); return;
      }
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, lista, pendientes: lista.filter(x=>!x.hecha).length }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/asignacion/vendedora-pendiente' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      const lista = JSON.parse(await getConfigApp('asignacion_vendedora_pendiente', '[]')) || [];
      const d = String(b.ident||'').replace(/\D/g,'');
      const x = lista.find(y => String(y.ident).replace(/\D/g,'') === d);
      if (!x) throw new Error('No está en la lista');
      x.hecha = !!b.hecha; x.hecha_at = b.hecha ? new Date().toISOString() : null;
      await setConfigApp('asignacion_vendedora_pendiente', JSON.stringify(lista));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/asignacion/estado' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    const cuenta = { listas: ASIG_JOB.filas.filter(f=>f.estado==='lista').length,
      problemas: ASIG_JOB.filas.filter(f=>f.estado==='problema').length,
      aplicadas: ASIG_JOB.filas.filter(f=>f.estado==='aplicada').length,
      fallidas: ASIG_JOB.filas.filter(f=>f.estado==='fallida').length,
      pendientes: ASIG_JOB.filas.filter(f=>f.estado==='pendiente').length };
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok:true, ...ASIG_JOB, cuenta }));
    return;
  }

  if (urlPath === '/api/asignacion/excel' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      if (ASIG_JOB.enCurso) throw new Error('Ya hay un proceso en curso. Espera a que termine.');
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) throw new Error('No llegó el archivo');
      const wb = XLSX.read(archivo.buffer, { type:'buffer' });
      const hoja = wb.Sheets['Clientas'] || wb.Sheets[wb.SheetNames[0]];
      const F = XLSX.utils.sheet_to_json(hoja, { header:1, defval:'' });
      const nzH = x => String(x||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().replace(/\s+/g,' ').trim();
      const cab = (F[0]||[]).map(nzH);
      const col = re => cab.findIndex(h => re.test(h));
      const cId = col(/CEDULA|RUC/), cNom = col(/^CLIENTE/), cCat = col(/NUEVA CATEGORIA/), cVen = col(/NUEVA VENDEDORA/);
      if (cId < 0 || cCat < 0) throw new Error('El Excel debe traer las columnas "Cédula / RUC" y "NUEVA CATEGORÍA" (usa el que descarga la app).');
      const vistos = {};
      const filas = [];
      F.slice(1).forEach((r, i) => {
        const cat = String(r[cCat]||'').trim();
        if (!cat) return;                                   // solo las filas con cambio
        const ident = String(r[cId]||'').trim();
        const fila = { n: i + 2, ident, nombre: String(r[cNom]||'').trim(), categoria: cat,
          vendedora: cVen >= 0 ? String(r[cVen]||'').trim() : '', estado:'pendiente', detalle:'' };
        const d = ident.replace(/\D/g,'');
        if (!d) { fila.estado = 'problema'; fila.detalle = 'Sin cédula/RUC'; }
        else if (vistos[d]) { fila.estado = 'problema'; fila.detalle = 'Repetida en la fila ' + vistos[d]; }
        else if (cVen >= 0 && !fila.vendedora) { fila.estado = 'problema'; fila.detalle = 'Tiene nueva categoría pero falta la nueva vendedora'; }
        vistos[d] = vistos[d] || fila.n;
        filas.push(fila);
      });
      if (!filas.length) throw new Error('No hay ninguna fila con NUEVA CATEGORÍA llena.');
      ASIG_JOB = { enCurso:true, modo:'previa', archivo: archivo.filename || '', total: filas.length, hechos:0,
        filas, detenido:null, inicio: new Date().toISOString(), fin:null };
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, total: filas.length }));

      // Vista previa en segundo plano: solo LEE Contifico
      (async () => {
        const cache = {};
        for (const f of ASIG_JOB.filas) {
          if (f.estado === 'pendiente') {
            try {
              const plan = await planCambioCtf(f.ident, f.categoria, f.vendedora, cache);
              f.actual = plan.actual ? { nombre: plan.actual.razon_social, categoria: plan.actual.categoria_nombre,
                vendedor: Object.keys(plan.actual).filter(esCampoVendedor).map(k=>plan.actual[k]).filter(v=>typeof v==='string'&&/[A-Za-z]/.test(v)).join(' ') } : null;
              f.cambios = (plan.cambios||[]).map(c => c.campo);
              if ((plan.problemas||[]).length) { f.estado = 'problema'; f.detalle = plan.problemas.join(' / '); }
              else {
                f.estado = 'lista'; f.soloCategoria = !!plan.soloCategoria;
                f.detalle = plan.soloCategoria
                  ? 'Se cambiará la CATEGORÍA. La vendedora (' + (f.vendedora||'—') + ') queda para ponerla a mano.'
                  : 'Cambiaría: ' + f.cambios.join(', ');
              }
            } catch(e) { f.estado = 'problema'; f.detalle = 'Error leyendo Contifico: ' + e.message; }
            await new Promise(r => setTimeout(r, 200));
          }
          ASIG_JOB.hechos++;
        }
        ASIG_JOB.enCurso = false; ASIG_JOB.fin = new Date().toISOString();
      })().catch(e => { ASIG_JOB.enCurso = false; ASIG_JOB.detenido = 'Error: ' + e.message; });
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/asignacion/aplicar' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      if (b.confirmar !== true) throw new Error('Falta confirmar.');
      if (ASIG_JOB.enCurso) throw new Error('Ya hay un proceso en curso.');
      if (ASIG_JOB.modo !== 'previa' || !ASIG_JOB.fin) throw new Error('Primero sube el Excel y espera la vista previa.');
      if (Date.now() - new Date(ASIG_JOB.fin).getTime() > 2*60*60*1000) throw new Error('La vista previa tiene más de 2 horas. Vuelve a subir el Excel.');
      const listas = ASIG_JOB.filas.filter(f => f.estado === 'lista');
      if (!listas.length) throw new Error('No hay filas listas para aplicar.');
      ASIG_JOB.enCurso = true; ASIG_JOB.modo = 'aplicar'; ASIG_JOB.hechos = 0; ASIG_JOB.total = listas.length;
      ASIG_JOB.detenido = null; ASIG_JOB.inicio = new Date().toISOString(); ASIG_JOB.fin = null;
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, total: listas.length }));

      (async () => {
        const cache = {};
        let rechazosSeguidos = 0, primera = true;
        for (const f of listas) {
          let r;
          // Cada fila se vuelve a planificar con datos frescos: si alguien tocó la ficha
          // en Contifico después de la vista previa, se trabaja sobre lo de ahora.
          try { r = await aplicarUnaCtf(f.ident, f.categoria, f.vendedora, cache); }
          catch(e) { r = { escrito:false, ok:false, problemas:['Error: ' + e.message] }; }
          ASIG_JOB.hechos++;
          if (r.ok) {
            f.estado = 'aplicada'; rechazosSeguidos = 0;
            f.detalle = 'Cambió: ' + r.cambios_reales.map(c=>c.campo).join(', ')
              + (r.soloCategoria ? ' · FALTA poner la vendedora a mano' : '');
            if (r.soloCategoria) {
              try {
                const pend = JSON.parse(await getConfigApp('asignacion_vendedora_pendiente', '[]')) || [];
                const d = String(f.ident).replace(/\D/g,'');
                const sinRepetir = pend.filter(x => String(x.ident).replace(/\D/g,'') !== d);
                sinRepetir.push({ ident: f.ident, nombre: (f.actual && f.actual.nombre) || f.nombre,
                  categoria: f.categoria, vendedora: f.vendedora, at: new Date().toISOString(), hecha: false });
                await setConfigApp('asignacion_vendedora_pendiente', JSON.stringify(sinRepetir.slice(-5000)));
              } catch(e) {}
            }
          }
          else {
            f.estado = 'fallida';
            f.detalle = r.resultado || (r.problemas||[]).join(' / ');
            if (!r.escrito) rechazosSeguidos++;
          }
          if ((r.campos_indebidos||[]).length) { ASIG_JOB.detenido = 'Se detuvo: en ' + (f.nombre || f.ident) + ' cambiaron campos que no debían (' + r.campos_indebidos.map(c=>c.campo).join(', ') + '). ' + r.resultado; break; }
          if (primera && r.ignorado) { ASIG_JOB.detenido = 'Se detuvo en la primera clienta: Contifico no aceptó el cambio por la API. Habrá que hacerlo a mano.'; break; }
          if (rechazosSeguidos >= 3) { ASIG_JOB.detenido = 'Se detuvo: Contifico rechazó tres clientas seguidas. ' + f.detalle; break; }
          primera = false;
          await new Promise(r => setTimeout(r, 300));
        }
        ASIG_JOB.enCurso = false; ASIG_JOB.fin = new Date().toISOString();
      })().catch(e => { ASIG_JOB.enCurso = false; ASIG_JOB.detenido = 'Error: ' + e.message; });
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── ASIGNACIÓN: material para reorganizar la cartera entre asesoras ───────────
  // GET /api/asignacion[?excel=1]
  // SOLO LECTURA. No cambia nada en la app ni en Contifico: es la foto de hoy (quién
  // tiene a cada clienta, en qué provincia está, cuánto compra y cuánto debe) para que
  // el equipo decida el reparto. El Excel trae dos columnas vacías —Nueva categoría y
  // Nueva vendedora— que son las ÚNICAS que se usarán después para aplicar los cambios.
  if (urlPath === '/api/asignacion' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const mapa = await mapaCategorias();
      const rP = await pool.query('SELECT cedula, ruc, razon_social, direccion, vendedor, categoria FROM personas ORDER BY razon_social');
      const rU = await pool.query(`SELECT nombre FROM usuarios WHERE activo=true AND rol IN ('asesora','jefa_ventas')`);
      const nz = s => String(s||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().replace(/\s+/g,' ').trim();
      const ancla = s => nz(s).split(' ').slice(0,2).join(' ');
      const activas = rU.rows.map(u => u.nombre);
      // ¿Esta asesora sigue trabajando? Mismo nombre y apellido, o mismo primer nombre y
      // algún apellido en común ("Liseth Gavilanes" vs "Liseth Alexandra Gavilanes Tituaña")
      const palabras = s => nz(s).split(' ').filter(w => w.length > 2);
      const esActiva = n => activas.some(a => {
        const A = palabras(a), N = palabras(n);
        if (!A.length || !N.length) return false;
        if (ancla(a) === ancla(n)) return true;
        return A[0] === N[0] && N.slice(1).some(w => A.slice(1).includes(w));
      });

      // Ventas del año y última compra, por cédula/RUC
      const anio = nowEC().getFullYear();
      const ventas = {};
      Object.values(DATA_CACHE || {}).forEach(cl => (cl || []).forEach(c => {
        const d = String(c.ruc || '').replace(/\D/g,''); if (!d) return;
        const v = ventas[d] || (ventas[d] = { anio: 0, ultima: 0 });
        (c.frecuencia || []).forEach(f => {
          if (f.anio === anio) v.anio += (+f.subtotal || 0);
          if ((+f.total || 0) > 0) v.ultima = Math.max(v.ultima, f.anio * 100 + f.mes);
        });
      }));
      // Lo que debe hoy, por cédula/RUC (de la cartera ya sincronizada)
      const deuda = {};
      (CARTERA.todos_clientes || []).forEach(c => {
        const d = String(c.ident || '').replace(/\D/g,''); if (d) deuda[d] = (deuda[d] || 0) + (+c.total || 0);
      });

      const r2 = x => Math.round(x*100)/100;
      const MES = ['','ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
      const SIN = 'Sin asesora';
      const clientas = rP.rows.map(p => {
        const ident = String(p.ruc || p.cedula || '').trim();
        const d = ident.replace(/\D/g,'');
        const d10 = d.length === 13 ? d.substring(0,10) : d;
        const cod = String(p.categoria || '').trim();
        const asesora = (cod && mapa[cod.toUpperCase()]) || p.vendedor || SIN;
        const v = ventas[d] || ventas[d10] || { anio: 0, ultima: 0 };
        let provincia = '';
        try { provincia = resolverProvinciaCliente(ident, null, p.direccion || '') || ''; } catch(e) {}
        return {
          nombre: p.razon_social || '—', ident,
          provincia: String(provincia || 'Sin provincia').toUpperCase(),
          categoria: cod, vendedor: p.vendedor || '', asesora,
          activa: asesora !== SIN && esActiva(asesora),
          ventas_anio: r2(v.anio),
          ultima: v.ultima ? (MES[v.ultima % 100] + ' ' + String(Math.floor(v.ultima/100)).substring(2)) : '',
          ultima_k: v.ultima || 0,
          debe: r2(deuda[d] || deuda[d10] || 0)
        };
      });

      // Resumen provincia × asesora
      // Columnas: las asesoras que hoy tienen clientas, MÁS las activas que todavía no
      // tienen ninguna (alguien recién llegada también tiene que poder recibir clientas)
      const conClientas = [...new Set(clientas.map(c => c.asesora))];
      activas.forEach(a => {
        const yaEsta = conClientas.some(n => ancla(n) === ancla(a)
          || (palabras(n)[0] === palabras(a)[0] && palabras(n).slice(1).some(w => palabras(a).includes(w))));
        if (!yaEsta) conClientas.push(a);
      });
      const asesoras = conClientas
        .sort((a,b) => (a===SIN) - (b===SIN) || (esActiva(b) - esActiva(a)) || a.localeCompare(b));
      const provincias = [...new Set(clientas.map(c => c.provincia))].sort((a,b) => (a==='SIN PROVINCIA') - (b==='SIN PROVINCIA') || a.localeCompare(b));
      const matriz = {};
      clientas.forEach(c => { const k = c.provincia + '|' + c.asesora; matriz[k] = (matriz[k] || 0) + 1; });

      if (urlObj.searchParams.get('excel') === '1') {
        const wb = XLSX.utils.book_new();
        // Hoja 1: una fila por clienta, ordenadas por provincia y asesora actual
        const orden = clientas.slice().sort((a,b) => a.provincia.localeCompare(b.provincia) || a.asesora.localeCompare(b.asesora) || b.ventas_anio - a.ventas_anio);
        const filas = [['Provincia','Cliente','Cédula / RUC','Categoría actual','Vendedora actual','Asesora (según categoría)',
                        'Ventas '+anio+' sin IVA','Última compra','Debe hoy','NUEVA CATEGORÍA','NUEVA VENDEDORA']];
        orden.forEach(c => filas.push([c.provincia, c.nombre, c.ident, c.categoria, c.vendedor,
          c.asesora + (c.activa || c.asesora===SIN ? '' : ' (ya no trabaja)'), c.ventas_anio, c.ultima, c.debe, '', '']));
        const ws1 = XLSX.utils.aoa_to_sheet(filas);
        ws1['!cols'] = [{wch:16},{wch:40},{wch:15},{wch:16},{wch:30},{wch:30},{wch:14},{wch:12},{wch:11},{wch:18},{wch:30}];
        ws1['!autofilter'] = { ref: 'A1:K' + filas.length };
        XLSX.utils.book_append_sheet(wb, ws1, 'Clientas');
        // Hoja 2: el mapa provincia × asesora
        const res2 = [['Provincia'].concat(asesoras).concat(['TOTAL'])];
        provincias.forEach(pv => {
          const fila = [pv]; let t = 0;
          asesoras.forEach(a => { const n = matriz[pv+'|'+a] || 0; fila.push(n || ''); t += n; });
          fila.push(t); res2.push(fila);
        });
        const tot = ['TOTAL']; asesoras.forEach(a => tot.push(clientas.filter(c => c.asesora === a).length)); tot.push(clientas.length);
        res2.push(tot);
        const ws2 = XLSX.utils.aoa_to_sheet(res2);
        ws2['!cols'] = [{wch:18}].concat(asesoras.map(()=>({wch:16}))).concat([{wch:8}]);
        XLSX.utils.book_append_sheet(wb, ws2, 'Mapa por provincia');
        // Hoja 3: los códigos de categoría válidos, para llenar la columna nueva sin errores
        // Para cada categoría, la vendedora con que Contifico la usa en la mayoría de sus
        // clientas: es la pareja que hay que escribir en las dos columnas nuevas.
        const parejas = {};
        rP.rows.forEach(p => {
          const k = String(p.categoria||'').trim(); const v = String(p.vendedor||'').trim();
          if (!k || !v) return;
          parejas[k] = parejas[k] || {}; parejas[k][v] = (parejas[k][v] || 0) + 1;
        });
        const res3 = [['NUEVA CATEGORÍA (escribir así)','NUEVA VENDEDORA (escribir así)','Asesora en la app','Clientas hoy']];
        Object.keys(parejas).sort().forEach(k => {
          const top = Object.entries(parejas[k]).sort((a,b)=>b[1]-a[1])[0];
          res3.push([k, top ? top[0] : '', mapa[k.toUpperCase()] || '', Object.values(parejas[k]).reduce((a,b)=>a+b,0)]);
        });
        const ws3 = XLSX.utils.aoa_to_sheet(res3);
        ws3['!cols'] = [{wch:30},{wch:36},{wch:26},{wch:12}];
        XLSX.utils.book_append_sheet(wb, ws3, 'Categorías válidas');
        const buf = XLSX.write(wb, { type:'buffer', bookType:'xlsx' });
        const hoyS = nowEC().toLocaleDateString('en-CA');
        res.writeHead(200,{
          'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          'Content-Disposition':`attachment; filename="ASIGNACION_CLIENTAS_${hoyS}.xlsx"`,
          'Cache-Control':'no-cache'
        });
        res.end(buf);
        return;
      }

      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, anio, total: clientas.length,
        asesoras: asesoras.map(a => ({ nombre: a, activa: a !== SIN && esActiva(a), sin: a === SIN,
          clientas: clientas.filter(c => c.asesora === a).length })),
        provincias, matriz, clientas }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── CXC: qué tiene que cobrar cada asesora ───────────────────────────────────
  // Cruza la cartera viva de Contifico (quién debe y cuánto) con el directorio de
  // personas (a qué asesora pertenece cada clienta, por su código de categoría).
  // No pide subir ningún archivo: la cartera ya se sincroniza sola.
  if (urlPath === '/api/cxc' && req.method === 'GET') {
    try {
      if (!CARTERA.at) sincronizarCartera().catch(e=>console.error(e));
      const mapa = await mapaCategorias();
      const r = await pool.query('SELECT cedula, ruc, razon_social, vendedor, categoria FROM personas');

      // Índices para encontrar a la clienta por cédula/RUC y, si no, por nombre
      const porDig = {}, porNom = {};
      const nz = s => String(s||'').normalize('NFD').replace(/[̀-ͯ]/g,'')
        .toUpperCase().replace(/[^A-Z0-9 ]+/g,' ').replace(/\s+/g,' ').trim();
      r.rows.forEach(p => {
        const cod = String(p.categoria||'').trim().toUpperCase();
        const asesora = (cod && mapa[cod]) ? mapa[cod] : (p.vendedor || null);
        if (!asesora) return;
        [p.ruc, p.cedula].forEach(d => {
          const k = String(d||'').replace(/\D/g,'');
          if (k) { porDig[k] = asesora; if (k.length === 13) porDig[k.substring(0,10)] = asesora; }
        });
        const n = nz(p.razon_social);
        if (n) porNom[n] = asesora;
      });

      const SIN = 'Sin asesora';
      const grupos = {};
      (CARTERA.todos_clientes || []).forEach(c => {
        const d = String(c.ident||'').replace(/\D/g,'');
        const asesora = porDig[d] || (d.length === 13 ? porDig[d.substring(0,10)] : null)
                      || porNom[nz(c.nombre)] || SIN;
        const vacio = () => ({ por_vencer:0, d30:0, d60:0, d90:0, d120:0, mas120:0 });
        if (!grupos[asesora]) grupos[asesora] = { asesora, total:0, vencido:0, tramos:vacio(), clientes:[] };
        grupos[asesora].total += c.total;
        grupos[asesora].vencido += c.vencido;
        const t = c.tramos || vacio();
        Object.keys(grupos[asesora].tramos).forEach(k => { grupos[asesora].tramos[k] += (+t[k] || 0); });
        grupos[asesora].clientes.push({ nombre:c.nombre, debe:c.total, vencido:c.vencido,
          atraso:c.atraso, tramos:t, facturas:c.facturas || [] });
      });
      const r2 = x => Math.round(x*100)/100;
      let lista = Object.values(grupos).map(g => ({
        asesora: g.asesora, total: r2(g.total), vencido: r2(g.vencido),
        tramos: Object.fromEntries(Object.entries(g.tramos).map(([k,v])=>[k, r2(v)])),
        clientes: g.clientes.sort((a,b)=>b.debe-a.debe)
      })).sort((a,b) => a.asesora === SIN ? 1 : b.asesora === SIN ? -1 : b.total - a.total);

      // Una asesora solo ve SU cartera, y el filtro se hace aquí: si se hiciera en el
      // navegador, la lista completa igual habría viajado hasta su equipo.
      const s = req.sesion || {};
      // Ver toda la cartera es un permiso, no un rol: así se le puede dar a quien cobra
      // sin tener que hacerla admin. El admin lo tiene siempre.
      const modsS = await modulosDe(s.id);
      const verTodo = s.rol === 'admin' || modsS.includes('cxc_todo') || modsS.includes('ver_clientes_todas');
      if (!verTodo) {
        const ancla = x => nz(x).split(' ').slice(0,2).join(' ');
        const mia = ancla(s.nombre || '');
        lista = lista.filter(g => mia && ancla(g.asesora) === mia);
      }
      const totalVisible = r2(lista.reduce((a,g)=>a+g.total, 0));
      const vencidoVisible = r2(lista.reduce((a,g)=>a+g.vencido, 0));

      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, sincronizando: CARTERA_EN_CURSO, at: CARTERA.at,
        progreso: CARTERA_EN_CURSO ? {
          segundos: Math.round((Date.now() - (CARTERA_PROGRESO.inicio||Date.now()))/1000),
          paginas: CARTERA_PROGRESO.paginas, facturas: CARTERA_PROGRESO.facturas } : null,
        total: totalVisible, vencida: vencidoVisible, todo: verTodo, grupos: lista }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/cartera-asignada' && req.method === 'GET') {
    try {
      const mapa = await mapaCategorias();
      const filtro = String(urlObj.searchParams.get('asesora') || '').trim();
      const anclaC = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'')
        .toUpperCase().split(/\s+/).slice(0,2).join(' ');

      const r = await pool.query(
        `SELECT cedula, ruc, razon_social, telefono, email, vendedor, categoria
           FROM personas ORDER BY razon_social`);

      // Historial de compras por cédula/RUC, desde el mismo caché que alimenta los paneles
      const hist = {};
      Object.entries(DATA_CACHE || {}).forEach(([vend, clientes]) => {
        (clientes||[]).forEach(c => {
          const d = String(c.ruc || '').replace(/\D/g,'');
          if (!d) return;
          const freq = (c.frecuencia || []).filter(f => (f.total||0) > 0);
          let ult = null;
          freq.forEach(f => { const k = f.anio*100 + f.mes; if (!ult || k > ult) ult = k; });
          const prev = hist[d];
          const item = { total: c.total || 0, compras: c.num_compras || 0, ultima: ult, vendedora: vend };
          if (!prev) hist[d] = item;
          else {
            prev.total += item.total; prev.compras += item.compras;
            if (item.ultima && (!prev.ultima || item.ultima > prev.ultima)) { prev.ultima = item.ultima; prev.vendedora = vend; }
          }
        });
      });

      const hoyC = nowEC();
      const mesHoy = hoyC.getFullYear()*100 + (hoyC.getMonth()+1);
      const mesesDesde = k => {
        if (!k) return null;
        const a = Math.floor(k/100), m = k%100;
        return (hoyC.getFullYear() - a) * 12 + ((hoyC.getMonth()+1) - m);
      };

      const lista = [];
      const sinAsignar = [];
      r.rows.forEach(p => {
        const cod = String(p.categoria||'').trim().toUpperCase();
        const asesora = (cod && mapa[cod]) ? mapa[cod] : (p.vendedor || null);
        const d = String(p.ruc || p.cedula || '').replace(/\D/g,'');
        const h = d ? (hist[d] || hist[d.substring(0,10)] || null) : null;
        const fila = {
          nombre: p.razon_social, identificacion: p.ruc || p.cedula || '',
          telefono: p.telefono || '', email: p.email || '',
          categoria: p.categoria || null, asesora,
          asignada_por: (cod && mapa[cod]) ? 'categoria' : (p.vendedor ? 'vendedor_asignado' : null),
          total_historico: h ? Math.round(h.total*100)/100 : 0,
          compras: h ? h.compras : 0,
          ultima_compra: h && h.ultima ? (Math.floor(h.ultima/100) + '-' + String(h.ultima%100).padStart(2,'0')) : null,
          meses_sin_comprar: h ? mesesDesde(h.ultima) : null,
          facturada_por: h ? h.vendedora : null
        };
        if (!asesora) { sinAsignar.push(fila); return; }
        if (filtro && anclaC(asesora) !== anclaC(filtro)) return;
        lista.push(fila);
      });

      // Primero las que llevan más tiempo sin comprar: son las que hay que trabajar
      lista.sort((a,b) => (b.meses_sin_comprar ?? 999) - (a.meses_sin_comprar ?? 999));

      const porAsesora = {};
      lista.forEach(x => { porAsesora[x.asesora] = (porAsesora[x.asesora]||0) + 1; });

      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, total: lista.length, sin_asignar: sinAsignar.length,
        por_asesora: porAsesora, mapa_codigos: mapa, clientas: lista }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Diagnóstico: ¿qué campos trae una persona de Contifico y dónde vive la "Categoría"?
  // Sirve para saber si se puede usar ese código (Ase.MFG) en vez del nombre de la vendedora.
  if (urlPath === '/api/personas/raw' && req.method === 'GET') {
    try {
      if (!API_KEY) throw new Error('CONTIFICO_API_KEY no configurada');
      const ced = String(urlObj.searchParams.get('cedula') || '').replace(/\D/g,'');
      if (!ced) throw new Error('Falta ?cedula=');
      let persona = null;
      for (const campo of (ced.length === 13 ? ['ruc','cedula'] : ['cedula','ruc'])) {
        const r = await fetch(`https://api.contifico.com/sistema/api/v1/persona/?${campo}=${ced}&page_size=5`,
          { headers: { 'Authorization': API_KEY, 'Accept':'application/json' } });
        if (!r.ok) continue;
        const d = await r.json();
        const lista = Array.isArray(d) ? d : (d.results || []);
        if (lista.length) { persona = lista[0]; break; }
      }
      if (!persona) throw new Error('No se encontró esa persona en Contifico');
      // Campos que contienen algo parecido a un código de asesora
      const pistas = {};
      Object.entries(persona).forEach(([k,v]) => {
        const t = String(v == null ? '' : (typeof v === 'object' ? JSON.stringify(v) : v));
        if (t && t.length < 60 && /ase|prof|categor/i.test(k + ' ' + t)) pistas[k] = v;
      });
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, campos_con_pinta_de_categoria: pistas, persona }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Cuántas clientas hay por categoría: si la categoría sirve como dueño de la cartera,
  // aquí se ve el reparto y cuántas quedarían sin asignar.
  if (urlPath === '/api/personas/categorias' && req.method === 'GET') {
    try {
      if (!API_KEY) throw new Error('CONTIFICO_API_KEY no configurada');
      const campo = String(urlObj.searchParams.get('campo') || 'categoria_nombre');
      const personas = [];
      let url = 'https://api.contifico.com/sistema/api/v2/persona/?page_size=100';
      let pag = 0;
      while (url && pag < 500) {
        const r = await fetch(url, { headers: { 'Authorization': API_KEY, 'Accept':'application/json' } });
        if (!r.ok) break;
        const d = await r.json();
        if (Array.isArray(d)) { personas.push(...d); url = null; }
        else { personas.push(...(d.results || [])); url = d.next || null; }
        pag++;
      }
      const conteo = {}; const ejemplos = {};
      personas.forEach(p => {
        let v = p[campo];
        if (v && typeof v === 'object') v = v.nombre || v.id || JSON.stringify(v);
        const k = String(v == null || v === '' ? '(sin categoría)' : v).trim();
        conteo[k] = (conteo[k] || 0) + 1;
        if (!ejemplos[k]) ejemplos[k] = p.razon_social;
      });
      const orden = Object.entries(conteo).sort((a,b) => b[1] - a[1])
        .map(([k,n]) => ({ categoria:k, clientas:n, ejemplo: ejemplos[k] }));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, campo_leido: campo, personas_leidas: personas.length, reparto: orden }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Comportamiento de pago por clienta: días promedio y semáforo.
  // El mapa completo lo carga la app una vez y lo usa en Pedidos y en la ficha del cliente.
  if (urlPath === '/api/comportamiento-pago' && req.method === 'GET') {
    try {
      const ced = String(urlObj.searchParams.get('cedula') || '').replace(/\D/g,'');
      if (!PAGOS_RESUMEN.at || urlObj.searchParams.get('refrescar') === '1') await resumenComportamientoPago();
      if (ced) {
        const info = PAGOS_RESUMEN.mapa[ced] || (ced.length===13 ? PAGOS_RESUMEN.mapa[ced.substring(0,10)] : null) || null;
        // Detalle factura por factura, para poder auditar el promedio
        const det = await pool.query(
          `SELECT documento, TO_CHAR(fecha_emision,'YYYY-MM-DD') AS emision,
                  TO_CHAR(pagado_at,'YYYY-MM-DD') AS pagado, dias_en_pagar, dias_credito, total, medible
           FROM facturas_pago WHERE identificacion LIKE $1 ORDER BY fecha_emision DESC LIMIT 40`,
          [ced.substring(0,10) + '%']);
        res.writeHead(200,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok:true, cedula: ced, resumen: info, facturas: det.rows }, null, 2));
        return;
      }
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, at: PAGOS_RESUMEN.at, total: Object.keys(PAGOS_RESUMEN.mapa).length, mapa: PAGOS_RESUMEN.mapa }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Mapa ligero de cupos por cédula/RUC, para mostrar el crédito actual en la ficha
  // de cada clienta sin tener que consultar Contifico una por una.
  if (urlPath === '/api/creditos-mapa' && req.method === 'GET') {
    const mapa = {};
    Object.entries(CREDITO_CACHE || {}).forEach(([k, v]) => {
      if (v && v.cupo > 0) mapa[k] = { cupo: v.cupo, dias: v.dias || 0 };
    });
    res.writeHead(200, {'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok:true, total: Object.keys(mapa).length, mapa,
      comerciales: COMERCIAL_CACHE, comerciales_nombre: COMERCIAL_POR_NOMBRE }));
    return;
  }

  if (urlPath === '/api/creditos/sync') {
    sincronizarCreditos().catch(e=>console.error(e));
    res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, msg:'Sincronizando créditos desde Contifico'}));
    return;
  }
  // Diagnóstico de crédito: ?cedula=... o ?nombre=...
  if (urlPath === '/api/creditos/debug' && req.method === 'GET') {
    try {
      const ced = String(urlObj.searchParams.get('cedula')||'').replace(/\D/g,'');
      const nom = String(urlObj.searchParams.get('nombre')||'').toUpperCase().trim();
      if (urlObj.searchParams.get('sync') === '1' || !Object.keys(CREDITO_CACHE).length) { await sincronizarCreditos(); }
      const enCache = ced ? (CREDITO_CACHE[ced] || (ced.length===13?CREDITO_CACHE[ced.substring(0,10)]:null) || CREDITO_CACHE[ced+'001'] || null) : null;
      // Consultar en vivo a Contifico
      let vivo = [];
      if (ced) {
        for (const p of (ced.length===13 ? ['ruc','cedula'] : ['cedula','ruc'])) {
          try {
            const rr = await fetch(`https://api.contifico.com/sistema/api/v1/persona/?${p}=${ced}&page_size=5`, { headers:{'Authorization':API_KEY,'Accept':'application/json'} });
            const dd = await rr.json();
            const lista = Array.isArray(dd) ? dd : (dd.results||[]);
            lista.forEach(x => vivo.push({ id:x.id, razon_social:x.razon_social, cedula:x.cedula, ruc:x.ruc, cupo_credito:x.cupo_credito, dias_credito:x.dias_credito, aplicar_cupo:x.aplicar_cupo }));
            if (vivo.length) break;
          } catch(e) {}
        }
      }
      const porNombre = nom ? Object.entries(CREDITO_CACHE).filter(([k,v]) => String(v.nombre||'').toUpperCase().includes(nom)).slice(0,5).map(([k,v])=>({clave:k, ...v})) : [];
      const conCupo = Object.values(CREDITO_CACHE).filter(v=>v.cupo>0).length;
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, sincronizacion: CREDITO_SYNC_LOG, ultima_sync: CREDITO_SYNC_AT, personas_en_cache: Object.keys(CREDITO_CACHE).length,
        claves_con_cupo: conCupo, en_cache: enCache, en_contifico_ahora: vivo, coincidencias_por_nombre: porNombre }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── NÓMINA: subida de roles mensuales y consulta ──────────────────────────
  if (urlPath === '/api/nomina/subir' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) throw new Error('No se encontró archivo');
      const mesParam = urlObj.searchParams.get('mes') || '';
      const wb = XLSX.read(archivo.buffer, { type: 'buffer' });

      // ── ¿Es una planilla de UTILIDADES / pago extra? (hoja PLANILLA con "PAGO ACUMULADO")
      const hojaPlan = wb.SheetNames.find(n => n.toUpperCase().includes('PLANILLA'));
      if (hojaPlan && !wb.SheetNames.some(n => n.toUpperCase().includes('ROL'))) {
        const fp = XLSX.utils.sheet_to_json(wb.Sheets[hojaPlan], { header: 1, defval: null });
        let iH = -1;
        for (let i = 0; i < Math.min(10, fp.length); i++) {
          if ((fp[i]||[]).some(c => String(c||'').toUpperCase().includes('CEDULA') || String(c||'').toUpperCase().includes('CÉDULA'))) { iH = i; break; }
        }
        if (iH === -1) throw new Error('No se encontró la fila de encabezados en la planilla');
        const HP = (fp[iH]||[]).map(h => String(h||'').trim().toUpperCase());
        const idxCed = HP.findIndex(h => h.includes('CEDULA') || h.includes('CÉDULA'));
        const idxNom = HP.findIndex(h => h.includes('EMPLEADO') || h.includes('CARGO'));
        const idxTot = HP.findIndex(h => h.includes('ACUMULADO') || h.includes('TOTAL'));
        // Fecha de pago (busca "FECHA DE PAGO" en las primeras filas)
        let fechaPago = null;
        for (let i = 0; i < Math.min(10, fp.length); i++) {
          const fila = fp[i] || [];
          const j = fila.findIndex(c => String(c||'').toUpperCase().includes('FECHA DE PAGO'));
          if (j >= 0) { fechaPago = fila.slice(j+1).find(v => v); break; }
        }
        let mesPago = mesParam;
        if (!/^\d{4}-\d{2}$/.test(mesPago) && fechaPago) {
          let d = null;
          if (fechaPago instanceof Date) d = fechaPago;
          else if (typeof fechaPago === 'number' && fechaPago > 20000) {
            // Excel guarda las fechas como número de serie desde el 30/12/1899
            d = new Date(Date.UTC(1899, 11, 30) + fechaPago * 86400000);
          } else {
            const t = String(fechaPago).trim();
            const m1 = t.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/); // dd/mm/aaaa
            if (m1) {
              let anio = parseInt(m1[3]); if (anio < 100) anio += 2000;
              d = new Date(anio, parseInt(m1[2]) - 1, parseInt(m1[1]));
            } else {
              const dd = new Date(t);
              if (!isNaN(dd) && dd.getFullYear() > 2000) d = dd;
            }
          }
          if (d && !isNaN(d) && d.getFullYear() > 2000) mesPago = `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
        }
        if (!/^\d{4}-\d{2}$/.test(mesPago)) throw new Error('No se pudo determinar el mes de pago de la planilla');
        const conceptoP = String(archivo.filename||'').toUpperCase().includes('DECIMO') ? 'Décimo cuarto' : 'Utilidades';
        // Limpiar cargas previas con fecha mal interpretada (ej. 1970)
        await pool.query("DELETE FROM nomina_extras WHERE mes_key < '2015-01'");
        const numP = v => { const x = parseFloat(v); return isNaN(x) ? 0 : x; };
        let n2 = 0;
        for (let i = iH + 1; i < fp.length; i++) {
          const f = fp[i] || [];
          const ced = String(f[idxCed] || '').replace(/\D/g,'');
          const val = numP(f[idxTot]);
          if (ced.length < 10 || !val) continue;
          await pool.query(
            `INSERT INTO nomina_extras(mes_key,cedula,empleado,concepto,valor) VALUES($1,$2,$3,$4,$5)
             ON CONFLICT (mes_key,cedula,concepto) DO UPDATE SET valor=$5, empleado=$3`,
            [mesPago, ced, String(f[idxNom]||'').substring(0,290), conceptoP, val]);
          n2++;
        }
        if (!n2) throw new Error('No se encontraron pagos en la planilla');
        res.writeHead(200,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok:true, tipo:'extra', concepto: conceptoP, mes: mesPago, empleados: n2 }));
        return;
      }

      const hojaRol = wb.SheetNames.find(n => n.toUpperCase().includes('ROL')) || wb.SheetNames[0];
      const filas = XLSX.utils.sheet_to_json(wb.Sheets[hojaRol], { header: 1, defval: null });
      // Encabezados en la fila que contiene 'Empleado'
      let iHdr = -1;
      for (let i = 0; i < Math.min(8, filas.length); i++) {
        if ((filas[i]||[]).some(c => String(c||'').trim().toLowerCase() === 'empleado')) { iHdr = i; break; }
      }
      if (iHdr === -1) throw new Error('No se encontró la fila de encabezados (columna "Empleado")');
      const H = (filas[iHdr]||[]).map(h => String(h||'').trim().toLowerCase());
      const col = (...claves) => {
        for (const k of claves) {
          const idx = H.findIndex(h => h.includes(k));
          if (idx >= 0) return idx;
        }
        return -1;
      };
      const C = {
        cedula: col('cédula','cedula'), empleado: col('empleado'), cargo: col('cargo'),
        dias: col('días trabajados','dias trabajados'), sueldo: col('sueldo'),
        he100: col('horas extra 100'), he50: col('horas extra 50'),
        movApo: col('movilización aportable','movilizacion aportable'), comis: col('comisiones'),
        bonif: col('bonificaciones'), mov: col('movilización','movilizacion'), alim: col('alimentación','alimentacion'),
        d3m: col('décimo tercero men','decimo tercero men'), d4m: col('décimo cuarto men','decimo cuarto men'),
        frm: col('fondo de reserva men'), totIng: col('total ingresos'),
        iess: col('iess aporte'), ret: col('retencion renta','retención renta'),
        faltas: col('descuento faltas'), anticipo: col('anticipo sueldo'), consumos: col('descuentos consumos'),
        totEgr: col('total egresos'), totRec: col('total a recibir'),
        d3ac: col('decimo tercer sueldo acumulado','décimo tercer sueldo acumulado'),
        d4ac: col('decimo cuarto sueldo acumulado','décimo cuarto sueldo acumulado'),
        patron: col('aportes patronales'), ccc: col('valor ccc'), vac: col('vacaciones'), fr: col('fondos de reserva')
      };
      if (C.empleado < 0 || C.totRec < 0) throw new Error('El archivo no tiene el formato del rol (faltan columnas Empleado / Total a recibir)');
      // Cargos que se muestran siempre así, sin importar lo que diga el Excel
      const CARGOS_FIJOS = { '1722165089': 'JEFE DE MARCA / CAPACITADORA' };
      const num = (fila, idx) => { if (idx < 0) return 0; const v = parseFloat(fila[idx]); return isNaN(v) ? 0 : v; };
      const registros = [];
      for (let i = iHdr + 1; i < filas.length; i++) {
        const f = filas[i] || [];
        const nom = String(f[C.empleado] || '').trim();
        const ced = String(f[C.cedula] || '').trim();
        if (!nom || !ced) continue;                       // salta totales y filas vacías
        if (/^total/i.test(nom)) continue;
        const ingresos = num(f, C.totIng) || (num(f,C.sueldo)+num(f,C.he100)+num(f,C.he50)+num(f,C.movApo)+num(f,C.comis)+num(f,C.bonif)+num(f,C.mov)+num(f,C.alim)+num(f,C.d3m)+num(f,C.d4m)+num(f,C.frm));
        const patron = num(f, C.patron), ccc = num(f, C.ccc), vac = num(f, C.vac);
        const p3 = num(f, C.d3ac), p4 = num(f, C.d4ac), pfr = num(f, C.fr);
        const costo = Math.round((ingresos + patron + ccc + vac + p3 + p4 + pfr) * 100) / 100;
        registros.push({
          cedula: ced, empleado: nom, cargo: CARGOS_FIJOS[ced.replace(/\D/g,'')] || String(f[C.cargo]||'').trim(), dias: num(f,C.dias),
          sueldo: num(f,C.sueldo), horas_extra: num(f,C.he100)+num(f,C.he50),
          movilizacion: num(f,C.movApo)+num(f,C.mov)+num(f,C.alim), comisiones: num(f,C.comis),
          bonificaciones: num(f,C.bonif), decimo_tercero: num(f,C.d3m), decimo_cuarto: num(f,C.d4m),
          fondo_reserva: num(f,C.frm), total_ingresos: ingresos, iess_personal: num(f,C.iess),
          retencion: num(f,C.ret), anticipos: num(f,C.anticipo), otros_egresos: num(f,C.faltas)+num(f,C.consumos),
          total_egresos: num(f,C.totEgr), total_recibir: num(f,C.totRec),
          aportes_patronales: patron, valor_ccc: ccc, vacaciones: vac,
          prov_decimo_tercero: p3, prov_decimo_cuarto: p4, prov_fondo_reserva: pfr, costo_empresa: costo
        });
      }
      if (!registros.length) throw new Error('No se encontraron empleados en el archivo');
      // Mes: del parámetro o deducido del nombre del archivo
      let mesKey = mesParam;
      if (!/^\d{4}-\d{2}$/.test(mesKey)) {
        const MES_NOM = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
        const nombreArch = String(archivo.filename || '').toLowerCase();
        const mIdx = MES_NOM.findIndex(m => nombreArch.includes(m));
        const anioM = (nombreArch.match(/20\d{2}/) || [])[0] || (nombreArch.match(/\b(\d{2})\b/) ? '20'+nombreArch.match(/(\d{2})(?!.*\d)/)[1] : String(nowEC().getFullYear()));
        if (mIdx < 0) throw new Error('No se pudo deducir el mes del archivo — indícalo al subir');
        mesKey = `${anioM}-${String(mIdx+1).padStart(2,'0')}`;
      }
      await pool.query('DELETE FROM nomina_detalle WHERE mes_key=$1', [mesKey]);
      for (const r2 of registros) {
        await pool.query(
          `INSERT INTO nomina_detalle(mes_key,cedula,empleado,cargo,dias,sueldo,horas_extra,movilizacion,comisiones,bonificaciones,
             decimo_tercero,decimo_cuarto,fondo_reserva,total_ingresos,iess_personal,retencion,anticipos,otros_egresos,
             total_egresos,total_recibir,aportes_patronales,valor_ccc,vacaciones,prov_decimo_tercero,prov_decimo_cuarto,prov_fondo_reserva,costo_empresa)
           VALUES($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16,$17,$18,$19,$20,$21,$22,$23,$24,$25,$26,$27)`,
          [mesKey, r2.cedula, r2.empleado, r2.cargo, r2.dias, r2.sueldo, r2.horas_extra, r2.movilizacion, r2.comisiones, r2.bonificaciones,
           r2.decimo_tercero, r2.decimo_cuarto, r2.fondo_reserva, r2.total_ingresos, r2.iess_personal, r2.retencion, r2.anticipos, r2.otros_egresos,
           r2.total_egresos, r2.total_recibir, r2.aportes_patronales, r2.valor_ccc, r2.vacaciones, r2.prov_decimo_tercero, r2.prov_decimo_cuarto, r2.prov_fondo_reserva, r2.costo_empresa]);
      }
      const costoTotal = Math.round(registros.reduce((a,x)=>a+x.costo_empresa,0)*100)/100;
      await pool.query(
        `INSERT INTO nomina_meses(mes_key,archivo,subido_por,subido_at,empleados,costo_total) VALUES($1,$2,$3,NOW(),$4,$5)
         ON CONFLICT (mes_key) DO UPDATE SET archivo=$2, subido_por=$3, subido_at=NOW(), empleados=$4, costo_total=$5`,
        [mesKey, String(archivo.filename||'').substring(0,290), String(urlObj.searchParams.get('usuario')||'').substring(0,250), registros.length, costoTotal]);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, mes: mesKey, empleados: registros.length, costo_total: costoTotal }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/nomina' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      await pool.query("UPDATE nomina_detalle SET cargo='JEFE DE MARCA / CAPACITADORA' WHERE REGEXP_REPLACE(cedula,'\\D','','g')='1722165089' AND cargo <> 'JEFE DE MARCA / CAPACITADORA'");
      const r = await pool.query('SELECT * FROM nomina_detalle ORDER BY mes_key, empleado');
      const m = await pool.query("SELECT mes_key, archivo, empleados, costo_total, TO_CHAR(subido_at,'DD/MM/YYYY') AS subido FROM nomina_meses ORDER BY mes_key");
      const ex = await pool.query('SELECT mes_key, cedula, empleado, concepto, valor FROM nomina_extras ORDER BY mes_key');
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, detalle: r.rows, meses: m.rows, extras: ex.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (/^\/api\/nomina\/\d{4}-\d{2}$/.test(urlPath) && req.method === 'DELETE') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const mk = urlPath.split('/').pop();
      await pool.query('DELETE FROM nomina_detalle WHERE mes_key=$1', [mk]);
      await pool.query('DELETE FROM nomina_meses WHERE mes_key=$1', [mk]);
      await pool.query('DELETE FROM nomina_extras WHERE mes_key=$1', [mk]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── VISITAS: semanas justificadas (vacaciones, etc.) cuentan como meta cumplida ──
  if (urlPath === '/api/visitas-excepciones' && req.method === 'GET') {
    try {
      const mesE = urlObj.searchParams.get('mes'); // YYYY-MM
      // La primera semana del mes casi siempre arranca en el mes anterior (la del 31/8
      // pertenece a septiembre). Filtrar por el mes del lunes dejaba fuera esa semana:
      // se guardaba la justificación pero al recargar no volvía, y parecía que no grababa.
      const r = mesE
        ? await pool.query(
            `SELECT asesora, TO_CHAR(semana,'YYYY-MM-DD') AS semana, motivo
               FROM visitas_excepciones
              WHERE semana >= ($1 || '-01')::date - INTERVAL '6 days'
                AND semana <= (($1 || '-01')::date + INTERVAL '1 month' - INTERVAL '1 day')`, [mesE])
        : await pool.query("SELECT asesora, TO_CHAR(semana,'YYYY-MM-DD') AS semana, motivo FROM visitas_excepciones");
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify([])); }
    return;
  }
  if (urlPath === '/api/visitas-excepciones' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const ase = String(b.asesora||'').trim().substring(0,250);
      const sem = String(b.semana||'').substring(0,10);
      if (!ase || !sem) throw new Error('Faltan asesora o semana');
      if (b.activo === false) {
        await pool.query('DELETE FROM visitas_excepciones WHERE asesora=$1 AND semana=$2', [ase, sem]);
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, activo:false})); return;
      }
      await pool.query(
        `INSERT INTO visitas_excepciones(asesora, semana, motivo, creado_por) VALUES($1,$2,$3,$4)
         ON CONFLICT (asesora, semana) DO UPDATE SET motivo=$3, creado_por=$4`,
        [ase, sem, String(b.motivo||'Vacaciones').substring(0,90), String(b.creado_por||'').substring(0,250)]
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, activo:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── SEGUIMIENTO: marcar clienta como contactada ──
  if (urlPath === '/api/seguimiento-contactos' && req.method === 'GET') {
    try {
      const r = await pool.query("SELECT cliente_key, cliente_nombre, asesora, comentario, contactado_at, TO_CHAR(contactado_at AT TIME ZONE 'America/Guayaquil','DD/MM/YYYY') AS fecha FROM seguimiento_contactos");
      const mapa = {};
      r.rows.forEach(x => { mapa[x.cliente_key] = { fecha: x.contactado_at ? x.fecha : '', asesora: x.asesora, comentario: x.comentario || '', contactado: !!x.contactado_at }; });
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(mapa));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({})); }
    return;
  }
  if (urlPath === '/api/seguimiento-contactos' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const key = String(b.cliente_key || '').substring(0,290);
      if (!key) throw new Error('Falta cliente_key');
      const nom = String(b.cliente_nombre||'').substring(0,490);
      const ase = String(b.asesora||'').substring(0,250);
      if ('comentario' in b && !('contactado' in b)) {
        // Solo guardar/actualizar el comentario (sin tocar la marca de contactada)
        await pool.query(
          `INSERT INTO seguimiento_contactos(cliente_key, cliente_nombre, asesora, comentario, contactado_at)
           VALUES($1,$2,$3,$4,NULL)
           ON CONFLICT (cliente_key) DO UPDATE SET comentario=$4, cliente_nombre=$2`,
          [key, nom, ase, String(b.comentario||'').substring(0,900)]
        );
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, comentario:String(b.comentario||'')})); return;
      }
      if (b.contactado === false) {
        // Desmarcar: se conserva el comentario
        await pool.query('UPDATE seguimiento_contactos SET contactado_at=NULL WHERE cliente_key=$1', [key]);
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, contactado:false})); return;
      }
      await pool.query(
        `INSERT INTO seguimiento_contactos(cliente_key, cliente_nombre, asesora, contactado_at)
         VALUES($1,$2,$3,NOW())
         ON CONFLICT (cliente_key) DO UPDATE SET cliente_nombre=$2, asesora=$3, contactado_at=NOW()`,
        [key, nom, ase]
      );
      const rf = await pool.query("SELECT TO_CHAR(contactado_at AT TIME ZONE 'America/Guayaquil','DD/MM/YYYY') AS fecha FROM seguimiento_contactos WHERE cliente_key=$1", [key]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, contactado:true, fecha: rf.rows[0]?.fecha || ''}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── ASIGNACIÓN DE PROVINCIAS PARA GIRAS (Visitas → Asignación) ──
  if (urlPath === '/api/asignacion-giras' && req.method === 'GET') {
    try {
      const raw = await getConfigApp('asignacion_giras', null);
      let asig = null;
      if (raw) { try { asig = JSON.parse(raw); } catch(e) {} }
      if (!asig) {
        asig = {
          'Liseth Gavilanes': ['Imbabura','Santo Domingo','Manabí'],
          'Daniela Villegas': ['Tungurahua','Chimborazo','Cotopaxi','Manabí'],
          'Karen Mora': ['Cantones de Guayas','Babahoyo'],
          'Nicole León': ['Azuay','El Oro','Santa Elena','Los Ríos']
        };
      }
      // Fusionar claves duplicadas ("Karen Mora" vs "Karen Rebeca Mora Cedeño") hacia el nombre del usuario
      try {
        const uR = await pool.query("SELECT nombre FROM usuarios WHERE rol IN ('asesora','jefa_ventas') AND activo=true");
        const nombresU = uR.rows.map(r => r.nombre);
        const normA = v => String(v||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().trim().split(/\s+/).filter(Boolean);
        const mismoA = (a,b) => { const wa=normA(a), wb=normA(b); if(!wa.length||!wb.length||wa[0]!==wb[0]) return false; if(wa.length<2||wb.length<2) return true; return wa.slice(1).some(w=>wb.includes(w))||wb.slice(1).some(w=>wa.includes(w)); };
        const fusion = {}; let cambioA = false;
        Object.entries(asig).forEach(([k, provs]) => {
          const u = nombresU.find(n => mismoA(n, k));
          const destino = u || k;
          if (destino !== k) cambioA = true;
          if (!fusion[destino]) fusion[destino] = [];
          (provs||[]).forEach(p => {
            if (!fusion[destino].some(x => String(x).toUpperCase() === String(p).toUpperCase())) fusion[destino].push(p);
            else cambioA = true;
          });
        });
        asig = fusion;
        if (cambioA) await setConfigApp('asignacion_giras', JSON.stringify(asig));
      } catch(e) {}
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, asignacion: asig }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/asignacion-giras' && req.method === 'POST') {
    try {
      const { asignacion } = await bodyJSON(req);
      if (!asignacion || typeof asignacion !== 'object') { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Datos inválidos'})); return; }
      await setConfigApp('asignacion_giras', JSON.stringify(asignacion));
      // Sincronizar hacia Visitas → Provincias y Sectores (solo agrega, nunca quita)
      try {
        for (const [ase, provs] of Object.entries(asignacion)) {
          for (const p of (provs||[])) {
            await pool.query('INSERT INTO asesor_provincias(asesora,provincia) VALUES($1,$2) ON CONFLICT DO NOTHING',
              [String(ase).trim().substring(0,250), String(p).trim().substring(0,250)]);
          }
        }
      } catch(e) { console.log('Sync asesor_provincias:', e.message); }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── PRESUPUESTO DE VENTAS (Reportes → Presupuesto) ──
  if (urlPath === '/api/presupuesto-config' && req.method === 'GET') {
    // Lectura abierta a cualquier usuario con sesión: son metas de venta del equipo, no
    // información sensible, y el panel de objetivos por equipo las necesita. Escribirlas
    // (POST) sigue siendo exclusivo de admin.
    try {
      const raw = await getConfigApp('presupuesto_ventas', null);
      let cfg = null;
      if (raw) { try { cfg = JSON.parse(raw); } catch(e) {} }
      // Migración: la escalera de la nueva asesora ERAYBA vive bajo 'Nueva Asesora'
      // (el nombre real se pondrá renombrando a la usuaria cuando entre)
      if (cfg && cfg.overrides && cfg.overrides['Mayra Taipe']) {
        cfg.overrides['Nueva Asesora'] = Object.assign({}, cfg.overrides['Mayra Taipe'], cfg.overrides['Nueva Asesora'] || {});
        delete cfg.overrides['Mayra Taipe'];
        if (cfg.pct && 'Mayra Taipe' in cfg.pct) { delete cfg.pct['Mayra Taipe']; }
        await setConfigApp('presupuesto_ventas', JSON.stringify(cfg));
      }
      if (!cfg) {
        // Defaults iniciales: ultimátum de Nicole (ago 2026) + escalera de Mayra (sep 2026 → sep 2027)
        const escalera = {};
        let v = 4000, a = 2026, m = 9;
        for (let i = 0; i < 13; i++) {
          escalera[`${a}-${String(m).padStart(2,'0')}`] = v;
          v += 1000; m++; if (m > 12) { m = 1; a++; }
        }
        cfg = {
          pct: {},
          overrides: {
            'Nicole Yanira Leon Marquez': { '2026-08': 4000 },
            'Nueva Asesora': escalera
          },
          snapshots: {}
        };
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, config: cfg }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/presupuesto-config' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const { config } = await bodyJSON(req);
      if (!config || typeof config !== 'object') { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Config inválida'})); return; }
      await setConfigApp('presupuesto_ventas', JSON.stringify(config));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── PESOS DE KPIS para el pago de comisiones (Resumen del mes) ──
  if (urlPath === '/api/kpis-pesos' && req.method === 'GET') {
    try {
      const raw = await getConfigApp('kpis_pesos', null);
      let pesos = { visitas: 33.33, provincia: 33.33, casa: 33.33, nuevos: 0, seguimiento: 0 };
      if (raw) { try { pesos = Object.assign(pesos, JSON.parse(raw)); } catch(e) {} }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, pesos }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/kpis-pesos' && req.method === 'POST') {
    try {
      const { pesos } = await bodyJSON(req);
      if (!pesos || typeof pesos !== 'object') { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Pesos inválidos'})); return; }
      const limpio = {};
      ['visitas','provincia','casa','nuevos','seguimiento'].forEach(k => { limpio[k] = Math.max(0, Math.min(100, parseFloat(pesos[k]) || 0)); });
      await setConfigApp('kpis_pesos', JSON.stringify(limpio));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── META DE VENTAS por asesora (monto, mes objetivo y leyenda de recompensa) ──
  if (urlPath === '/api/meta-ventas' && req.method === 'GET') {
    try {
      const raw = await getConfigApp('meta_ventas', null);
      const porDefecto = {
        metas: {
          'Daniela Villegas Chamorro': 13500,
          'Giovanna Portilla': 17600,
          'Karen Rebeca Mora Cedeño': 8100,
          'Liseth Gavilanes': 14800,
          'Nicole Yanira Leon Marquez': 4949,
          'María Caridad': 3000
        },
        mes_meta: 9,
        leyenda: 'Recompensa: Zapatos OnCloud y $200 de bono'
      };
      let config = porDefecto;
      if (raw) { try { config = JSON.parse(raw); } catch(e) {} }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, config }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/meta-ventas' && req.method === 'POST') {
    try {
      const { config } = await bodyJSON(req);
      if (!config || typeof config !== 'object') { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Config inválida'})); return; }
      await setConfigApp('meta_ventas', JSON.stringify(config));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── KPI CLIENTES NUEVOS (automático, sin Excel mensual) ────────────────────
  // Línea base = tabla personas (último Excel; las alumnas insertadas por el sync de
  // institutos NO cuentan como base — deben contar como nuevas para su asesora).
  // Nueva = cliente en ventas de Contifico cuya cédula/RUC no está en la base, contada
  // en el mes de su PRIMERA factura para la vendedora de esa primera factura.
  if (urlPath === '/api/kpi-clientes-nuevos' && req.method === 'GET') {
    try {
      const anio = parseInt(urlObj.searchParams.get('anio')) || new Date().getFullYear();
      const mes = parseInt(urlObj.searchParams.get('mes')) || (new Date().getMonth() + 1);
      const rp = await pool.query("SELECT cedula, ruc, razon_social FROM personas WHERE origen IS DISTINCT FROM 'institutos' AND origen IS DISTINCT FROM 'excel_nuevo'");
      const normK = x => String(x||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().replace(/[^A-Z ]/g,' ').replace(/\s+/g,' ').trim();
      const baseCed = new Set(); const baseNom = new Set();
      rp.rows.forEach(pr => {
        [pr.cedula, pr.ruc].forEach(v => {
          const d = String(v||'').replace(/\D/g,'');
          if (d) { baseCed.add(d); if (d.length === 13) baseCed.add(d.substring(0,10)); }
        });
        const n = normK(pr.razon_social); if (n) baseNom.add(n);
      });
      // Primera compra global por cliente en TODO el histórico de DATA
      const porCliente = {};
      Object.entries(DATA_CACHE || {}).forEach(([vend, clientes]) => {
        (clientes || []).forEach(c => {
          const ced = String(c.ruc||'').replace(/\D/g,'');
          const key = ced || ('nom:' + normK(c.nombre));
          (c.frecuencia || []).forEach(f => {
            if (!f.anio || !f.mes || !((f.compras||0) > 0 || (f.total||0) > 0)) return;
            const cur = porCliente[key];
            if (!cur || f.anio < cur.anio || (f.anio === cur.anio && f.mes < cur.mes)) {
              porCliente[key] = { anio: f.anio, mes: f.mes, vend, nombre: c.nombre, ced };
            }
          });
        });
      });
      const asesoras = {}; let total = 0;
      Object.values(porCliente).forEach(pc => {
        if (pc.anio !== anio || pc.mes !== mes) return;
        if (pc.ced) {
          if (baseCed.has(pc.ced) || (pc.ced.length === 13 && baseCed.has(pc.ced.substring(0,10)))) return;
        } else if (baseNom.has(normK(pc.nombre))) return;
        if (!asesoras[pc.vend]) asesoras[pc.vend] = { cantidad: 0, nombres: [] };
        asesoras[pc.vend].cantidad++;
        asesoras[pc.vend].nombres.push(pc.nombre);
        total++;
      });
      Object.values(asesoras).forEach(a => a.nombres.sort());
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, anio, mes, asesoras, total }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── REFERIDOS ──────────────────────────────────────────────────────────────
  // GET /api/referidos → lista completa
  if (urlPath === '/api/referidos' && req.method === 'GET') {
    try {
      const r = await pool.query(
        `SELECT id, cliente, referido, telefono, TO_CHAR(fecha,'YYYY-MM-DD') AS fecha_dia,
                contactado, contactado_at, bono, bono_at, primera_compra, primera_compra_at
         FROM referidos ORDER BY fecha DESC NULLS LAST, id DESC`
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(r.rows));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({error:e.message})); }
    return;
  }
  // POST /api/referidos/sync → resincronización manual (?historial=1 incluye ya leídos)
  if (urlPath === '/api/referidos/sync' && req.method === 'POST') {
    try {
      const incluirLeidos = urlObj.searchParams.get('historial') === '1';
      const resultado = await sincronizarReferidos({ incluirLeidos });
      res.writeHead(resultado.ok ? 200 : 500,{'Content-Type':'application/json'}); res.end(JSON.stringify(resultado));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // PUT /api/referidos/:id → actualizar contactado / bono / primera_compra (dinámico:
  // solo toca los campos enviados en el body)
  if (/^\/api\/referidos\/\d+$/.test(urlPath) && req.method === 'PUT') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      const body = await bodyJSON(req);
      const sets = []; const params = []; let i = 1;
      [['contactado','contactado_at'],['bono','bono_at'],['primera_compra','primera_compra_at']].forEach(([flag, ts])=>{
        if (flag in body) {
          sets.push(flag+'=$'+(i++)); params.push(!!body[flag]);
          sets.push(ts+'=$'+(i++)); params.push(body[ts]||null);
        }
      });
      if (sets.length === 0) {
        res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Sin campos para actualizar'})); return;
      }
      params.push(id);
      await pool.query('UPDATE referidos SET '+sets.join(', ')+' WHERE id=$'+i, params);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // POST /api/referidos/marcar-todos → marca todos los pendientes como contactados (histórico)
  if (urlPath === '/api/referidos/marcar-todos' && req.method === 'POST') {
    try {
      const r = await pool.query(
        "UPDATE referidos SET contactado=true, contactado_at='histórico' WHERE contactado=false OR contactado IS NULL"
      );
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, actualizados: r.rowCount}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // DELETE /api/referidos/:id
  if (/^\/api\/referidos\/\d+$/.test(urlPath) && req.method === 'DELETE') {
    try {
      const id = parseInt(urlPath.split('/').pop());
      await pool.query('DELETE FROM referidos WHERE id=$1', [id]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true}));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/provincias/diagnostico-cliente' && req.method === 'GET') {
    try {
      const nombreBuscado = (urlObj.searchParams.get('nombre') || '').toUpperCase().trim();
      const desde = urlObj.searchParams.get('desde') || '01/01/2025';
      const hasta = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());
      let todos = [];
      let nextUrl = `https://api.contifico.com/sistema/api/v2/documento/?fecha_inicial=${desde}&fecha_final=${hasta}&page_size=100`;
      let paginas = 0;
      while (nextUrl && paginas < 500) {
        const resp = await fetch(nextUrl, { headers: { 'Authorization': API_KEY, 'Accept': 'application/json' } });
        if (!resp.ok) break;
        const data = await resp.json();
        todos = todos.concat(data.results || []);
        nextUrl = data.next || null;
        paginas++;
      }
      const ejemplos = [];
      const rucsVistos = new Set();
      todos.forEach(d => {
        const cliNom = ((d.cliente && (d.cliente.razon_social || d.cliente.nombre_comercial)) || '').toUpperCase().trim();
        if (!cliNom.includes(nombreBuscado)) return;
        const cliRuc = (d.cliente && (d.cliente.ruc || d.cliente.cedula)) || '';
        const cliId = d.cliente && d.cliente.id ? d.cliente.id : d.persona_id;
        const key = cliRuc + '|' + cliId;
        if (rucsVistos.has(key)) return;
        rucsVistos.add(key);
        if (ejemplos.length < 5) {
          ejemplos.push({
            documento: d.documento || d.id,
            cliente_nombre: d.cliente?.razon_social || d.cliente?.nombre_comercial,
            cliente_ruc_crudo: d.cliente?.ruc,
            cliente_cedula_cruda: d.cliente?.cedula,
            ruc_o_cedula_usado: cliRuc,
            ruc_longitud: cliRuc.length,
            ruc_tiene_espacios: cliRuc !== cliRuc.trim(),
            cliente_id: cliId,
            existe_en_override: PROVINCIAS_OVERRIDE.hasOwnProperty(cliRuc.trim()),
            resultado_resolverProvinciaCliente: resolverProvinciaCliente(cliRuc, cliId, d.cliente?.direccion || '')
          });
        }
      });
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ nombre_buscado: nombreBuscado, documentos_encontrados: rucsVistos.size, ejemplos }, null, 2));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ error: e.message }));
    }
    return;
  }

  // DIAGNÓSTICO: comparar el total de una marca en vivo (recalculado desde Contifico)
  // contra lo que hay actualmente en DATA_CACHE (marcas_anio), para detectar pérdida
  // de datos en la fusión incremental/anual.
  if (urlPath === '/api/diagnostico-marca-total' && req.method === 'GET') {
    try {
      const marcaBuscada = (urlObj.searchParams.get('marca') || '').toUpperCase().trim();
      const anio = parseInt(urlObj.searchParams.get('anio')) || new Date().getFullYear();
      const desde = urlObj.searchParams.get('desde') || `01/01/${anio}`;
      const hasta = urlObj.searchParams.get('hasta') || fmtDateEC(nowEC());

      // 1) Calcular EN VIVO desde Contifico (rehace generarDataJson para el rango)
      const dataEnVivo = await generarDataJson(desde, hasta);
      let totalEnVivo = 0;
      Object.values(dataEnVivo).forEach(clientes => {
        clientes.forEach(cli => {
          (cli.marcas_anio||[]).filter(x=>x.marca===marcaBuscada && x.anio===anio).forEach(x=>{ totalEnVivo += x.total; });
        });
      });

      // 2) Leer lo que HAY ACTUALMENTE en DATA_CACHE
      let totalEnCache = 0;
      let entradasConTotalCero = 0;
      let clientesConLaMarca = 0;
      Object.values(DATA_CACHE||{}).forEach(clientes => {
        (clientes||[]).forEach(cli => {
          const entradas = (cli.marcas_anio||[]).filter(x=>x.marca===marcaBuscada && x.anio===anio);
          if (entradas.length>0) clientesConLaMarca++;
          entradas.forEach(x=>{
            totalEnCache += x.total;
            if (x.total<=0) entradasConTotalCero++;
          });
        });
      });

      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({
        marca_buscada: marcaBuscada,
        anio,
        rango_consultado_en_vivo: { desde, hasta },
        total_EN_VIVO_recalculado_desde_Contifico: Math.round(totalEnVivo*100)/100,
        total_actual_en_DATA_CACHE: Math.round(totalEnCache*100)/100,
        diferencia: Math.round((totalEnVivo-totalEnCache)*100)/100,
        clientes_con_esta_marca_en_cache: clientesConLaMarca,
        entradas_con_total_cero_o_negativo_en_cache: entradasConTotalCero,
        data_cache_actualizado_en: DATA_CACHE_TS
      }, null, 2));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({error: e.message}));
    }
    return;
  }

  // DIAGNÓSTICO: probar resolverProvinciaCliente con un RUC/Cédula específico
  if (urlPath === '/api/provincias/diagnostico' && req.method === 'GET') {
    const identificador = (urlObj.searchParams.get('id')||'').trim();
    // Buscar al cliente real en DATA_CACHE por su RUC, para ver qué provincia tiene
    // GUARDADA ahí (lo que realmente usa el frontend), no solo lo que calcularía la función.
    const clientesEncontrados = [];
    Object.entries(DATA_CACHE||{}).forEach(([vendedora, clientes])=>{
      (clientes||[]).forEach(cli=>{
        if ((cli.ruc||'').trim() === identificador) {
          clientesEncontrados.push({ vendedora, nombre: cli.nombre, id: cli.id, ruc: cli.ruc, provincia_guardada_en_DATA_CACHE: cli.provincia });
        }
      });
    });
    res.writeHead(200, {'Content-Type':'application/json'});
    res.end(JSON.stringify({
      identificador_buscado: identificador,
      existe_en_override: PROVINCIAS_OVERRIDE.hasOwnProperty(identificador),
      valor_en_override: PROVINCIAS_OVERRIDE[identificador] || null,
      total_claves_en_override: Object.keys(PROVINCIAS_OVERRIDE).length,
      resultado_resolverProvinciaCliente: resolverProvinciaCliente(identificador, null, ''),
      clientes_encontrados_en_DATA_CACHE: clientesEncontrados,
      data_cache_actualizado_en: DATA_CACHE_TS,
      override_cache_ts: PROVINCIAS_OVERRIDE_TS
    }, null, 2));
    return;
  }

  // ESTADO DEL OVERRIDE DE PROVINCIAS
  if (urlPath === '/api/provincias/estado' && req.method === 'GET') {
    res.writeHead(200, {'Content-Type':'application/json'});
    res.end(JSON.stringify({
      ok: true,
      clientes_con_override: Object.keys(PROVINCIAS_OVERRIDE).length,
      actualizado_en: PROVINCIAS_OVERRIDE_TS
    }));
    return;
  }

  // SKU POR MARCA: GET para consultar, POST para guardar
  if (urlPath === '/api/sku-por-marca' && req.method === 'GET') {
    res.writeHead(200, {'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok: true, datos: SKU_POR_MARCA, actualizado_en: SKU_POR_MARCA_TS }));
    return;
  }
  if (urlPath === '/api/sku-por-marca' && req.method === 'POST') {
    try {
      const body = await bodyJSON(req);
      const nuevo = {};
      ['BIOSKIN','ERAYBA','ZIAJA','ZIAJA PRO'].forEach(m => { nuevo[m] = parseInt(body[m]) || 0; });
      await guardarSkuPorMarcaEnDB(nuevo);
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true, datos: SKU_POR_MARCA }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: false, error: e.message }));
    }
    return;
  }

  // METAS DE MERCATELY: GET para consultar, POST para guardar (objeto completo {asesora: meta})
  // ─── MERCATELY · FASE 0: reconocer la API (solo lectura) ───────────────────────
  // GET /api/mercately/diagnostico → qué devuelve Mercately de verdad: cuántas clientas
  // hay, cuántas páginas, qué campos trae cada clienta (etiquetas, agente, ciudad…) y la
  // lista de agentes. NO escribe nada. Sirve para construir la sincronización sobre la
  // forma real de los datos y no sobre lo que dice (o no dice) la documentación.
  // La key va en Railway como MERCATELY_API_KEY: nunca en el código ni en el chat.
  if (urlPath === '/api/mercately/diagnostico' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const KEY = String(process.env.MERCATELY_API_KEY || '').trim();
      if (!KEY) throw new Error('Falta la variable MERCATELY_API_KEY en Railway (servicio del dashboard).');
      const BASE = 'https://app.mercately.com/retailers/api/v1';
      const pedir = async (ruta) => {
        const r = await fetch(BASE + ruta, { headers: { 'api-key': KEY, 'Accept': 'application/json' } });
        const txt = await r.text();
        let json = null; try { json = JSON.parse(txt); } catch(e) {}
        return { http: r.status, json, texto: json ? null : txt.substring(0, 300) };
      };
      const cli = await pedir('/customers?page=1');
      const lista = (cli.json && (cli.json.customers || cli.json.data || (Array.isArray(cli.json) ? cli.json : null))) || [];
      // Todos los nombres de campo que aparecen, y para cada uno un ejemplo de valor
      const campos = {};
      lista.forEach(c => Object.entries(c || {}).forEach(([k, v]) => {
        if (!(k in campos) || (campos[k] === null && v !== null)) campos[k] = v;
      }));
      const ag = await pedir('/agents');
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({
        ok: cli.http === 200,
        nota: 'Solo lectura: no se escribió nada en Mercately.',
        clientes: {
          http: cli.http, total: cli.json && cli.json.results, paginas: cli.json && cli.json.total_pages,
          en_esta_pagina: lista.length,
          campos_y_ejemplo: campos,
          dos_ejemplos: lista.slice(0, 2),
          error: cli.texto
        },
        agentes: { http: ag.http, datos: ag.json || ag.texto }
      }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── MERCATELY · FASES 1 y 2: sincronizar y consultar ──────────────────────────
  async function mcyMapaAgentes(){
    try { return JSON.parse(await getConfigApp('mercately_agentes', '{}')) || {}; } catch(e) { return {}; }
  }
  // Quién ve todo (admin, jefa, administrativo o permiso "ver todas las clientes") y,
  // si no, cuál es su nombre para filtrar solo sus clientas.
  // Mercately: los admin (Fernando, Nelly) y quien tenga el permiso "Mercately: todas"
  // ven todas las clientas; el resto, solo las suyas.
  // Planificación (opts.plan): además las jefas, que planifican por sus asesoras.
  async function mcyAlcance(req, opts){
    const s = req.sesion || {};
    const mods = await modulosDe(s.id);
    if (s.rol === 'admin' || mods.includes('mercately_todas')) return { todo:true };
    if (opts && opts.plan && (s.rol === 'jefa_ventas' || mods.includes('ver_clientes_todas'))) return { todo:true };
    return { todo:false, nombre: s.nombre || '' };
  }
  // Base de consulta: cada clienta de Mercately con su asesora resuelta.
  //   1) Si su teléfono está en una ficha de Contifico con categoría de asesora → esa
  //      (es la asignación actualizada).
  //   2) Si no, el agente asignado en Mercately, si está enlazado a una asesora.
  //   3) Si no, "Sin asesora".
  async function mcyBaseSQL(){
    const mapaCat = await mapaCategoriasKey();              // { "ASEDANIELAV": "Daniela Villegas" }
    const mapaAg  = await mcyMapaAgentes();                 // { "40235": "Daniela Villegas" }
    const sql = `WITH base AS (
      SELECT mc.id, mc.nombre, mc.telefono, mc.tel_norm, mc.email, mc.id_number, mc.estado, mc.direccion,
        mc.etiquetas, mc.agent_id, mc.creado_mcy, mc.ultima_interaccion, mc.sincronizado_at,
        mc.ciudad AS ciudad_mcy, et.ciudad AS ciudad, et.sector AS sector,
        COALESCE(et.provincia, mc.provincia) AS provincia,
        CASE WHEN et.provincia IS NOT NULL THEN 'app' ELSE mc.prov_fuente END AS prov_fuente,
        ct.categoria AS cat_ctf, ct.nombre AS nombre_ctf,
        COALESCE($1::jsonb ->> cat_key(ct.categoria), $2::jsonb ->> mc.agent_id, 'Sin asesora') AS asesora,
        CASE WHEN $1::jsonb ->> cat_key(ct.categoria) IS NOT NULL THEN 'contifico'
             WHEN $2::jsonb ->> mc.agent_id IS NOT NULL THEN 'mercately' END AS fuente_asesora,
        (ct.id IS NOT NULL) AS en_contifico, ct.id AS ctf_id
      FROM mercately_clientes mc
      LEFT JOIN mcy_etiquetas et ON et.cliente_id = mc.id
      LEFT JOIN LATERAL (
        SELECT p.id, p.categoria, p.nombre FROM contifico_tel t JOIN contifico_personas p ON p.id = t.persona_id
         WHERE mc.tel_norm <> '' AND t.tel_norm = mc.tel_norm
         ORDER BY (p.categoria IS NULL), p.sincronizado_at DESC LIMIT 1) ct ON true
      WHERE mc.agent_id IS NOT NULL AND TRIM(mc.agent_id) <> '')`;
    return { sql, params: [JSON.stringify(mapaCat), JSON.stringify(mapaAg)] };
  }
  // Filtro de "solo las mías" para una asesora, comparando sin tildes ni mayúsculas
  const mcyFiltroAsesora = (alc, params, cond) => {
    if (alc.todo) return;
    params.push(alc.nombre);
    cond.push(`UPPER(unaccent_simple(asesora)) = UPPER(unaccent_simple($${params.length}))`);
  };

  if (urlPath === '/api/mercately/estado' && req.method === 'GET') {
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok:true, sync: MCY_SYNC, ultima: await getConfigApp('mercately_ultima_sync', null),
      total: (await pool.query('SELECT COUNT(*)::int n FROM mercately_clientes')).rows[0].n }));
    return;
  }
  if (urlPath === '/api/mercately/sync' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    sincronizarMercately().catch(e => console.error(e));
    res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    return;
  }

  // Agentes de Mercately ↔ asesoras de la app
  if (urlPath === '/api/mercately/agentes' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      let lista = []; try { lista = JSON.parse(await getConfigApp('mercately_agentes_lista', '[]')) || []; } catch(e) {}
      const mapa = await mcyMapaAgentes();
      const rU = await pool.query(`SELECT nombre FROM usuarios WHERE activo=true AND rol IN ('asesora','jefa_ventas','admin','administrativo') ORDER BY nombre`);
      const usuarias = rU.rows.map(r => r.nombre);
      const nz = x => String(x||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase();
      const GENERICAS = /^(ASESORA|CAPACITADORA|SERVICIO|AL|CLIENTE|PROF|ASE)$/;
      const cuenta = {};
      (await pool.query('SELECT agent_id, COUNT(*)::int n FROM mercately_clientes GROUP BY 1')).rows
        .forEach(r => { cuenta[r.agent_id || ''] = r.n; });
      const agentes = lista.map(a => {
        // Sugerencia: la usuaria cuyo nombre contiene las palabras propias del agente
        // ("Asesora Karen" → "Karen Mora"). Si no hay una sola que calce, no se sugiere.
        const pal = nz(a.nombre).split(/[^A-Z]+/).filter(w => w.length > 2 && !GENERICAS.test(w));
        const cand = pal.length ? usuarias.filter(u => pal.every(w => nz(u).split(/\s+/).includes(w))) : [];
        return { ...a, asignada: mapa[a.id] || '', sugerida: cand.length === 1 ? cand[0] : '', clientas: cuenta[a.id] || 0 };
      });
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, agentes, usuarias, sin_agente: cuenta[''] || 0 }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/mercately/agentes' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      const mapa = await mcyMapaAgentes();
      Object.entries(b.mapa || {}).forEach(([id, n]) => { if (n) mapa[String(id)] = String(n); else delete mapa[String(id)]; });
      await setConfigApp('mercately_agentes', JSON.stringify(mapa));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, mapa }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Resumen provincia × asesora
  if (urlPath === '/api/mercately/resumen' && req.method === 'GET') {
    try {
      const alc = await mcyAlcance(req);
      const b = await mcyBaseSQL();
      const cond = [], par = b.params.slice();
      mcyFiltroAsesora(alc, par, cond);
      const r = await pool.query(`${b.sql}
        SELECT COALESCE(provincia,'SIN PROVINCIA') AS provincia, asesora, fuente_asesora AS fuente, en_contifico,
               (ciudad IS NOT NULL) AS con_ciudad, (COALESCE(sector,'') <> '') AS con_sector, COUNT(*)::int AS n
          FROM base ${cond.length ? 'WHERE ' + cond.join(' AND ') : ''} GROUP BY 1,2,3,4,5,6`, par);
      const SIN = 'Sin asesora';
      const matriz = {}, porAsesora = {}, porProvincia = {}, fuentes = { contifico:0, mercately:0, ninguna:0 };
      let enContifico = 0, conCiudad = 0, conSector = 0;
      r.rows.forEach(x => {
        if (x.con_ciudad) conCiudad += x.n;
        if (x.con_sector) conSector += x.n;
        matriz[x.provincia + '|' + x.asesora] = (matriz[x.provincia + '|' + x.asesora] || 0) + x.n;
        porAsesora[x.asesora] = (porAsesora[x.asesora] || 0) + x.n;
        porProvincia[x.provincia] = (porProvincia[x.provincia] || 0) + x.n;
        fuentes[x.fuente || 'ninguna'] += x.n;
        if (x.en_contifico) enContifico += x.n;
      });
      // Clientas de CONTIFICO (ya compraron al menos una vez), por provincia y asesora.
      // Asesora = su categoría. Provincia: Excel de provincias (por RUC) > dirección de la
      // ficha > provincia de su ficha de Mercately (match por teléfono) > sin provincia.
      const mapaCatR = await mapaCategoriasKey();
      const nzR = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().trim();
      const rc = await pool.query(`SELECT p.id, p.ident, p.categoria, p.direccion,
          (SELECT COALESCE(et.provincia, mc.provincia) FROM contifico_tel t JOIN mercately_clientes mc ON mc.tel_norm = t.tel_norm
             LEFT JOIN mcy_etiquetas et ON et.cliente_id = mc.id
            WHERE t.persona_id = p.id AND COALESCE(et.provincia, mc.provincia) IS NOT NULL LIMIT 1) AS prov_mcy
        FROM contifico_personas p`);
      const matrizCtf = {}, porAsesoraCtf = {}, porProvinciaCtf = {};
      rc.rows.forEach(x => {
        const ase = mapaCatR[catKey(x.categoria)] || SIN;
        if (!alc.todo && nzR(ase) !== nzR(alc.nombre)) return;
        const pv = resolverProvinciaCliente(x.ident, x.id, x.direccion) || x.prov_mcy || 'SIN PROVINCIA';
        matrizCtf[pv + '|' + ase] = (matrizCtf[pv + '|' + ase] || 0) + 1;
        porAsesoraCtf[ase] = (porAsesoraCtf[ase] || 0) + 1;
        porProvinciaCtf[pv] = (porProvinciaCtf[pv] || 0) + 1;
      });
      const totA = a => (porAsesora[a]||0) + (porAsesoraCtf[a]||0), totP = p => (porProvincia[p]||0) + (porProvinciaCtf[p]||0);
      const asesoras = [...new Set([...Object.keys(porAsesora), ...Object.keys(porAsesoraCtf)])].sort((a,b) => (a===SIN) - (b===SIN) || totA(b) - totA(a));
      const provincias = [...new Set([...Object.keys(porProvincia), ...Object.keys(porProvinciaCtf)])].sort((a,b) => (a==='SIN PROVINCIA') - (b==='SIN PROVINCIA') || totP(b) - totP(a));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, todo: alc.todo, asesoras, provincias, matriz, porAsesora, porProvincia,
        total: Object.values(porAsesora).reduce((a,b)=>a+b,0), fuentes, en_contifico: enContifico,
        etiquetadas: { ciudad: conCiudad, sector: conSector },
        ctfMatriz: { matriz: matrizCtf, porAsesora: porAsesoraCtf, porProvincia: porProvinciaCtf, total: rc.rows.length ? Object.values(porAsesoraCtf).reduce((a,b)=>a+b,0) : 0 },
        ultima: await getConfigApp('mercately_ultima_sync', null), sync: MCY_SYNC,
        ctf: { ultima: await getConfigApp('contifico_personas_ultima_sync', null), sync: CTF_PERS_SYNC } }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Lista de clientas con filtros, de 100 en 100
  // ─── CATÁLOGO DE LUGARES (Provincia → Ciudad → Sector) ───────────────────────
  // Todos lo leen; cualquiera con sesión agrega (las asesoras crean el sector que les
  // falte al etiquetar); solo admin corrige o borra.
  const geoLimpio = v => String(v || '').replace(/\s+/g, ' ').trim().substring(0, 160);
  const geoProv = v => { const nz = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().trim();
    return PROVINCIAS_NOMBRE.find(p => nz(p) === nz(v)) || null; };
  // Si ya existe con otras tildes/mayúsculas, se usa la existente (sin duplicar)
  async function geoExistente(provincia, ciudad, sector){
    const r = await pool.query(`SELECT provincia, ciudad, sector FROM geo_lugares
      WHERE provincia = $1 AND UPPER(unaccent_simple(ciudad)) = UPPER(unaccent_simple($2))
        AND UPPER(unaccent_simple(sector)) = UPPER(unaccent_simple($3)) LIMIT 1`, [provincia, ciudad, sector]);
    return r.rows[0] || null;
  }
  if (urlPath === '/api/geo' && req.method === 'GET') {
    try {
      const r = await pool.query(`SELECT provincia, ciudad, sector, zona, zona_auto FROM geo_lugares ORDER BY provincia, ciudad, sector`);
      const n = await pool.query(`SELECT provincia, ciudad, COALESCE(sector,'') AS sector, COUNT(*)::int n FROM mcy_etiquetas WHERE ciudad IS NOT NULL GROUP BY 1,2,3`);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, lugares: r.rows, uso: n.rows, provincias: PROVINCIAS_NOMBRE }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/geo' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const provincia = geoProv(b.provincia), ciudad = geoLimpio(b.ciudad), sector = geoLimpio(b.sector);
      if (!provincia || !ciudad) throw new Error('Falta la provincia o la ciudad');
      const quien = (req.sesion && req.sesion.nombre) || '';
      // La ciudad tiene que existir (si no, se crea) antes que su sector
      let c = await geoExistente(provincia, ciudad, '');
      if (!c) { await pool.query(`INSERT INTO geo_lugares (provincia, ciudad, sector, creado_por) VALUES ($1,$2,'',$3) ON CONFLICT DO NOTHING`, [provincia, ciudad, quien]); c = { provincia, ciudad, sector:'' }; }
      let out = c;
      if (sector) {
        out = await geoExistente(provincia, c.ciudad, sector);
        if (!out) { await pool.query(`INSERT INTO geo_lugares (provincia, ciudad, sector, creado_por) VALUES ($1,$2,$3,$4) ON CONFLICT DO NOTHING`, [provincia, c.ciudad, sector, quien]); out = { provincia, ciudad: c.ciudad, sector }; }
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, lugar: out }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Corregir el nombre (renombra también en las clientas etiquetadas)
  if (urlPath === '/api/geo' && req.method === 'PUT') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      const provincia = geoProv(b.provincia), ciudad = geoLimpio(b.ciudad), sector = geoLimpio(b.sector), nuevo = geoLimpio(b.nuevo);
      if (!provincia || !ciudad || !nuevo) throw new Error('Datos incompletos');
      if (sector) {
        await pool.query(`UPDATE geo_lugares SET sector=$4 WHERE provincia=$1 AND ciudad=$2 AND sector=$3`, [provincia, ciudad, sector, nuevo]);
        await pool.query(`UPDATE mcy_etiquetas SET sector=$4 WHERE provincia=$1 AND ciudad=$2 AND sector=$3`, [provincia, ciudad, sector, nuevo]);
      } else {
        await pool.query(`UPDATE geo_lugares SET ciudad=$3 WHERE provincia=$1 AND ciudad=$2`, [provincia, ciudad, nuevo]);
        await pool.query(`UPDATE mcy_etiquetas SET ciudad=$3 WHERE provincia=$1 AND ciudad=$2`, [provincia, ciudad, nuevo]);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error: /unique|duplic/i.test(e.message) ? 'Ya existe uno con ese nombre' : e.message})); }
    return;
  }
  // Borrar un sector (o una ciudad con todos sus sectores). Las clientas que lo tenían
  // quedan sin ese dato.
  if (urlPath === '/api/geo' && req.method === 'DELETE') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      const provincia = geoProv(b.provincia), ciudad = geoLimpio(b.ciudad), sector = geoLimpio(b.sector);
      if (!provincia || !ciudad) throw new Error('Datos incompletos');
      let afectadas;
      if (sector) {
        await pool.query(`DELETE FROM geo_lugares WHERE provincia=$1 AND ciudad=$2 AND sector=$3`, [provincia, ciudad, sector]);
        afectadas = await pool.query(`UPDATE mcy_etiquetas SET sector=NULL WHERE provincia=$1 AND ciudad=$2 AND sector=$3`, [provincia, ciudad, sector]);
      } else {
        await pool.query(`DELETE FROM geo_lugares WHERE provincia=$1 AND ciudad=$2`, [provincia, ciudad]);
        afectadas = await pool.query(`DELETE FROM mcy_etiquetas WHERE provincia=$1 AND ciudad=$2`, [provincia, ciudad]);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clientas: afectadas.rowCount || 0 }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── PINES DE GOOGLE MAPS (listas exportadas con Takeout) ────────────────────
  // 1) Se suben los CSV de "Guardado". 2) Se ubica cada pin (los "Pin colocado" ya traen
  // lat/lng; los negocios se le preguntan a Google con GOOGLE_MAPS_API_KEY). 3) Se empareja
  // cada pin con una clienta de la Base de Datos por nombre (título del pin y nota).
  // Nada de esto cambia a las clientas: queda en mapa_pines para revisar y confirmar.
  const _nzP = x => String(x||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase();
  function provinciaDeLista(nombre){
    const t = _nzP(nombre).replace(/\.csv$/,'').replace(/^prof(\(\d+\))?\.?\s*/,'').replace(/^erayba\.?\s*/,'').replace(/stodomingo/,'santo domingo').trim();
    return PROVINCIAS_NOMBRE.find(p => _nzP(p) === t || t.includes(_nzP(p))) || null;
  }
  function parsearCsvPines(texto){
    const i = texto.indexOf('Título,Nota,URL'); if (i < 0) return [];
    const src = texto.substring(i); const filas = []; let fila = [], campo = '', q = false;
    for (let k = 0; k < src.length; k++) {
      const c = src[k];
      if (q) { if (c === '"') { if (src[k+1] === '"') { campo += '"'; k++; } else q = false; } else campo += c; }
      else if (c === '"') q = true;
      else if (c === ',') { fila.push(campo); campo = ''; }
      else if (c === '\n' || c === '\r') { if (c === '\r' && src[k+1] === '\n') k++; fila.push(campo); filas.push(fila); fila = []; campo = ''; }
      else campo += c;
    }
    if (campo || fila.length) { fila.push(campo); filas.push(fila); }
    return filas.slice(1).map(f => ({ titulo: (f[0]||'').trim(), nota: (f[1]||'').trim(), url: (f[2]||'').trim() })).filter(f => f.titulo || f.url);
  }
  function coordsDeUrl(url){ const m = String(url||'').match(/\/search\/(-?\d+\.\d+),\s*(-?\d+\.\d+)/); return m ? { lat: parseFloat(m[1]), lng: parseFloat(m[2]) } : null; }
  function cidDeUrl(url){ const m = String(url||'').match(/!1s0x[0-9a-f]+:0x([0-9a-f]+)/i); try { return m ? BigInt('0x' + m[1]).toString() : null; } catch(e) { return null; } }

  if (urlPath === '/api/pines/subir' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      const out = [];
      for (const a of (b.archivos || [])) {
        const nombre = String(a.nombre || '').replace(/\.csv$/i, '').trim();
        const n = _nzP(nombre);
        if (!/^prof|^erayba/.test(n)) { out.push({ lista: nombre, omitida: true }); continue; }
        const provincia = provinciaDeLista(nombre);
        const marca = /^erayba/.test(n) ? 'ERAYBA' : null;
        const pines = parsearCsvPines(String(a.texto || ''));
        let nuevos = 0;
        for (const p of pines) {
          const c = coordsDeUrl(p.url);
          const clave = (_nzP(nombre).replace(/prof\(\d+\)/, 'prof') + '|' + (p.url || p.titulo)).substring(0, 400);
          const r = await pool.query(`INSERT INTO mapa_pines (lista, provincia, marca, titulo, nota, url, clave, lat, lng, geo_estado)
            VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10)
            ON CONFLICT (clave) DO UPDATE SET titulo=$4, nota=$5, actualizado_at=NOW() RETURNING (xmax = 0) AS nuevo`,
            [nombre.substring(0,120), provincia, marca, p.titulo.substring(0,300), p.nota.substring(0,2000), p.url, clave,
             c ? c.lat : null, c ? c.lng : null, c ? 'csv' : 'pendiente']);
          if (r.rows[0] && r.rows[0].nuevo) nuevos++;
        }
        out.push({ lista: nombre, provincia, marca, pines: pines.length, nuevos });
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, listas: out }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Ubicar en el mapa con Google (trabajo de fondo)
  if (urlPath === '/api/pines/ubicar' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    const KEY = String(process.env.GOOGLE_MAPS_API_KEY || '').trim();
    if (!KEY) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Falta GOOGLE_MAPS_API_KEY en Railway'})); return; }
    if (PINES_JOB.enCurso) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:true, ya:true})); return; }
    (async () => {
      const r = await pool.query(`SELECT id, titulo, url, provincia FROM mapa_pines WHERE lat IS NULL AND COALESCE(geo_estado,'') IN ('pendiente','fallo','') ORDER BY id`);
      PINES_JOB = { enCurso:true, total:r.rows.length, hechos:0, ok:0, fallos:0, error:null, inicio:new Date().toISOString() };
      for (const p of r.rows) {
        try {
          let loc = null, nom = null, dir = null, via = null;
          const cid = cidDeUrl(p.url);
          if (cid) {
            const g = await fetch(`https://maps.googleapis.com/maps/api/place/details/json?cid=${cid}&fields=geometry,name,formatted_address&language=es&key=${encodeURIComponent(KEY)}`);
            const j = await g.json().catch(() => ({}));
            if (j.status === 'OK' && j.result && j.result.geometry) { loc = j.result.geometry.location; nom = j.result.name; dir = j.result.formatted_address; via = 'cid'; }
            else if (j.status === 'REQUEST_DENIED') throw new Error('Google rechazó la clave: ' + (j.error_message || 'REQUEST_DENIED'));
          }
          if (!loc && p.titulo) {
            const g = await fetch('https://places.googleapis.com/v1/places:searchText', { method:'POST',
              headers: { 'Content-Type':'application/json', 'X-Goog-Api-Key': KEY, 'X-Goog-FieldMask': 'places.displayName,places.formattedAddress,places.location' },
              body: JSON.stringify({ textQuery: p.titulo + ', ' + (p.provincia || '') + ', Ecuador', languageCode:'es', regionCode:'EC', maxResultCount: 1 }) });
            const j = await g.json().catch(() => ({}));
            const x = (j.places || [])[0];
            if (x && x.location) { loc = { lat: x.location.latitude, lng: x.location.longitude }; nom = x.displayName && x.displayName.text; dir = x.formattedAddress; via = 'texto'; }
            else if (j.error && j.error.status === 'PERMISSION_DENIED') throw new Error('Google rechazó la clave: ' + (j.error.message || ''));
          }
          if (loc) { await pool.query(`UPDATE mapa_pines SET lat=$2, lng=$3, geo_estado=$4, geo_nombre=$5, geo_direccion=$6, actualizado_at=NOW() WHERE id=$1`,
                     [p.id, loc.lat, loc.lng, via, (nom||'').substring(0,300), (dir||'').substring(0,400)]); PINES_JOB.ok++; }
          else { await pool.query(`UPDATE mapa_pines SET geo_estado='fallo' WHERE id=$1`, [p.id]); PINES_JOB.fallos++; }
        } catch(e) {
          if (/rechazó la clave/.test(e.message)) { PINES_JOB.error = e.message; break; }
          PINES_JOB.fallos++;
        }
        PINES_JOB.hechos++;
        await new Promise(x => setTimeout(x, 120));
      }
      PINES_JOB.enCurso = false; PINES_JOB.fin = new Date().toISOString();
    })().catch(e => { PINES_JOB.enCurso = false; PINES_JOB.error = e.message; });
    res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    return;
  }

  // Emparejar pines con clientas por nombre (título del pin y primera línea de la nota)
  const _STOP = new Set(['de','del','la','las','el','los','y','e','en','the','and','spa','centro','estetica','estetico','esthetic','esthetics','beauty','belleza','studio','estudio','salon','sala','peluqueria','nails','unas','center','centre','skin','care','facial','integral','clinica','consultorio','dr','dra','cosmetologia','cosmiatria','cosmetics','makeup','make','up','instituto','profesional','prof','s','a','cia','ltda','sa','ec','by','bar','house','casa','de','medical','medico','estudio','glow','body','studios']);
  const _toks = t => [...new Set(_nzP(t).replace(/[^a-z0-9ñ ]+/g,' ').split(/\s+/).filter(w => w.length >= 3 && !_STOP.has(w)))];
  const _dice = (a, b) => { if (!a.length || !b.length) return 0; const B = new Set(b); const n = a.filter(x => B.has(x)).length; return 2 * n / (a.length + b.length); };
  async function emparejarPines(){
    const b = await mcyBaseSQL();
    const cands = [];
    (await pool.query(`${b.sql} SELECT id, nombre, nombre_ctf, asesora, provincia, tel_norm FROM base`, b.params)).rows
      .forEach(x => cands.push({ id: x.id, nombre: x.nombre, asesora: x.asesora, provincia: x.provincia, tel: x.tel_norm, toks: [...new Set(_toks(x.nombre).concat(_toks(x.nombre_ctf)))] }));
    const mapa = await mapaCategoriasKey();
    (await pool.query(`SELECT p.id, p.nombre, p.categoria FROM contifico_personas p
        WHERE NOT EXISTS (SELECT 1 FROM contifico_tel t JOIN mercately_clientes mc ON mc.tel_norm = t.tel_norm WHERE t.persona_id = p.id)`)).rows
      .forEach(x => cands.push({ id: 'ctf:' + x.id, nombre: x.nombre, asesora: mapa[catKey(x.categoria)] || 'Sin asesora', provincia: null, toks: _toks(x.nombre) }));
    const indice = new Map();
    cands.forEach((c, k) => c.toks.forEach(t => { if (!indice.has(t)) indice.set(t, []); indice.get(t).push(k); }));
    const porTel = new Map(); cands.forEach(c => { if (c.tel) porTel.set(c.tel, c); });
    const pines = (await pool.query(`SELECT id, titulo, nota, provincia FROM mapa_pines WHERE COALESCE(match_tipo,'') NOT IN ('manual','telefono') AND COALESCE(geo_estado,'') <> 'app'`)).rows;
    let seg = 0, dud = 0, nin = 0;
    for (const p of pines) {
      const lineas = String(p.nota || '').split(/\n/).map(x => x.trim()).filter(Boolean);
      const textos = [p.titulo, lineas[0] || '', lineas.join(' ')].filter(t => t && !/^-?\d|pin colocado|^marcador$/i.test(t));
      let mejor = [], porTelefono = null;
      const tel = (String(p.nota||'').match(/\b0?9\d{8}\b/) || [])[0];
      if (tel) porTelefono = porTel.get(telNorm(tel)) || null;
      const vistos = new Map();
      textos.forEach(t => {
        const tk = _toks(t); if (!tk.length) return;
        const ids = new Set(); tk.forEach(w => (indice.get(w) || []).slice(0, 400).forEach(k => ids.add(k)));
        ids.forEach(k => {
          const c = cands[k]; let s = _dice(tk, c.toks);
          // Una sola palabra en común solo cuenta como segura si es rara (≤2 clientas la tienen)
          const comunes = tk.filter(w => c.toks.includes(w));
          const fuerte = comunes.length >= 2 || (comunes.length === 1 && (indice.get(comunes[0]) || []).length <= 2 && comunes[0].length >= 5);
          if (p.provincia && c.provincia === p.provincia) s += 0.05;
          const prev = vistos.get(k);
          if (!prev || prev.s < s) vistos.set(k, { s, fuerte });
        });
      });
      mejor = [...vistos.entries()].sort((a,b2) => b2[1].s - a[1].s).slice(0, 3).map(([k, v]) => ({ id: cands[k].id, nombre: cands[k].nombre, asesora: cands[k].asesora, score: Math.round(Math.min(1, v.s) * 100) / 100, fuerte: v.fuerte }));
      let tipo = 'ninguno', elegido = null, score = mejor[0] ? mejor[0].score : 0;
      if (porTelefono) { tipo = 'seguro'; elegido = { id: porTelefono.id, nombre: porTelefono.nombre }; score = 1; }
      else if (mejor[0] && mejor[0].score >= 0.8 && mejor[0].fuerte && (!mejor[1] || mejor[1].score <= mejor[0].score - 0.15)) { tipo = 'seguro'; elegido = mejor[0]; }
      else if (mejor[0] && mejor[0].score >= 0.5) { tipo = 'dudoso'; }
      if (tipo === 'seguro') seg++; else if (tipo === 'dudoso') dud++; else nin++;
      await pool.query(`UPDATE mapa_pines SET match_tipo=$2, match_score=$3, cliente_id=$4, cliente_nombre=$5, candidatos=$6 WHERE id=$1`,
        [p.id, tipo, score, elegido ? elegido.id : null, elegido ? String(elegido.nombre).substring(0,300) : null, JSON.stringify(mejor)]);
    }
    return { pines: pines.length, seguros: seg, dudosos: dud, ninguno: nin };
  }
  if (urlPath === '/api/pines/emparejar' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try { const d = await emparejarPines(); res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, ...d })); }
    catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/pines/estado' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const r = await pool.query(`SELECT lista, provincia, marca, COUNT(*)::int total,
          COUNT(*) FILTER (WHERE lat IS NOT NULL)::int ubicados, COUNT(*) FILTER (WHERE geo_estado='fallo')::int sin_ubicar,
          COUNT(*) FILTER (WHERE match_tipo IN ('seguro','manual','telefono') AND cliente_id IS NOT NULL)::int emparejados,
          COUNT(*) FILTER (WHERE match_tipo='dudoso')::int dudosos, COUNT(*) FILTER (WHERE match_tipo='ninguno' OR (match_tipo='manual' AND cliente_id IS NULL))::int sin_clienta
        FROM mapa_pines GROUP BY 1,2,3 ORDER BY 4 DESC`);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, listas: r.rows, job: PINES_JOB, hay_clave: !!String(process.env.GOOGLE_MAPS_API_KEY||'').trim() }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/pines/lista' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const q = urlObj.searchParams; const par = []; const cond = [];
      const f = q.get('filtro') || 'dudoso';
      if (f === 'dudoso') cond.push(`match_tipo='dudoso'`);
      else if (f === 'ninguno') cond.push(`(match_tipo='ninguno' OR (match_tipo='manual' AND cliente_id IS NULL))`);
      else if (f === 'emparejados') cond.push(`match_tipo IN ('seguro','manual','telefono') AND cliente_id IS NOT NULL`);
      else if (f === 'sin_ubicar') cond.push(`lat IS NULL`);
      if (q.get('lista')) { par.push(q.get('lista')); cond.push(`lista = $${par.length}`); }
      const r = await pool.query(`SELECT id, lista, provincia, titulo, nota, url, lat, lng, geo_estado, geo_direccion, cliente_id, cliente_nombre, match_tipo, match_score, candidatos
        FROM mapa_pines ${cond.length ? 'WHERE ' + cond.join(' AND ') : ''} ORDER BY lista, titulo LIMIT 300`, par);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, pines: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Confirmar (o descartar) a mano la clienta de un pin
  if (urlPath === '/api/pines/confirmar' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      await pool.query(`UPDATE mapa_pines SET match_tipo='manual', cliente_id=$2, cliente_nombre=$3, actualizado_at=NOW() WHERE id=$1`,
        [parseInt(b.id), b.cliente_id || null, b.cliente_id ? String(b.cliente_nombre||'').substring(0,300) : null]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Buscar una clienta por nombre para emparejar a mano
  if (urlPath === '/api/pines/buscar-clienta' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const q = String(urlObj.searchParams.get('q') || '').trim();
      const toks = q.split(/\s+/).filter(t => t.length >= 2).slice(0, 4);
      if (!toks.length) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clientes:[] })); return; }
      const b = await mcyBaseSQL();
      const cond = toks.map((t, k) => `UPPER(unaccent_simple(nombre)) LIKE '%' || UPPER(unaccent_simple($${k + 3})) || '%'`).join(' AND ');
      const r = await pool.query(`${b.sql} SELECT id, nombre, asesora FROM base WHERE ${cond} ORDER BY nombre LIMIT 20`, b.params.concat(toks));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clientes: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Mapa (Visitas → Mapas): pines ubicados de una provincia con su clienta, el sector de
  // la clienta (etiqueta de la Base de Datos) y la asesora a la que está asignado ese
  // sector (Ciudades y sectores).
  if (urlPath === '/api/mapa/pines' && req.method === 'GET') {
    try {
      const provincia = geoProv(urlObj.searchParams.get('provincia') || 'PICHINCHA');
      if (!provincia) throw new Error('Provincia no válida');
      const b = await mcyBaseSQL();
      // Cada asesora ve sus clientas y los puntos que ella mapeó; admin / "Base de Datos todas", todo
      const alc = await mcyAlcance(req);
      const par = b.params.concat([provincia]);
      let extra = '';
      if (!alc.todo) { par.push(alc.nombre); extra = ` AND (UPPER(unaccent_simple(base.asesora)) = UPPER(unaccent_simple($4)) OR UPPER(unaccent_simple(p.creado_por)) = UPPER(unaccent_simple($4)))`; }
      const r = await pool.query(`${b.sql}
        SELECT p.id, p.titulo, p.nota, p.lat, p.lng, p.marca, p.lista, p.cliente_id, p.cliente_nombre, p.match_tipo, p.creado_por, p.geo_estado,
               COALESCE(base.asesora, CASE WHEN p.cliente_id IS NULL THEN p.creado_por END) AS asesora_clienta, base.ciudad AS ciudad, base.sector AS sector, base.ctf_id
          FROM mapa_pines p LEFT JOIN base ON base.id = p.cliente_id
         WHERE p.provincia = $3 AND p.lat IS NOT NULL${extra}`, par);
      const lug = await pool.query(`SELECT asesora, ciudad, sector FROM asesor_lugares WHERE provincia = $1`, [provincia]);
      const porSector = {};
      lug.rows.forEach(l => { if (!l.sector) return; const k = l.ciudad + '|' + l.sector; (porSector[k] = porSector[k] || []).push(l.asesora); });
      const pines = r.rows.map(x => { const { ctf_id, ...resto } = x; return { ...resto, ...(x.cliente_id ? calificacionCliente(ctf_id) : { compras_anio: null, calificacion: null }), asesora_sector: x.sector ? (porSector[x.ciudad + '|' + x.sector] || []) : [] }; });
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, provincia, pines, sectores_asignados: porSector, todo: alc.todo }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Clave de Google Maps para el navegador (restringida al sitio de la app en Google Cloud,
  // por eso se puede entregar al navegador). Si no existe, el mapa usa un fondo alterno.
  if (urlPath === '/api/mapa/config' && req.method === 'GET') {
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok:true, google_key: String(process.env.GOOGLE_MAPS_BROWSER_KEY || '').trim() || null }));
    return;
  }
  // Sectores de una provincia con su ubicación y la(s) asesora(s) asignada(s)
  if (urlPath === '/api/mapa/sectores' && req.method === 'GET') {
    try {
      const provincia = geoProv(urlObj.searchParams.get('provincia') || 'PICHINCHA');
      const r = await pool.query(`SELECT g.ciudad, g.sector, g.lat, g.lng, g.radio_m, g.geo_estado,
          COALESCE((SELECT array_agg(a.asesora ORDER BY a.asesora) FROM asesor_lugares a
                     WHERE a.provincia = g.provincia AND a.ciudad = g.ciudad AND a.sector = g.sector), '{}') AS asesoras
        FROM geo_lugares g WHERE g.provincia = $1 AND g.sector <> '' ORDER BY g.ciudad, g.sector`, [provincia]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, sectores: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  const distKm = (a, b, c, d) => { const r = Math.PI/180, x = (d-b)*r*Math.cos((a+c)/2*r), y = (c-a)*r; return Math.sqrt(x*x+y*y)*6371; };
  // Centro de referencia de cada ciudad: la mediana de sus sectores ubicados (no se deja
  // engañar por uno mal ubicado); si no tiene ninguno, la capital de la provincia.
  async function centrosCiudades(provincia){
    const r = await pool.query(`SELECT ciudad, lat, lng FROM geo_lugares WHERE provincia=$1 AND sector <> '' AND lat IS NOT NULL`, [provincia]);
    const por = {}; r.rows.forEach(x => { (por[x.ciudad] = por[x.ciudad] || []).push(x); });
    const med = a => { const s2 = a.slice().sort((p,q)=>p-q); return s2[Math.floor(s2.length/2)]; };
    const out = {}; Object.entries(por).forEach(([c, l]) => { out[c] = { lat: med(l.map(x => x.lat)), lng: med(l.map(x => x.lng)) }; });
    const cap = PROV_CAPITAL_COORD[provincia];
    const ciudades = (await pool.query(`SELECT DISTINCT ciudad FROM geo_lugares WHERE provincia=$1`, [provincia])).rows.map(x => x.ciudad);
    ciudades.forEach(c => { if (!out[c] && cap) out[c] = cap; });
    return out;
  }
  // Mover a mano el centro de un sector (tocando el mapa)
  if (urlPath === '/api/mapa/sector-punto' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      const provincia = geoProv(b.provincia), lat = parseFloat(b.lat), lng = parseFloat(b.lng);
      if (!provincia || !isFinite(lat) || !isFinite(lng)) throw new Error('Datos incompletos');
      const r = await pool.query(`UPDATE geo_lugares SET lat=$4, lng=$5, radio_m=COALESCE(radio_m, 900), geo_estado='manual' WHERE provincia=$1 AND ciudad=$2 AND sector=$3`,
        [provincia, geoLimpio(b.ciudad), geoLimpio(b.sector), lat, lng]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok: r.rowCount > 0 }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Ciudades (cantones) de una provincia con su centro y la(s) asesora(s) que las cubren
  // (gira o con sectores). Las que no tienen sectores se pintan enteras en el mapa.
  if (urlPath === '/api/mapa/ciudades' && req.method === 'GET') {
    try {
      const provincia = geoProv(urlObj.searchParams.get('provincia') || 'PICHINCHA');
      const r = await pool.query(`SELECT g.ciudad, g.lat, g.lng, g.geo_estado,
          COALESCE((SELECT array_agg(DISTINCT a.asesora) FROM asesor_lugares a WHERE a.provincia = g.provincia AND a.ciudad = g.ciudad AND a.sector = ''), '{}') AS asesoras
        FROM geo_lugares g WHERE g.provincia = $1 AND g.sector = '' ORDER BY g.ciudad`, [provincia]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, ciudades: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Ubicar con Google los sectores que aún no tienen punto (centro + radio aproximado)
  if (urlPath === '/api/mapa/ubicar-sectores' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const KEY = String(process.env.GOOGLE_MAPS_API_KEY || '').trim();
      if (!KEY) throw new Error('Falta GOOGLE_MAPS_API_KEY en Railway');
      const b = await bodyJSON(req).catch(() => ({}));
      const provincia = geoProv(b.provincia || 'PICHINCHA');
      // Sectores ubicados a más de 30 km del resto de su ciudad están mal (Google encontró un
      // barrio con el mismo nombre en otra ciudad): se borran para volver a buscarlos
      const ref = await centrosCiudades(provincia);
      const todos = (await pool.query(`SELECT id, ciudad, lat, lng FROM geo_lugares WHERE provincia=$1 AND sector <> '' AND lat IS NOT NULL`, [provincia])).rows;
      for (const g of todos) { const c = ref[g.ciudad]; if (c && distKm(g.lat, g.lng, c.lat, c.lng) > 30) await pool.query(`UPDATE geo_lugares SET lat=NULL, lng=NULL, geo_estado=NULL WHERE id=$1`, [g.id]); }
      const r = await pool.query(`SELECT id, ciudad, sector FROM geo_lugares WHERE provincia=$1 AND sector <> '' AND lat IS NULL AND COALESCE(geo_estado,'') <> 'manual'`, [provincia]);
      let ok = 0, fallos = [];
      for (const g of r.rows) {
        try {
          const resp = await fetch('https://places.googleapis.com/v1/places:searchText', { method:'POST',
            headers: { 'Content-Type':'application/json', 'X-Goog-Api-Key': KEY, 'X-Goog-FieldMask': 'places.location,places.viewport,places.displayName' },
            body: JSON.stringify(Object.assign({ textQuery: String(g.sector).split(':')[0] + ', ' + g.ciudad + ', Ecuador', languageCode:'es', regionCode:'EC', maxResultCount: 1 },
              // Solo se aceptan resultados dentro de unos 25 km del centro de su ciudad
              ref[g.ciudad] ? { locationRestriction: { rectangle: { low: { latitude: ref[g.ciudad].lat - 0.23, longitude: ref[g.ciudad].lng - 0.23 }, high: { latitude: ref[g.ciudad].lat + 0.23, longitude: ref[g.ciudad].lng + 0.23 } } } } : {})) });
          const j = await resp.json().catch(() => ({}));
          if (j.error) throw new Error(j.error.message || 'Google no respondió');
          const x = (j.places || [])[0];
          if (!x || !x.location) { fallos.push(g.sector); await pool.query(`UPDATE geo_lugares SET geo_estado='fallo' WHERE id=$1`, [g.id]); continue; }
          let radio = 900;
          if (x.viewport && x.viewport.low && x.viewport.high) {
            const dLat = (x.viewport.high.latitude - x.viewport.low.latitude) * 111000;
            const dLng = (x.viewport.high.longitude - x.viewport.low.longitude) * 111000;
            radio = Math.round(Math.min(2500, Math.max(350, Math.sqrt(dLat*dLat + dLng*dLng) / 2)));
          }
          await pool.query(`UPDATE geo_lugares SET lat=$2, lng=$3, radio_m=$4, geo_estado='google' WHERE id=$1`, [g.id, x.location.latitude, x.location.longitude, radio]);
          ok++;
        } catch(e) { if (/API key|permission|denied/i.test(e.message)) throw e; fallos.push(g.sector); }
        await new Promise(z => setTimeout(z, 100));
      }
      // Ciudades (cantones) sin punto: se buscan dentro de su provincia
      const cap = PROV_CAPITAL_COORD[provincia];
      const rc = await pool.query(`SELECT id, ciudad FROM geo_lugares WHERE provincia=$1 AND sector = '' AND lat IS NULL AND COALESCE(geo_estado,'') NOT IN ('fallo','manual')`, [provincia]);
      for (const g of rc.rows) {
        try {
          const resp = await fetch('https://places.googleapis.com/v1/places:searchText', { method:'POST',
            headers: { 'Content-Type':'application/json', 'X-Goog-Api-Key': KEY, 'X-Goog-FieldMask': 'places.location' },
            body: JSON.stringify(Object.assign({ textQuery: g.ciudad + ', ' + provincia + ', Ecuador', languageCode:'es', regionCode:'EC', maxResultCount: 1 },
              cap ? { locationRestriction: { rectangle: { low: { latitude: cap.lat - 1.3, longitude: cap.lng - 1.3 }, high: { latitude: cap.lat + 1.3, longitude: cap.lng + 1.3 } } } } : {})) });
          const j = await resp.json().catch(() => ({}));
          const x = (j.places || [])[0];
          if (x && x.location) { await pool.query(`UPDATE geo_lugares SET lat=$2, lng=$3, geo_estado='google' WHERE id=$1`, [g.id, x.location.latitude, x.location.longitude]); ok++; }
          else { fallos.push(g.ciudad); await pool.query(`UPDATE geo_lugares SET geo_estado='fallo' WHERE id=$1`, [g.id]); }
        } catch(e) { fallos.push(g.ciudad); }
        await new Promise(z => setTimeout(z, 100));
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, ubicados: ok, fallos }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Buscar clientas para mapear: cada asesora las suyas; admin y "Base de Datos todas", todas
  if (urlPath === '/api/mapa/buscar-clienta' && req.method === 'GET') {
    try {
      const q = String(urlObj.searchParams.get('q') || '').trim();
      const toks = q.split(/\s+/).filter(t => t.length >= 2).slice(0, 4);
      if (!toks.length) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clientes:[] })); return; }
      const alc = await mcyAlcance(req);
      const b = await mcyBaseSQL();
      const par = b.params.concat(toks);
      let cond = toks.map((t, k) => `UPPER(unaccent_simple(nombre)) LIKE '%' || UPPER(unaccent_simple($${k + 3})) || '%'`).join(' AND ');
      if (!alc.todo) { par.push(alc.nombre); cond += ` AND UPPER(unaccent_simple(asesora)) = UPPER(unaccent_simple($${par.length}))`; }
      const r = await pool.query(`${b.sql} SELECT id, nombre, asesora, ciudad, sector FROM base WHERE ${cond} ORDER BY nombre LIMIT 25`, par);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clientes: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Mapear una clienta (o una potencial) en el punto donde está la asesora o donde tocó
  // el mapa. Si la clienta no tenía sector, queda con el sector detectado.
  if (urlPath === '/api/mapa/pin' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const lat = parseFloat(b.lat), lng = parseFloat(b.lng);
      if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 5 || lng > -75 || lng < -92) throw new Error('Ubicación no válida');
      const quien = (req.sesion && req.sesion.nombre) || '';
      const provincia = geoProv(b.provincia) || null;
      const cid = String(b.cliente_id || '').substring(0, 60) || null;
      let nombre = String(b.cliente_nombre || b.titulo || '').trim().substring(0, 300);
      if (!cid && !nombre) throw new Error('Escoge la clienta o escribe el nombre');
      if (cid && !cid.startsWith('ctf:')) {
        const alc = await mcyAlcance(req);
        const base = await mcyBaseSQL();
        const r = await pool.query(`${base.sql} SELECT nombre, asesora FROM base WHERE id = $3`, base.params.concat([cid]));
        if (!r.rows.length) throw new Error('Clienta no encontrada');
        nombre = r.rows[0].nombre;
        b._propia = alc.todo || String(r.rows[0].asesora||'').toUpperCase() === String(alc.nombre||'').toUpperCase();
      }
      // Si la clienta ya fue mapeada desde la app, se mueve ese punto (no se duplica)
      let id = null;
      if (cid) { const ya = await pool.query(`SELECT id FROM mapa_pines WHERE cliente_id=$1 AND geo_estado='app' LIMIT 1`, [cid]); if (ya.rows.length) id = ya.rows[0].id; }
      if (id) await pool.query(`UPDATE mapa_pines SET lat=$2, lng=$3, provincia=COALESCE($4, provincia), nota=$5, creado_por=$6, actualizado_at=NOW() WHERE id=$1`,
        [id, lat, lng, provincia, String(b.nota||'').substring(0,500), quien]);
      else {
        const r = await pool.query(`INSERT INTO mapa_pines (lista, provincia, titulo, nota, clave, lat, lng, geo_estado, cliente_id, cliente_nombre, match_tipo, match_score, creado_por)
          VALUES ('Mapeado en la app',$1,$2,$3,$4,$5,$6,'app',$7,$8,$9,1,$10) RETURNING id`,
          [provincia, nombre, String(b.nota||'').substring(0,500), 'app|' + Date.now() + '|' + Math.random().toString(36).slice(2,8),
           lat, lng, cid, cid ? nombre : null, cid ? 'manual' : 'ninguno', quien]);
        id = r.rows[0].id;
      }
      // Sector detectado → etiqueta de la clienta, solo si no tenía sector
      const ciu = geoLimpio(b.ciudad), sec = geoLimpio(b.sector);
      if (cid && !cid.startsWith('ctf:') && provincia && ciu && b._propia !== false) {
        await pool.query(`INSERT INTO mcy_etiquetas (cliente_id, provincia, ciudad, sector, actualizado_por, actualizado_at) VALUES ($1,$2,$3,$4,$5,NOW())
          ON CONFLICT (cliente_id) DO UPDATE SET provincia=$2, ciudad=$3, sector=$4, actualizado_por=$5, actualizado_at=NOW()
          WHERE COALESCE(mcy_etiquetas.sector,'') = ''`, [cid, provincia, ciu, sec || null, 'mapa · ' + quien]);
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, id, nombre }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Buscar una clienta por su CELULAR (Mercately y, si no, Contifico). Es la forma segura
  // de conectar un punto del mapa con la clienta.
  async function clientaPorTelefono(tel){
    const tn = telNorm(tel); if (!tn || tn.length < 8) return null;
    const b = await mcyBaseSQL();
    const r = await pool.query(`${b.sql} SELECT id, nombre, asesora, telefono FROM base WHERE tel_norm = $3 LIMIT 1`, b.params.concat([tn]));
    if (r.rows.length) return { ...r.rows[0], fuente: 'mercately' };
    const mapa = await mapaCategoriasKey();
    const c = await pool.query(`SELECT p.id, p.nombre, p.categoria, p.telefonos FROM contifico_tel t JOIN contifico_personas p ON p.id = t.persona_id WHERE t.tel_norm = $1 LIMIT 1`, [tn]);
    if (c.rows.length) return { id: 'ctf:' + c.rows[0].id, nombre: c.rows[0].nombre, asesora: mapa[catKey(c.rows[0].categoria)] || 'Sin asesora', telefono: c.rows[0].telefonos, fuente: 'contifico' };
    return null;
  }
  if (urlPath === '/api/mapa/por-telefono' && req.method === 'GET') {
    try {
      const c = await clientaPorTelefono(urlObj.searchParams.get('tel'));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clienta: c }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Conectar un punto ya existente (de las listas de Google) con su clienta, por celular
  if (/^\/api\/mapa\/pin\/\d+\/conectar$/.test(urlPath) && req.method === 'POST') {
    try {
      const id = parseInt(urlPath.split('/')[4]);
      const b = await bodyJSON(req);
      const c = await clientaPorTelefono(b.telefono);
      if (!c) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:false, no_existe:true, error:'Ese celular no está en Mercately ni en Contifico' })); return; }
      const quien = (req.sesion && req.sesion.nombre) || '';
      await pool.query(`UPDATE mapa_pines SET cliente_id=$2, cliente_nombre=$3, match_tipo='telefono', match_score=1, creado_por=COALESCE(creado_por,$4), actualizado_at=NOW() WHERE id=$1`,
        [id, c.id, String(c.nombre||'').substring(0,300), quien]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clienta: c }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Provincias que tienen pines ubicados (para el selector del mapa)
  if (urlPath === '/api/mapa/provincias' && req.method === 'GET') {
    try {
      const alc = await mcyAlcance(req);
      let r;
      if (alc.todo) r = await pool.query(`SELECT provincia, SUM(n)::int n FROM (
          SELECT provincia, COUNT(*) n FROM mapa_pines WHERE lat IS NOT NULL AND provincia IS NOT NULL GROUP BY 1
          UNION ALL SELECT provincia, 0 FROM geo_lugares WHERE sector <> '' GROUP BY 1) x GROUP BY 1 ORDER BY 2 DESC, 1`);
      else {
        const b = await mcyBaseSQL();
        r = await pool.query(`${b.sql} SELECT provincia, SUM(n)::int n FROM (
            SELECT p.provincia, COUNT(*) n FROM mapa_pines p LEFT JOIN base ON base.id = p.cliente_id
             WHERE p.lat IS NOT NULL AND p.provincia IS NOT NULL
               AND (UPPER(unaccent_simple(base.asesora)) = UPPER(unaccent_simple($3)) OR UPPER(unaccent_simple(p.creado_por)) = UPPER(unaccent_simple($3))) GROUP BY 1
            UNION ALL SELECT provincia, 0 FROM geo_lugares WHERE sector <> '' GROUP BY 1) x GROUP BY 1 ORDER BY 2 DESC, 1`, b.params.concat([alc.nombre]));
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, provincias: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/pines/excel' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const r = await pool.query(`SELECT lista, provincia, titulo, nota, lat, lng, geo_estado, cliente_nombre, match_tipo, match_score, url FROM mapa_pines ORDER BY lista, titulo`);
      const filas = [['Lista','Provincia','Pin','Nota','Lat','Lng','Ubicación','Clienta','Emparejamiento','Puntaje','Enlace']];
      r.rows.forEach(x => filas.push([x.lista, x.provincia, x.titulo, x.nota, x.lat, x.lng, x.geo_estado, x.cliente_nombre, x.match_tipo, x.match_score, x.url]));
      const ws = XLSX.utils.aoa_to_sheet(filas); ws['!cols'] = [{wch:20},{wch:14},{wch:36},{wch:40},{wch:11},{wch:11},{wch:10},{wch:34},{wch:13},{wch:8},{wch:50}];
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Pines');
      res.writeHead(200, { 'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'Content-Disposition':'attachment; filename="PINES_GOOGLE_MAPS.xlsx"', 'Cache-Control':'no-cache' });
      res.end(XLSX.write(wb, { type:'buffer', bookType:'xlsx' }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── SECTOR DESDE LA DIRECCIÓN (Base de Datos) ──────────────────────────────
  // Para las clientas de una provincia que aún no tienen sector, se busca en su dirección
  // (la de Mercately y la de su ficha de Contifico, cruzada por teléfono) el nombre de
  // algún sector del catálogo de esa provincia. Primero se muestra la propuesta; solo al
  // pulsar "Aplicar" se guarda, y nunca se pisa un sector ya puesto a mano.
  const _nzDir = x => ' ' + String(x||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase()
    .replace(/\bCDLA\.?\b|\bCIUDADELA\b|\bURB\.?\b|\bURBANIZACION\b|\bCOOP\.?\b|\bCOOPERATIVA\b|\bSECTOR\b|\bBARRIO\b/g, ' ')
    .replace(/[^A-Z0-9]+/g, ' ').replace(/\s+/g, ' ').trim() + ' ';
  const _GENERICAS = new Set(['PUERTO','CERRO','CIUDAD','VIA','AV','AVENIDA','CALLE','CENTRO','NORTE','SUR','ESTE','OESTE','NUEVA','NUEVO','VIEJA','VIEJO','SAN','SANTA','LA','LAS','LOS','EL','DEL','DE','ETAPA','ETAPAS','PARES','IMPARES','BLOQUES','MZ','VILLA']);
  function clavesSector(nombre){
    // "Alborada: etapas pares" → ALBORADA · "La Garzota 1 y 2" → GARZOTA · "Urdesa Central" → URDESA CENTRAL (+ raíz URDESA)
    let t = String(nombre||'').split(':')[0];
    t = _nzDir(t).replace(/\b(ETAPAS?|PARES|IMPARES|BLOQUES|Y)\b/g, ' ').replace(/\b\d+\b/g, ' ').replace(/\s+/g, ' ').trim();
    const sinArt = t.replace(/^(LA|LAS|LOS|EL)\s+/, '').trim();
    const claves = new Set(); if (sinArt.length >= 4) claves.add(sinArt);
    const raiz = sinArt.split(' ').find(w => w.length >= 5 && !_GENERICAS.has(w));
    // Sectores partidos por etapas pares / impares ("Sauces: etapas pares (2, 4, 6…)")
    const nm = _nzDir(nombre);
    const paridad = /\bIMPARES\b/.test(nm) ? 1 : (/\bPARES\b/.test(nm) ? 0 : null);
    return { completas: [...claves], raiz: raiz || null, paridad };
  }
  // Número de etapa que trae la dirección junto al nombre del sector ("SAUCES 6", "ALBORADA 5TA ETAPA")
  function etapaEn(texto, clave){
    const k = ' ' + clave + ' ';
    const i = texto.indexOf(k); if (i < 0) return null;
    const tras = texto.substring(i + k.length, i + k.length + 25);
    const m = tras.match(/^(?:ETAPA\s+)?(\d{1,2})\s*(?:TA|DA|RA|VA|NA|MA|ERA|ER|O)?\b/) || texto.match(/\b(\d{1,2})\s*(?:TA|DA|RA|VA|NA|MA|ERA|ER)?\s+ETAPA\b/);
    return m ? parseInt(m[1]) : null;
  }
  async function proponerSectores(provincia, alc){
    const sectores = (await pool.query(`SELECT ciudad, sector FROM geo_lugares WHERE provincia=$1 AND sector <> ''`, [provincia])).rows;
    const indice = sectores.map(x => ({ ...x, ...clavesSector(x.sector) }));
    // Raíces que pertenecen a un solo sector (si "URDESA" está en dos sectores, no sirve sola)
    const cuentaRaiz = {}; indice.forEach(x => { if (x.raiz) cuentaRaiz[x.raiz] = (cuentaRaiz[x.raiz] || 0) + 1; });
    const ciudadesProv = [...new Set((await pool.query(`SELECT ciudad FROM geo_lugares WHERE provincia=$1 AND sector=''`, [provincia])).rows.map(r => r.ciudad))];
    const b = await mcyBaseSQL();
    const r = await pool.query(`${b.sql}
      SELECT base.id, base.nombre, base.asesora, base.direccion, base.ciudad_mcy, base.ciudad, base.sector,
        (SELECT string_agg(p.direccion, ' | ') FROM contifico_tel t JOIN contifico_personas p ON p.id = t.persona_id
          WHERE t.tel_norm = base.tel_norm AND base.tel_norm <> '' AND COALESCE(p.direccion,'') <> '') AS dir_ctf
      FROM base WHERE base.provincia = $3 AND COALESCE(base.sector,'') = ''
        ${alc && !alc.todo ? `AND UPPER(unaccent_simple(base.asesora)) = UPPER(unaccent_simple($4))` : ''}`,
      b.params.concat(alc && !alc.todo ? [provincia, alc.nombre] : [provincia]));
    const propuestas = [];
    r.rows.forEach(c => {
      const texto = _nzDir([c.direccion, c.dir_ctf, c.ciudad_mcy].filter(Boolean).join(' '));
      if (texto.trim().length < 3) return;
      let mejor = null, puntos = 0, empate = false;
      indice.forEach(x => {
        // Si la clienta ya tiene ciudad etiquetada, solo sectores de esa ciudad
        if (c.ciudad && x.ciudad !== c.ciudad) return;
        let p = 0;
        x.completas.forEach(k => { if (texto.includes(' ' + k + ' ')) p = Math.max(p, 100 + k.length); });
        if (!p && x.raiz && cuentaRaiz[x.raiz] === 1 && texto.includes(' ' + x.raiz + ' ')) p = 50 + x.raiz.length;
        if (!p) return;
        // Pares/impares: si la dirección dice la etapa y no cuadra, ese sector no es
        if (x.paridad !== null) {
          const n = etapaEn(texto, x.completas[0] || x.raiz || '') ?? (x.raiz ? etapaEn(texto, x.raiz) : null);
          if (n !== null) { if (n % 2 !== x.paridad) return; p += 5; }
        }
        if (p > puntos) { mejor = x; puntos = p; empate = false; }
        else if (p === puntos && mejor && mejor.sector !== x.sector) empate = true;
      });
      if (!mejor || empate) return;
      propuestas.push({ id: c.id, nombre: c.nombre, asesora: c.asesora, ciudad: mejor.ciudad, sector: mejor.sector,
        direccion: [c.direccion, c.dir_ctf].filter(Boolean).join(' | ').substring(0, 300), seguro: puntos >= 100 });
    });
    return { total_sin_sector: r.rows.length, propuestas, sectores: sectores.length, ciudades: ciudadesProv };
  }
  // Lo usan admin (todas las clientas) y cada asesora (solo las suyas)
  if (urlPath === '/api/base/sector-direccion' && req.method === 'GET') {
    try {
      const provincia = geoProv(urlObj.searchParams.get('provincia') || 'GUAYAS');
      if (!provincia) throw new Error('Provincia no válida');
      const d = await proponerSectores(provincia, await mcyAlcance(req));
      if (urlObj.searchParams.get('excel') === '1') {
        const filas = [['Clienta','Asesora','Dirección','Ciudad propuesta','Sector propuesto','Coincidencia']];
        d.propuestas.forEach(x => filas.push([x.nombre, x.asesora, x.direccion, x.ciudad, x.sector, x.seguro ? 'nombre completo' : 'parcial']));
        const ws = XLSX.utils.aoa_to_sheet(filas); ws['!cols'] = [{wch:36},{wch:22},{wch:70},{wch:16},{wch:30},{wch:16}];
        const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Propuesta');
        const buf = XLSX.write(wb, { type:'buffer', bookType:'xlsx' });
        res.writeHead(200, { 'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          'Content-Disposition':`attachment; filename="SECTORES_${provincia.normalize('NFD').replace(/[^A-Z]/g,'')}.xlsx"`, 'Cache-Control':'no-cache' });
        res.end(buf); return;
      }
      const porSector = {}; d.propuestas.forEach(x => { const k = x.ciudad + ' · ' + x.sector; porSector[k] = (porSector[k] || 0) + 1; });
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, provincia, total_sin_sector: d.total_sin_sector, con_propuesta: d.propuestas.length,
        seguras: d.propuestas.filter(x => x.seguro).length, por_sector: porSector, muestra: d.propuestas.slice(0, 150), sectores: d.sectores }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/base/sector-direccion' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const provincia = geoProv(b.provincia || 'GUAYAS');
      if (!provincia) throw new Error('Provincia no válida');
      const d = await proponerSectores(provincia, await mcyAlcance(req));
      const lista = d.propuestas.filter(x => b.solo_seguras ? x.seguro : true);
      let n = 0;
      for (const x of lista) {
        // Nunca se pisa un sector ya puesto
        const r = await pool.query(`INSERT INTO mcy_etiquetas (cliente_id, provincia, ciudad, sector, actualizado_por, actualizado_at)
          VALUES ($1,$2,$3,$4,$5,NOW())
          ON CONFLICT (cliente_id) DO UPDATE SET provincia=$2, ciudad=$3, sector=$4, actualizado_por=$5, actualizado_at=NOW()
          WHERE COALESCE(mcy_etiquetas.sector,'') = ''`, [x.id, provincia, x.ciudad, x.sector, 'auto (dirección) · ' + ((req.sesion && req.sesion.nombre) || '')]);
        n += r.rowCount || 0;
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, aplicadas: n }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Cuántas clientas hay en cada ciudad/sector (según la etiqueta de la Base de Datos)
  // y de qué asesora son. Para el panel Ciudades y sectores.
  if (urlPath === '/api/base/conteo-sectores' && req.method === 'GET') {
    try {
      const b = await mcyBaseSQL();
      const r = await pool.query(`${b.sql} SELECT provincia, ciudad, COALESCE(sector,'') AS sector, asesora, COUNT(*)::int n
        FROM base WHERE ciudad IS NOT NULL GROUP BY 1,2,3,4`, b.params);
      const out = {};
      const sumar = (k, ase, n) => { const o = out[k] = out[k] || { total:0, porAsesora:{} }; o.total += n; o.porAsesora[ase] = (o.porAsesora[ase] || 0) + n; };
      r.rows.forEach(x => {
        sumar(x.provincia + '|' + x.ciudad + '|', x.asesora, x.n);                       // toda la ciudad
        if (x.sector) sumar(x.provincia + '|' + x.ciudad + '|' + x.sector, x.asesora, x.n);
      });
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, conteo: out }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/base/clientes-sector' && req.method === 'GET') {
    try {
      const q = urlObj.searchParams;
      const provincia = geoProv(q.get('provincia')), ciudad = geoLimpio(q.get('ciudad')), sector = geoLimpio(q.get('sector'));
      if (!provincia || !ciudad) throw new Error('Datos incompletos');
      const b = await mcyBaseSQL();
      const par = b.params.concat([provincia, ciudad]);
      let cond = 'provincia = $3 AND ciudad = $4';
      if (sector) { par.push(sector); cond += ' AND sector = $5'; }
      const r = await pool.query(`${b.sql} SELECT nombre, asesora, sector, telefono FROM base WHERE ${cond} ORDER BY asesora, nombre LIMIT 500`, par);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clientes: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── ZONA DEL SECTOR (Norte, Norte centro, Centro, Sur centro, Sur) ───────────
  const ZONAS = ['Norte','Norte centro','Centro','Sur centro','Sur'];
  if (urlPath === '/api/geo/zona' && req.method === 'POST') {
    try {
      if (!(await puedeEditarLugares(req))) { res.writeHead(403,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Sin permiso'})); return; }
      const b = await bodyJSON(req);
      const zona = ZONAS.includes(b.zona) ? b.zona : null;
      const r = await pool.query(`UPDATE geo_lugares SET zona=$4, zona_auto=false WHERE provincia=$1 AND ciudad=$2 AND sector=$3`,
        [geoProv(b.provincia), geoLimpio(b.ciudad), geoLimpio(b.sector), zona]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok: r.rowCount > 0, zona }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Zonas automáticas: con la ubicación de cada sector, la ciudad se parte de norte a sur
  // en 5 franjas iguales. Solo llena los sectores sin zona o con zona automática; las que
  // se pusieron a mano no se tocan.
  if (urlPath === '/api/geo/zonas-auto' && req.method === 'POST') {
    try {
      if (!(await puedeEditarLugares(req))) { res.writeHead(403,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Sin permiso'})); return; }
      const b = await bodyJSON(req);
      const provincia = geoProv(b.provincia);
      const r = await pool.query(`SELECT id, ciudad, lat, zona, zona_auto FROM geo_lugares WHERE provincia=$1 AND sector <> '' AND lat IS NOT NULL`, [provincia]);
      const por = {}; r.rows.forEach(x => { (por[x.ciudad] = por[x.ciudad] || []).push(x); });
      let n = 0;
      for (const [ciudad, l] of Object.entries(por)) {
        if (l.length < 3) continue;
        const lats = l.map(x => x.lat).sort((a,b) => a-b);
        // Sin los extremos (algún sector mal ubicado) para que las franjas sean realistas
        const lo = lats[Math.floor(lats.length * 0.03)], hi = lats[Math.ceil(lats.length * 0.97) - 1];
        const paso = (hi - lo) / 5 || 1;
        for (const x of l) {
          if (x.zona && !x.zona_auto) continue;
          const k = Math.min(4, Math.max(0, Math.floor((hi - x.lat) / paso)));      // más al norte = latitud mayor
          await pool.query(`UPDATE geo_lugares SET zona=$2, zona_auto=true WHERE id=$1`, [x.id, ZONAS[k]]); n++;
        }
      }
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, asignadas: n }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── RUTAS: plan diario propuesto por la app ──────────────────────────────────
  // Para una asesora y una fecha (lunes a viernes): 1) el sector asignado que lleva más
  // días sin visita (si tiene pocas clientas, se suma el pendiente más cercano), 2) las
  // clientas mapeadas en esos sectores ordenadas para recorrer menos, 3) hora de cada
  // visita: 9:00 a 18:00 con almuerzo de 13:00 a 14:00, entre 6 y 8 visitas.
  // Para días futuros se simula la semana: lo propuesto un día cuenta como visitado.
  // Marca en cada parada si ya se visitó (y a qué hora)
  async function rutaConVisitas(resp){
    const r = await pool.query(`SELECT pin_id, visitado_at, dist_m FROM ruta_visitas WHERE UPPER(unaccent_simple(asesora)) = UPPER(unaccent_simple($1)) AND fecha = $2`, [resp.asesora, resp.fecha]);
    const m = {}; r.rows.forEach(x => { m[x.pin_id] = x; });
    (resp.paradas || []).forEach(p => { p.visitado_at = m[p.id] ? m[p.id].visitado_at : null; p.visita_dist_m = m[p.id] ? m[p.id].dist_m : null; });
    resp.visitadas = (resp.paradas || []).filter(p => p.visitado_at).length;
    // Calificación de cada clienta (compras del año / 1000)
    const ids = (resp.paradas || []).map(p => p.cliente_id).filter(Boolean);
    if (ids.length) {
      try {
        const b = await mcyBaseSQL();
        const rc = await pool.query(`${b.sql} SELECT id, ctf_id FROM base WHERE id = ANY($3)`, b.params.concat([ids]));
        const m2 = {}; rc.rows.forEach(x => { m2[x.id] = x.ctf_id; });
        resp.paradas.forEach(p => Object.assign(p, p.cliente_id ? calificacionCliente(m2[p.cliente_id]) : { compras_anio: null, calificacion: null }));
      } catch(e) { console.log('Calificación rutas:', e.message); }
    }
    return resp;
  }
  // Marcar / desmarcar la visita de una parada. La asesora solo la suya.
  if (urlPath === '/api/rutas/visita' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const alc = await mcyAlcance(req, { plan: true });
      const asesora = alc.todo ? String(b.asesora || '') : alc.nombre;
      const fecha = String(b.fecha || '').substring(0, 10), pin = parseInt(b.pin_id);
      if (!asesora || !/^\d{4}-\d{2}-\d{2}$/.test(fecha) || !pin) throw new Error('Datos incompletos');
      if (b.desmarcar) await pool.query(`DELETE FROM ruta_visitas WHERE asesora=$1 AND fecha=$2 AND pin_id=$3`, [asesora, fecha, pin]);
      else {
        // Solo se marca estando en el lugar: a máx. 150 m del pin, más el margen de error
        // que reporta el GPS (hasta 100 m más). El administrador puede marcar desde donde sea.
        const lat = parseFloat(b.lat), lng = parseFloat(b.lng), prec = Math.round(parseFloat(b.precision) || 0);
        const esAdmin = (leerSesion(req) || {}).rol === 'admin';
        let dist = null;
        const pp = await pool.query('SELECT lat, lng FROM mapa_pines WHERE id=$1', [pin]);
        const pl = pp.rows[0];
        if (isFinite(lat) && isFinite(lng) && pl && pl.lat != null) {
          const R = 6371000, rad = x => x * Math.PI / 180;
          const a = Math.sin(rad(pl.lat - lat)/2)**2 + Math.cos(rad(lat))*Math.cos(rad(pl.lat))*Math.sin(rad(pl.lng - lng)/2)**2;
          dist = Math.round(2 * R * Math.asin(Math.sqrt(a)));
        }
        if (!esAdmin) {
          if (!isFinite(lat) || !isFinite(lng)) throw new Error('No se pudo leer tu ubicación. Activa la ubicación del celular para marcar la visita.');
          if (prec > 200) throw new Error('La señal del GPS está muy imprecisa (±' + prec + ' m). Sal a un lugar abierto, espera unos segundos e intenta de nuevo.');
          const permitido = 150 + Math.min(prec, 100);
          if (dist != null && dist > permitido) throw new Error('Estás a ' + (dist >= 1000 ? (dist/1000).toFixed(1) + ' km' : dist + ' m') + ' de la clienta. Para marcar la visita tienes que estar a menos de ' + permitido + ' m.');
        }
        await pool.query(`INSERT INTO ruta_visitas (asesora, fecha, pin_id, cliente_id, titulo, sector, ciudad, lat, lng, dist_m, precision_m) VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11)
          ON CONFLICT (asesora, fecha, pin_id) DO UPDATE SET visitado_at = NOW(), lat = $8, lng = $9, dist_m = $10, precision_m = $11`,
          [asesora, fecha, pin, b.cliente_id || null, String(b.titulo||'').substring(0,300), String(b.sector||'').substring(0,160), String(b.ciudad||'').substring(0,120),
           isFinite(lat) ? lat : null, isFinite(lng) ? lng : null, dist, prec || null]);
        // La primera visita del día en un sector cuenta como visita al sector (para su semáforo)
        if (b.sector) {
          const ya = await pool.query(`SELECT 1 FROM visitas WHERE lugar=$1 AND asesora=$2 AND fecha::date = $3::date LIMIT 1`, [b.sector, asesora, fecha]);
          if (!ya.rows.length) await pool.query(`INSERT INTO visitas (lugar, tipo, asesora, fecha) VALUES ($1,'sector',$2,NOW())`, [b.sector, asesora]);
        }
      }
      const r = await pool.query(`SELECT visitado_at FROM ruta_visitas WHERE asesora=$1 AND fecha=$2 AND pin_id=$3`, [asesora, fecha, pin]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, visitado_at: r.rows[0] ? r.rows[0].visitado_at : null }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // ─── UBICACIÓN EN VIVO: la app abierta de cada asesora manda su posición ─────────
  // ─── VACACIONES (permiso Documentos) ───
  if (urlPath === '/api/vacaciones' && req.method === 'GET') {
    if (await bloquearSiNoVacaciones(req, res)) return;
    try {
      const p = await pool.query(`SELECT id, nombre, cargo, grupo, to_char(fecha_ingreso,'YYYY-MM-DD') fecha_ingreso, tomados_previos::float tomados_previos, nota, activo FROM vac_personal ORDER BY activo DESC, nombre`);
      const r = await pool.query(`SELECT id, personal_id, to_char(desde,'YYYY-MM-DD') desde, to_char(hasta,'YYYY-MM-DD') hasta, dias::float dias, nota, creado_por, creado_at FROM vac_registros ORDER BY desde DESC, id DESC`);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, personal: p.rows, registros: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/vacaciones/personal' && req.method === 'POST') {
    if (await bloquearSiNoVacaciones(req, res)) return;
    try {
      const b = await bodyJSON(req);
      if (!String(b.nombre||'').trim() || !/^\d{4}-\d{2}-\d{2}$/.test(b.fecha_ingreso||'')) throw new Error('Falta el nombre o la fecha de ingreso');
      const v = [String(b.nombre).trim(), b.cargo||'', b.grupo||'', b.fecha_ingreso, parseFloat(b.tomados_previos)||0, b.nota||'', b.activo !== false];
      if (b.id) await pool.query('UPDATE vac_personal SET nombre=$1,cargo=$2,grupo=$3,fecha_ingreso=$4,tomados_previos=$5,nota=$6,activo=$7 WHERE id=$8', [...v, b.id]);
      else await pool.query('INSERT INTO vac_personal (nombre,cargo,grupo,fecha_ingreso,tomados_previos,nota,activo) VALUES ($1,$2,$3,$4,$5,$6,$7)', v);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/vacaciones/registro' && req.method === 'POST') {
    if (await bloquearSiNoVacaciones(req, res)) return;
    try {
      const b = await bodyJSON(req); const s0 = leerSesion(req) || {};
      const ok = x => /^\d{4}-\d{2}-\d{2}$/.test(x||'');
      if (!parseInt(b.personal_id) || !ok(b.desde) || !ok(b.hasta) || b.hasta < b.desde) throw new Error('Revisa la persona y las fechas');
      const dias = parseFloat(b.dias); if (!(dias > 0)) throw new Error('Los días deben ser mayores a 0');
      await pool.query('INSERT INTO vac_registros (personal_id,desde,hasta,dias,nota,creado_por) VALUES ($1,$2,$3,$4,$5,$6)', [parseInt(b.personal_id), b.desde, b.hasta, dias, b.nota||'', s0.nombre||'']);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath.startsWith('/api/vacaciones/registro/') && req.method === 'DELETE') {
    if (await bloquearSiNoVacaciones(req, res)) return;
    try {
      await pool.query('DELETE FROM vac_registros WHERE id=$1', [parseInt(urlPath.split('/').pop())]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/ubicacion' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req); const s0 = req.sesion || {};
      const lat = parseFloat(b.lat), lng = parseFloat(b.lng);
      if (!s0.id || !isFinite(lat) || !isFinite(lng)) throw new Error('Datos incompletos');
      await pool.query(`INSERT INTO ubicacion_asesoras (usuario_id, nombre, lat, lng, precision_m, at) VALUES ($1,$2,$3,$4,$5,NOW())
        ON CONFLICT (usuario_id) DO UPDATE SET nombre=$2, lat=$3, lng=$4, precision_m=$5, at=NOW()`, [s0.id, s0.nombre || '', lat, lng, Math.round(parseFloat(b.precision) || 0)]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/ubicacion/en-vivo' && req.method === 'GET') {
    try {
      const s0 = req.sesion || {};
      if (!['admin','jefa_ventas'].includes(s0.rol)) { res.writeHead(403,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Solo administración'})); return; }
      const r = await pool.query(`SELECT nombre, lat, lng, precision_m, at FROM ubicacion_asesoras WHERE at > NOW() - INTERVAL '12 hours' ORDER BY nombre`);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, asesoras: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  const RUTA_CFG_DEF = { inicio: 9*60, fin: 18*60, alm_ini: 13*60, alm_fin: 14*60, min_visita: 40, vel_kmh: 20, min_visitas: 6, max_visitas: 8 };
  if (urlPath === '/api/rutas/propuesta' && req.method === 'GET') {
    try {
      const q = urlObj.searchParams;
      const alc = await mcyAlcance(req, { plan: true });
      const asesora = alc.todo ? String(q.get('asesora') || '') : alc.nombre;
      if (!asesora) throw new Error('Falta la asesora');
      let cfg = RUTA_CFG_DEF; try { cfg = Object.assign({}, RUTA_CFG_DEF, JSON.parse(await getConfigApp('rutas_config', '{}') || '{}')); } catch(e) {}
      const hoy = nowEC(); const hoyIso = `${hoy.getFullYear()}-${String(hoy.getMonth()+1).padStart(2,'0')}-${String(hoy.getDate()).padStart(2,'0')}`;
      const fecha = /^\d{4}-\d{2}-\d{2}$/.test(q.get('fecha') || '') ? q.get('fecha') : hoyIso;
      // ¿Ya hay un plan fijo para ese día? Se devuelve tal cual, con sus visitas marcadas
      if (!q.get('recalcular')) {
        const fijo = await pool.query(`SELECT datos FROM ruta_planes WHERE UPPER(unaccent_simple(asesora)) = UPPER(unaccent_simple($1)) AND fecha = $2`, [asesora, fecha]);
        if (fijo.rows.length) { const resp = JSON.parse(fijo.rows[0].datos); resp.fijo = true; await rutaConVisitas(resp);
          res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify(resp)); return; }
      }
      const dF = new Date(fecha + 'T12:00:00');
      if (dF.getDay() === 0 || dF.getDay() === 6) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, asesora, fecha, finde:true, paradas:[], sectores:[], semana:[] })); return; }
      const km = (a, b, c, d) => { const r = Math.PI/180, x = (d-b)*r*Math.cos((a+c)/2*r), y = (c-a)*r; return Math.sqrt(x*x+y*y)*6371; };
      const nz = x => String(x||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().trim();
      // Sectores asignados (con ubicación)
      const sec = (await pool.query(`SELECT a.provincia, a.ciudad, a.sector, g.lat, g.lng, g.radio_m FROM asesor_lugares a
          JOIN geo_lugares g ON g.provincia = a.provincia AND g.ciudad = a.ciudad AND g.sector = a.sector
         WHERE UPPER(unaccent_simple(a.asesora)) = UPPER(unaccent_simple($1)) AND a.sector <> ''`, [asesora])).rows;
      if (!sec.length) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, asesora, fecha, aviso:'Esta asesora no tiene sectores asignados en Ciudades y sectores.', paradas:[], sectores:[], semana:[] })); return; }
      // Última visita de cada sector: registro de visitas + planificación marcada como visitada
      const ult = {};
      (await pool.query(`SELECT lugar, MAX(fecha) f FROM visitas GROUP BY lugar`)).rows.forEach(r => { ult[nz(r.lugar)] = new Date(r.f); });
      const DIAS = { DOM:0, LUN:1, MAR:2, MIE:3, JUE:4, VIE:5, SAB:6 };
      (await pool.query(`SELECT sector, semana, dia FROM planificacion WHERE coordinado = true AND COALESCE(sector,'') <> '' AND semana >= CURRENT_DATE - 120`)).rows.forEach(r => {
        const d = new Date(r.semana); const k = DIAS[nz(String(r.dia||'').slice(0,3))]; if (k != null) d.setDate(d.getDate() + ((k + 6) % 7));
        const s2 = nz(r.sector); if (!ult[s2] || ult[s2] < d) ult[s2] = d; });
      // Todos los sectores de esas ciudades (para saber en qué sector cae cada clienta = el centro más cercano)
      const ciudades = [...new Set(sec.map(x => x.provincia + '|' + x.ciudad))];
      const todos = (await pool.query(`SELECT provincia, ciudad, sector, lat, lng FROM geo_lugares WHERE sector <> '' AND lat IS NOT NULL AND (provincia || '|' || ciudad) = ANY($1::text[])`, [ciudades])).rows;
      const pines = (await pool.query(`SELECT id, titulo, nota, lat, lng, cliente_id, cliente_nombre, provincia FROM mapa_pines WHERE lat IS NOT NULL AND provincia = ANY($1::text[])`, [[...new Set(sec.map(x => x.provincia))]])).rows;
      const ubicados = sec.filter(x => x.lat != null);
      const pinesDe = {}; ubicados.forEach(x => { pinesDe[x.ciudad + '|' + x.sector] = []; });
      pines.forEach(p => {
        let m = null, md = Infinity; todos.forEach(t => { const d = km(p.lat, p.lng, t.lat, t.lng); if (d < md) { md = d; m = t; } });
        if (m && md <= 4 && pinesDe[m.ciudad + '|' + m.sector]) pinesDe[m.ciudad + '|' + m.sector].push(p);
      });
      // Simulación de los días laborables desde hoy hasta la fecha pedida (máx. 15 días)
      const diasSin = (x, d) => { const u = ult[nz(x.sector)]; return u ? Math.floor((d - u) / 86400000) : 9999; };
      const elegirDia = (d) => {
        const pend = ubicados.slice().sort((a, b) => diasSin(b, d) - diasSin(a, d) || (pinesDe[b.ciudad+'|'+b.sector].length - pinesDe[a.ciudad+'|'+a.sector].length));
        if (!pend.length) return [];
        const elegidos = [pend[0]]; let n = pinesDe[pend[0].ciudad+'|'+pend[0].sector].length;
        while (n < cfg.min_visitas && elegidos.length < 3) {
          const ult2 = elegidos[elegidos.length - 1];
          const cand = pend.filter(x => !elegidos.includes(x) && x.ciudad === ult2.ciudad && diasSin(x, d) >= 15)
            .sort((a, b) => km(ult2.lat, ult2.lng, a.lat, a.lng) - km(ult2.lat, ult2.lng, b.lat, b.lng))[0];
          if (!cand) break; elegidos.push(cand); n += pinesDe[cand.ciudad+'|'+cand.sector].length;
        }
        return elegidos;
      };
      const iso = d => `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
      const semana = []; let elegidosHoy = []; const diasHoy = {};
      const inicioSim = new Date(Math.min(new Date(hoyIso + 'T12:00:00'), dF));
      const lunes = new Date(dF); lunes.setDate(dF.getDate() - ((dF.getDay() + 6) % 7));
      for (let d = new Date(inicioSim < lunes ? inicioSim : lunes), k = 0; k < 25; k++, d.setDate(d.getDate() + 1)) {
        if (d.getDay() === 0 || d.getDay() === 6) continue;
        const el = elegirDia(d);
        if (d >= lunes && d < new Date(lunes.getTime() + 5 * 86400000)) semana.push({ fecha: iso(d), sectores: el.map(x => x.sector) });
        if (iso(d) === fecha) { elegidosHoy = el; el.forEach(x => { diasHoy[x.sector] = diasSin(x, d); }); }
        if (d >= new Date(hoyIso + 'T00:00:00')) el.forEach(x => { ult[nz(x.sector)] = new Date(d); });   // simulado como visitado
        if (iso(d) >= fecha && semana.length >= 5) break;
      }
      // Paradas: clientas de los sectores elegidos (las conectadas primero), máx. 8
      let cand = elegidosHoy.flatMap(x => pinesDe[x.ciudad+'|'+x.sector].map(p => ({ ...p, sector: x.sector, ciudad: x.ciudad })));
      cand.sort((a, b) => (b.cliente_id ? 1 : 0) - (a.cliente_id ? 1 : 0));
      // Orden: vecino más cercano desde el inicio (ubicación de la asesora o centro del sector) + mejora 2-opt
      const ini = q.get('lat') && q.get('lng') ? { lat: parseFloat(q.get('lat')), lng: parseFloat(q.get('lng')) } : (elegidosHoy[0] || null);
      let ruta = [];
      if (cand.length && ini) {
        const pool2 = cand.slice(); let cur = ini;
        while (pool2.length && ruta.length < cfg.max_visitas) {
          let bi = 0, bd = Infinity; pool2.forEach((p, i) => { const d = km(cur.lat, cur.lng, p.lat, p.lng); if (d < bd) { bd = d; bi = i; } });
          cur = pool2.splice(bi, 1)[0]; ruta.push(cur);
        }
        const largo = r => r.reduce((a, p, i) => a + km((i ? r[i-1] : ini).lat, (i ? r[i-1] : ini).lng, p.lat, p.lng), 0);
        let mejora = true, it = 0;
        while (mejora && it++ < 50) { mejora = false;
          for (let i = 0; i < ruta.length - 1; i++) for (let j = i + 1; j < ruta.length; j++) {
            const nueva = ruta.slice(0, i).concat(ruta.slice(i, j + 1).reverse(), ruta.slice(j + 1));
            if (largo(nueva) < largo(ruta) - 0.01) { ruta = nueva; mejora = true; } } }
      }
      // Horario
      const hhmm = m => `${String(Math.floor(m/60)).padStart(2,'0')}:${String(Math.round(m%60)).padStart(2,'0')}`;
      let t = cfg.inicio, prev = ini; const paradas = [];
      for (const p of ruta) {
        const dist = prev ? km(prev.lat, prev.lng, p.lat, p.lng) * 1.4 : 0;
        t += dist / cfg.vel_kmh * 60;
        // Almuerzo: si la visita cae (o se cruza) con la hora de almuerzo, va después
        if (t < cfg.alm_fin && t + cfg.min_visita > cfg.alm_ini) t = Math.max(t, cfg.alm_fin);
        if (t + cfg.min_visita > cfg.fin) break;
        paradas.push({ orden: paradas.length + 1, hora: hhmm(t), hasta: hhmm(t + cfg.min_visita), km: Math.round(dist * 10) / 10,
          id: p.id, titulo: p.titulo, cliente_id: p.cliente_id, cliente_nombre: p.cliente_nombre, sector: p.sector, ciudad: p.ciudad, lat: p.lat, lng: p.lng });
        t += cfg.min_visita;
        prev = p;
      }
      const sectoresRes = elegidosHoy.map(x => ({ sector: x.sector, ciudad: x.ciudad, provincia: x.provincia, lat: x.lat, lng: x.lng,
        dias_sin_visita: diasHoy[x.sector] >= 9999 ? null : diasHoy[x.sector], clientas: pinesDe[x.ciudad+'|'+x.sector].length }));
      let aviso = null;
      if (!ubicados.length) aviso = 'Sus sectores todavía no están ubicados en el mapa (Mapas → Ubicar sectores).';
      else if (!paradas.length) aviso = 'No hay clientas mapeadas en el sector propuesto. Visita el sector y mapea clientas con "Mapear clienta aquí".';
      else if (paradas.length < cfg.min_visitas) aviso = 'Solo hay ' + paradas.length + ' clientas mapeadas en este sector: completa la jornada con clientas nuevas del barrio.';
      const respuesta = { ok:true, asesora, fecha, cfg: { inicio: hhmm(cfg.inicio), fin: hhmm(cfg.fin), almuerzo: hhmm(cfg.alm_ini) + '–' + hhmm(cfg.alm_fin), min_visita: cfg.min_visita },
        sectores: sectoresRes, paradas, semana, sin_ubicar: sec.length - ubicados.length, aviso };
      // El plan de hoy (y de días pasados) queda fijo: así marcar visitas no lo cambia
      if (fecha <= hoyIso && paradas.length && !q.get('recalcular'))
        await pool.query(`INSERT INTO ruta_planes (asesora, fecha, datos) VALUES ($1,$2,$3) ON CONFLICT (asesora, fecha) DO NOTHING`, [asesora, fecha, JSON.stringify(respuesta)]);
      await rutaConVisitas(respuesta);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify(respuesta));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // ─── CIUDADES Y SECTORES POR ASESORA (panel Visitas) ─────────────────────────
  async function puedeEditarLugares(req){
    const s = req.sesion || {}; if (['admin','jefa_ventas'].includes(s.rol)) return true;
    return (await modulosDe(s.id)).includes('editar_visitas');
  }
  if (urlPath === '/api/asesor-lugares' && req.method === 'GET') {
    try {
      const r = await pool.query(`SELECT asesora, provincia, ciudad, sector FROM asesor_lugares ORDER BY asesora, provincia, ciudad, sector`);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, lugares: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  if (urlPath === '/api/asesor-lugares' && (req.method === 'POST' || req.method === 'DELETE')) {
    try {
      if (!(await puedeEditarLugares(req))) { res.writeHead(403,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Sin permiso para configurar sectores'})); return; }
      const b = await bodyJSON(req);
      const asesora = String(b.asesora||'').trim(), provincia = geoProv(b.provincia), ciudad = geoLimpio(b.ciudad), sector = geoLimpio(b.sector);
      if (!asesora || !provincia || !ciudad) throw new Error('Datos incompletos');
      if (req.method === 'DELETE') {
        if (sector) await pool.query(`DELETE FROM asesor_lugares WHERE asesora=$1 AND provincia=$2 AND ciudad=$3 AND sector=$4`, [asesora, provincia, ciudad, sector]);
        else if (b.solo_ciudad) await pool.query(`DELETE FROM asesor_lugares WHERE asesora=$1 AND provincia=$2 AND ciudad=$3 AND sector=''`, [asesora, provincia, ciudad]);
        else await pool.query(`DELETE FROM asesor_lugares WHERE asesora=$1 AND provincia=$2 AND ciudad=$3`, [asesora, provincia, ciudad]);
        // Cobertura de provincias (la usan otros paneles): se quita esa ciudad/cantón, y la
        // provincia si a la asesora ya no le queda ninguna ciudad ahí
        if (!sector) {
          try {
            await pool.query(`DELETE FROM asesor_provincias WHERE asesora=$1 AND UPPER(unaccent_simple(provincia)) = UPPER(unaccent_simple($2))`, [asesora, ciudad]);
            const quedan = await pool.query(`SELECT 1 FROM asesor_lugares WHERE asesora=$1 AND provincia=$2 LIMIT 1`, [asesora, provincia]);
            if (!quedan.rows.length) await pool.query(`DELETE FROM asesor_provincias WHERE asesora=$1 AND UPPER(unaccent_simple(provincia)) = UPPER(unaccent_simple($2))`, [asesora, provincia]);
          } catch(e) {}
        }
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true })); return;
      }
      // Se usa (o se crea) la forma del catálogo, para no duplicar con otras tildes
      const quien = (req.sesion && req.sesion.nombre) || '';
      let c = await geoExistente(provincia, ciudad, '');
      if (!c) { await pool.query(`INSERT INTO geo_lugares (provincia, ciudad, sector, creado_por) VALUES ($1,$2,'',$3) ON CONFLICT DO NOTHING`, [provincia, ciudad, quien]); c = { ciudad }; }
      let sc = '';
      if (sector) {
        const x = await geoExistente(provincia, c.ciudad, sector);
        if (x) sc = x.sector; else { await pool.query(`INSERT INTO geo_lugares (provincia, ciudad, sector, creado_por) VALUES ($1,$2,$3,$4) ON CONFLICT DO NOTHING`, [provincia, c.ciudad, sector, quien]); sc = sector; }
      }
      await pool.query(`INSERT INTO asesor_lugares (asesora, provincia, ciudad, sector) VALUES ($1,$2,$3,$4) ON CONFLICT DO NOTHING`, [asesora, provincia, c.ciudad, sc]);
      // La provincia también queda en la cobertura de la asesora (la usan otros paneles)
      const provTitulo = provincia.charAt(0) + provincia.slice(1).toLowerCase().replace(/(\s)(\S)/g, (m, a, l) => a + l.toUpperCase());
      try { const ya = await pool.query(`SELECT 1 FROM asesor_provincias WHERE asesora=$1 AND UPPER(unaccent_simple(provincia)) = UPPER(unaccent_simple($2))`, [asesora, provincia]);
        if (!ya.rows.length) await pool.query(`INSERT INTO asesor_provincias(asesora,provincia) VALUES($1,$2) ON CONFLICT DO NOTHING`, [asesora, provTitulo]); } catch(e) {}
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, lugar: { asesora, provincia, ciudad: c.ciudad, sector: sc } }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Etiquetar ciudad y sector de una clienta (solo en la app). Cada asesora solo las
  // suyas; admin y "Mercately: todas", cualquiera. ciudad vacía = quitar etiqueta.
  if (urlPath === '/api/mercately/etiqueta' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const id = String(b.cliente_id || '').substring(0, 40);
      if (!id) throw new Error('Falta la clienta');
      const alc = await mcyAlcance(req);
      if (!alc.todo) {
        const base = await mcyBaseSQL();
        const par = base.params.concat([id, alc.nombre]);
        const ok = await pool.query(`${base.sql} SELECT 1 FROM base WHERE id = $3 AND UPPER(unaccent_simple(asesora)) = UPPER(unaccent_simple($4))`, par);
        if (!ok.rows.length) { res.writeHead(403,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:'Esta clienta no es tuya'})); return; }
      }
      const quien = (req.sesion && req.sesion.nombre) || '';
      const ciudad = geoLimpio(b.ciudad), sector = geoLimpio(b.sector);
      if (!ciudad) {
        await pool.query('DELETE FROM mcy_etiquetas WHERE cliente_id=$1', [id]);
        res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true })); return;
      }
      const provincia = geoProv(b.provincia);
      if (!provincia) throw new Error('Provincia no válida');
      const c = await geoExistente(provincia, ciudad, '');
      if (!c) throw new Error('Esa ciudad no está en el catálogo');
      let sec = null;
      if (sector) { const x = await geoExistente(provincia, c.ciudad, sector); if (!x) throw new Error('Ese sector no está en el catálogo'); sec = x.sector; }
      await pool.query(`INSERT INTO mcy_etiquetas (cliente_id, provincia, ciudad, sector, actualizado_por, actualizado_at)
        VALUES ($1,$2,$3,$4,$5,NOW()) ON CONFLICT (cliente_id) DO UPDATE SET provincia=$2, ciudad=$3, sector=$4, actualizado_por=$5, actualizado_at=NOW()`,
        [id, provincia, c.ciudad, sec, quien]);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, provincia, ciudad: c.ciudad, sector: sec }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Crear una clienta nueva en Mercately desde Planificación: nombre, apellido y celular,
  // con la asesora como agente. Antes se revisa que el teléfono no exista ya.
  if (urlPath === '/api/mercately/crear-cliente' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const alc = await mcyAlcance(req, { plan:true });
      const asesora = alc.todo ? String(b.asesora || '').trim() : alc.nombre;
      const nombre = String(b.nombre || '').replace(/\s+/g,' ').trim().substring(0, 120);
      const apellido = String(b.apellido || '').replace(/\s+/g,' ').trim().substring(0, 120);
      if (!asesora) throw new Error('Falta la asesora');
      if (!nombre || !apellido) throw new Error('Escribe nombre y apellido');
      // Celular de Ecuador: 09XXXXXXXX → +5939XXXXXXXX
      let d = String(b.telefono || '').replace(/\D/g,'');
      if (d.startsWith('593')) d = d.substring(3);
      d = d.replace(/^0+/, '');
      if (!/^9\d{8}$/.test(d)) throw new Error('El celular debe tener 10 dígitos y empezar con 09 (ej. 0991234567)');
      const telefono = '+593' + d, tn = telNorm(telefono);
      // ¿Ya existe?
      const base = await mcyBaseSQL();
      const ya = await pool.query(`${base.sql} SELECT nombre, asesora FROM base WHERE tel_norm = $3 LIMIT 1`, base.params.concat([tn]));
      if (ya.rows.length) {
        res.writeHead(409,{'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok:false, existe:true, nombre: ya.rows[0].nombre, asesora: ya.rows[0].asesora,
          error: 'Ese celular ya está en Mercately: ' + ya.rows[0].nombre + ' (' + ya.rows[0].asesora + ')' })); return;
      }
      // Agente de Mercately de la asesora
      const mapaAg = await mcyMapaAgentes();
      const nzA = x => String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().trim();
      const agentId = Object.keys(mapaAg).find(id => nzA(mapaAg[id]) === nzA(asesora));
      if (!agentId) throw new Error(asesora + ' no tiene un agente de Mercately enlazado (Clientes → Mercately → Agentes)');
      const j = await mcyCrear('/customers', { customer: { first_name: nombre, last_name: apellido, phone: telefono }, agent_id: parseInt(agentId) || agentId });
      const c = j.customer || {};
      const id = String(c.id || c.web_id || '').substring(0, 40);
      const quien = (req.sesion && req.sesion.nombre) || '';
      if (id) {
        await pool.query(`INSERT INTO mercately_clientes (id, nombre, telefono, tel_norm, agent_id, creado_mcy, sincronizado_at)
          VALUES ($1,$2,$3,$4,$5,NOW(),NOW()) ON CONFLICT (id) DO NOTHING`, [id, (nombre + ' ' + apellido).substring(0,300), telefono, tn, String(agentId)]);
        // Si en la fila ya había ciudad/sector, quedan como etiqueta de la clienta
        const prov = geoProv(b.provincia), ciu = geoLimpio(b.ciudad);
        if (prov && ciu) await pool.query(`INSERT INTO mcy_etiquetas (cliente_id, provincia, ciudad, sector, actualizado_por) VALUES ($1,$2,$3,$4,$5) ON CONFLICT (cliente_id) DO NOTHING`,
          [id, prov, ciu, geoLimpio(b.sector) || null, quien]);
      }
      await pool.query(`INSERT INTO mercately_creados (cliente_id, nombre, telefono, asesora, agent_id, creado_por) VALUES ($1,$2,$3,$4,$5,$6)`,
        [id || null, nombre + ' ' + apellido, telefono, asesora, String(agentId), quien]);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, id, nombre: nombre + ' ' + apellido, telefono, asesora }));
    } catch(e) { res.writeHead(400,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Planificación: buscar clientas de OTRAS asesoras (se permite planificarlas, pero la
  // app avisa de quién son para que la asesora la pase a su nombre en Mercately).
  async function clientasConDuena(condMcy, condCtf, parExtra, limite){
    const b = await mcyBaseSQL();
    const par = b.params.concat(parExtra);
    const r1 = await pool.query(`${b.sql} SELECT nombre, asesora, COALESCE(ciudad, ciudad_mcy) AS ciudad, sector FROM base WHERE ${condMcy} LIMIT ${limite}`, par);
    const mapa = await mapaCategoriasKey();
    const r2 = await pool.query(`SELECT nombre, categoria FROM contifico_personas WHERE ${condCtf} LIMIT ${limite}`, parExtra.map((x, k) => x)).catch(() => ({ rows: [] }));
    const out = new Map();
    r1.rows.forEach(x => { const k = String(x.nombre||'').trim().toUpperCase(); if (k && !out.has(k)) out.set(k, { nombre: String(x.nombre).trim(), asesora: x.asesora, ciudad: x.ciudad || '', sector: x.sector || '' }); });
    r2.rows.forEach(x => { const k = String(x.nombre||'').trim().toUpperCase(); if (k && !out.has(k)) out.set(k, { nombre: String(x.nombre).trim(), asesora: mapa[catKey(x.categoria)] || 'Sin asesora', ciudad: '', sector: '' }); });
    return [...out.values()];
  }
  if (urlPath === '/api/planificacion/buscar-clientes' && req.method === 'GET') {
    try {
      const q = String(urlObj.searchParams.get('q') || '').trim();
      const toks = q.split(/\s+/).filter(t => t.length >= 2).slice(0, 4);
      if (!toks.length || q.length < 3) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clientes:[] })); return; }
      // Desplazamiento: en base van $1,$2 (mapas); los tokens empiezan en $3. En la
      // consulta de Contifico los tokens empiezan en $1.
      const condM = toks.map((t, k) => `UPPER(unaccent_simple(nombre)) LIKE '%' || UPPER(unaccent_simple($${k + 3})) || '%'`).join(' AND ');
      const condC = toks.map((t, k) => `UPPER(unaccent_simple(nombre)) LIKE '%' || UPPER(unaccent_simple($${k + 1})) || '%'`).join(' AND ');
      const lista = await clientasConDuena(condM, condC, toks, 40);
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, clientes: lista.slice(0, 40) }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // De quién es cada clienta (para marcar en rojo las ya planificadas de otra asesora)
  if (urlPath === '/api/planificacion/duenas' && req.method === 'POST') {
    try {
      const b = await bodyJSON(req);
      const nombres = [...new Set((b.nombres || []).map(x => String(x||'').trim().toUpperCase()).filter(Boolean))].slice(0, 80);
      if (!nombres.length) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, duenas:{} })); return; }
      const lista = await clientasConDuena(`UPPER(TRIM(nombre)) = ANY($3::text[])`, `UPPER(TRIM(nombre)) = ANY($1::text[])`, [nombres], 200);
      const duenas = {}; lista.forEach(x => { duenas[x.nombre.toUpperCase()] = x.asesora; });
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, duenas }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Clientas asignadas a una asesora, para escoger en Planificación de visitas:
  //   · las fichas de Contifico cuya categoría es de ella (asignación actualizada)
  //   · las de Mercately que son de ella por agente y no tienen categoría en Contifico
  // Una asesora solo puede pedir las suyas; admin/jefa/permiso "ver todas", cualquiera.
  if (urlPath === '/api/planificacion/clientes' && req.method === 'GET') {
    try {
      const alc = await mcyAlcance(req, { plan:true });
      const asesora = alc.todo ? (urlObj.searchParams.get('asesora') || '') : alc.nombre;
      if (!asesora) { res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, asesora, clientes:[] })); return; }
      const mapaCat = await mapaCategorias();
      const b = await mcyBaseSQL();
      const par = b.params.concat([asesora]); const k = par.length;
      const r = await pool.query(`${b.sql}
        SELECT nombre, COALESCE(ciudad, ciudad_mcy) AS ciudad, telefono, 'mercately' AS fuente,
               provincia AS prov_tag, ciudad AS ciudad_tag, sector AS sector_tag FROM base
         WHERE fuente_asesora = 'mercately' AND UPPER(unaccent_simple(asesora)) = UPPER(unaccent_simple($${k}))
        UNION ALL
        SELECT p.nombre,
          (SELECT mc.ciudad FROM contifico_tel t JOIN mercately_clientes mc ON mc.tel_norm = t.tel_norm
            WHERE t.persona_id = p.id AND COALESCE(mc.ciudad,'') <> '' LIMIT 1) AS ciudad,
          p.telefonos AS telefono, 'contifico' AS fuente,
          et.provincia AS prov_tag, et.ciudad AS ciudad_tag, et.sector AS sector_tag
          FROM contifico_personas p
          LEFT JOIN LATERAL (SELECT e.provincia, e.ciudad, e.sector FROM contifico_tel t JOIN mercately_clientes mc ON mc.tel_norm = t.tel_norm
              JOIN mcy_etiquetas e ON e.cliente_id = mc.id WHERE t.persona_id = p.id AND e.ciudad IS NOT NULL LIMIT 1) et ON true
         WHERE UPPER(unaccent_simple($1::jsonb ->> cat_key(p.categoria))) = UPPER(unaccent_simple($${k}))`, par);
      // Sin repetir nombres (la misma clienta puede venir de los dos lados)
      const vistos = new Map();
      r.rows.forEach(x => {
        const nom = String(x.nombre || '').replace(/\s+/g,' ').trim(); if (!nom || nom === '—') return;
        const clave = nom.toUpperCase();
        const prev = vistos.get(clave);
        if (!prev) vistos.set(clave, { nombre: nom, ciudad: x.ciudad || '', fuente: x.fuente, provincia_tag: x.prov_tag || '', ciudad_tag: x.ciudad_tag || '', sector_tag: x.sector_tag || '' });
        else if (!prev.ciudad_tag && x.ciudad_tag) Object.assign(prev, { provincia_tag: x.prov_tag || '', ciudad_tag: x.ciudad_tag, sector_tag: x.sector_tag || '' });
      });
      const clientes = [...vistos.values()].sort((a,b2) => a.nombre.localeCompare(b2.nombre, 'es'));
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, asesora, clientes, hay_categorias: Object.keys(mapaCat).length > 0 }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  if (urlPath === '/api/mercately/clientes' && req.method === 'GET') {
    try {
      const alc = await mcyAlcance(req);
      const b = await mcyBaseSQL();
      const q = urlObj.searchParams;
      const cond = [], par = b.params.slice();
      const add = (sqlc, v) => { par.push(v); cond.push(sqlc.replace('?', '$' + par.length)); };
      mcyFiltroAsesora(alc, par, cond);
      if (q.get('asesora')) add('asesora = ?', q.get('asesora'));
      if (q.get('provincia')) {
        if (q.get('provincia') === 'SIN PROVINCIA') cond.push('provincia IS NULL'); else add('provincia = ?', q.get('provincia'));
      }
      // Ciudad: la etiquetada en la app; si no tiene, la que dice Mercately (texto libre,
      // por eso se busca contenida: "IBARRA - IMBABURA" también es Ibarra)
      if (q.get('ciudad')) {
        par.push(q.get('ciudad').trim()); const kc = par.length;
        cond.push(`(UPPER(unaccent_simple(ciudad)) = UPPER(unaccent_simple($${kc}))
          OR (ciudad IS NULL AND UPPER(unaccent_simple(ciudad_mcy)) LIKE '%' || UPPER(unaccent_simple($${kc})) || '%'))`);
      }
      if (q.get('sector')) add('UPPER(sector) = UPPER(?)', q.get('sector'));
      if (q.get('sin_etiqueta') === 'ciudad') cond.push('ciudad IS NULL');
      if (q.get('sin_etiqueta') === 'sector') cond.push("COALESCE(sector,'') = ''");
      if (q.get('q')) {
        par.push('%' + q.get('q').trim() + '%'); const k = par.length;
        const tn = telNorm(q.get('q')).replace(/\D/g,'');
        cond.push(`(nombre ILIKE $${k} OR email ILIKE $${k} OR id_number ILIKE $${k} OR nombre_ctf ILIKE $${k}` + (tn ? ` OR tel_norm LIKE '%${tn}%'` : '') + ')');
      }
      const where = cond.length ? 'WHERE ' + cond.join(' AND ') : '';
      const pagina = Math.max(1, parseInt(q.get('page')) || 1);
      const total = (await pool.query(`${b.sql} SELECT COUNT(*)::int n FROM base ${where}`, par)).rows[0].n;
      const r = await pool.query(`${b.sql} SELECT id, nombre, nombre_ctf, telefono, email, ciudad, ciudad_mcy, sector, provincia, prov_fuente,
          etiquetas, asesora, fuente_asesora, cat_ctf, ultima_interaccion FROM base ${where}
          ORDER BY provincia NULLS LAST, ciudad NULLS LAST, nombre LIMIT 100 OFFSET ${(pagina - 1) * 100}`, par);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, total, pagina, paginas: Math.ceil(total / 100), clientes: r.rows }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Categorías de Contifico → asesora (para la tarjeta del panel Mercately)
  if (urlPath === '/api/mercately/categorias' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const guardado = await mapaCategorias(true);
      const guardK = {}; Object.entries(guardado).forEach(([k,v]) => { guardK[catKey(k)] = v; });   // puede ser "(nadie)"
      const us = await usuariosParaCategorias();
      const r = await pool.query(`SELECT categoria, COUNT(*)::int n FROM contifico_personas WHERE categoria IS NOT NULL GROUP BY 1 ORDER BY 2 DESC`);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, usuarias: us.filter(u => u.activo !== false).map(u => u.nombre).concat(us.filter(u => u.activo === false).map(u => u.nombre)),
        categorias: r.rows.map(x => ({ categoria: x.categoria, clientas: x.n, guardada: guardK[catKey(x.categoria)] || '', sugerida: deducirAsesoraCategoria(x.categoria, us) || '' })) }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }
  // Guardar el enlace (se suma al mapa de categorías que ya usa Cartera asignada)
  if (urlPath === '/api/mercately/categorias' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const b = await bodyJSON(req);
      const raw = await getConfigApp('categorias_asesora', null);
      const mapa = raw ? JSON.parse(raw) : {};
      const actualK = {}; Object.keys(mapa).forEach(k => { actualK[catKey(k)] = k; });
      Object.entries(b.mapa || {}).forEach(([cat, ase]) => {
        const k = String(cat||'').trim().toUpperCase(); if (!k) return;
        const viejo = actualK[catKey(k)]; if (viejo && viejo !== k) delete mapa[viejo];
        const n = String(ase||'').trim();
        if (n) mapa[k] = n; else delete mapa[k];
      });
      await setConfigApp('categorias_asesora', JSON.stringify(mapa));
      res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true, mapa }));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Diagnóstico: qué categorías trajo Contifico y a qué asesora apunta cada una
  if (urlPath === '/api/mercately/diag-categorias' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const mapa = await mapaCategoriasKey();
      const r = await pool.query(`SELECT COALESCE(categoria,'(vacía)') AS categoria, COUNT(*)::int n FROM contifico_personas GROUP BY 1 ORDER BY 2 DESC LIMIT 60`);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, fichas: (await pool.query('SELECT COUNT(*)::int n FROM contifico_personas')).rows[0].n,
        categorias_en_contifico: r.rows.map(x => ({ ...x, asesora: mapa[catKey(x.categoria)] || '— sin enlazar —' })),
        mapa_de_la_app: await mapaCategorias() }, null, 2));
    } catch(e) { res.writeHead(500,{'Content-Type':'application/json'}); res.end(JSON.stringify({ok:false,error:e.message})); }
    return;
  }

  // Sincronizar las fichas de Contifico (la asignación buena)
  if (urlPath === '/api/mercately/sync-contifico' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    sincronizarPersonasContifico().catch(e => console.error(e));
    res.writeHead(200,{'Content-Type':'application/json'}); res.end(JSON.stringify({ ok:true }));
    return;
  }

  if (urlPath === '/api/mercately/metas' && req.method === 'GET') {
    res.writeHead(200, {'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok: true, metas: MERCATELY_METAS, actualizado_en: MERCATELY_METAS_TS }));
    return;
  }
  if (urlPath === '/api/mercately/metas' && req.method === 'POST') {
    try {
      const body = await bodyJSON(req);
      const nuevo = {};
      Object.keys(body).forEach(asesora => { nuevo[asesora] = parseInt(body[asesora]) || 0; });
      await guardarMercatelyMetasEnDB(nuevo);
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true, metas: MERCATELY_METAS }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: false, error: e.message }));
    }
    return;
  }

  // REGISTROS MENSUALES DE MERCATELY: acumulado total de clientes en Mercately a fin
  // de cada mes, por asesora. GET ?anio=2026 devuelve, además del acumulado, el "++"
  // (nuevos ese mes = acumulado actual - acumulado del mes anterior, consultando
  // diciembre del año previo si el mes es enero) y el DIF (++ menos la meta).
  // POST guarda/actualiza un registro puntual {asesora, anio, mes, cantidad=acumulado}.
  if (urlPath === '/api/mercately/registros' && req.method === 'GET') {
    try {
      const anio = parseInt(urlObj.searchParams.get('anio')) || new Date().getFullYear();
      // Se trae también diciembre del año anterior, necesario para calcular el "++" de enero.
      const r = await pool.query(
        'SELECT asesora, anio, mes, cantidad FROM mercately_registros WHERE anio=$1 OR (anio=$2 AND mes=12)',
        [anio, anio-1]
      );
      const porAsesoraMes = {}; // "asesora|anio|mes" -> acumulado
      r.rows.forEach(row => { porAsesoraMes[row.asesora+'|'+row.anio+'|'+row.mes] = row.cantidad; });

      const registros = r.rows.filter(row => row.anio===anio).map(row => {
        const mesAnteriorAnio = row.mes===1 ? anio-1 : anio;
        const mesAnteriorMes = row.mes===1 ? 12 : row.mes-1;
        const acumuladoAnterior = porAsesoraMes[row.asesora+'|'+mesAnteriorAnio+'|'+mesAnteriorMes];
        const nuevos = (acumuladoAnterior!==undefined) ? (row.cantidad - acumuladoAnterior) : null;
        const meta = MERCATELY_METAS[row.asesora] || 0;
        const dif = (nuevos!==null) ? (nuevos - meta) : null;
        return { asesora: row.asesora, anio: row.anio, mes: row.mes, acumulado: row.cantidad, nuevos, dif };
      });
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true, registros }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: false, error: e.message }));
    }
    return;
  }
  if (urlPath === '/api/mercately/registros' && req.method === 'POST') {
    try {
      const { asesora, anio, mes, cantidad } = await bodyJSON(req);
      if (!asesora || !anio || !mes) {
        res.writeHead(400, {'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok: false, error: 'Faltan asesora, anio o mes' }));
        return;
      }
      await pool.query(`
        INSERT INTO mercately_registros (asesora, anio, mes, cantidad, actualizado_at) VALUES ($1, $2, $3, $4, NOW())
        ON CONFLICT (asesora, anio, mes) DO UPDATE SET cantidad = $4, actualizado_at = NOW()
      `, [asesora, anio, mes, parseInt(cantidad)||0]);
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: false, error: e.message }));
    }
    return;
  }

  // METAS DEL KPI "CLIENTES NUEVOS" (contado automáticamente desde el Excel de
  // Personas de Contifico) — reemplaza al antiguo cálculo manual de "Base mes
  // anterior / Cerrar mes". Mismo patrón que /api/mercately/metas.
  if (urlPath === '/api/contifico-clientes/metas' && req.method === 'GET') {
    res.writeHead(200, {'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok: true, metas: CONTIFICO_CLIENTES_METAS, actualizado_en: CONTIFICO_CLIENTES_METAS_TS }));
    return;
  }
  if (urlPath === '/api/contifico-clientes/metas' && req.method === 'POST') {
    try {
      const body = await bodyJSON(req);
      const nuevo = {};
      Object.keys(body).forEach(asesora => { nuevo[asesora] = parseInt(body[asesora]) || 0; });
      await guardarContificoClientesMetasEnDB(nuevo);
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true, metas: CONTIFICO_CLIENTES_METAS }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: false, error: e.message }));
    }
    return;
  }

  // REGISTROS MENSUALES DEL KPI DE CLIENTES (Contifico): acumulado total de clientes
  // asignados a cada asesora a fin de cada mes (se llena automáticamente al subir el
  // Excel de Personas, ver /api/provincias/subir). Mismo cálculo de ++ /DIF que Mercately.
  if (urlPath === '/api/contifico-clientes/registros' && req.method === 'GET') {
    try {
      const anio = parseInt(urlObj.searchParams.get('anio')) || new Date().getFullYear();
      const r = await pool.query(
        'SELECT asesora, anio, mes, cantidad FROM contifico_clientes_registros WHERE anio=$1 OR (anio=$2 AND mes=12)',
        [anio, anio-1]
      );
      const porAsesoraMes = {};
      r.rows.forEach(row => { porAsesoraMes[row.asesora+'|'+row.anio+'|'+row.mes] = row.cantidad; });

      const registros = r.rows.filter(row => row.anio===anio).map(row => {
        const mesAnteriorAnio = row.mes===1 ? anio-1 : anio;
        const mesAnteriorMes = row.mes===1 ? 12 : row.mes-1;
        const acumuladoAnterior = porAsesoraMes[row.asesora+'|'+mesAnteriorAnio+'|'+mesAnteriorMes];
        const nuevos = (acumuladoAnterior!==undefined) ? (row.cantidad - acumuladoAnterior) : null;
        const meta = CONTIFICO_CLIENTES_METAS[row.asesora] || 0;
        const dif = (nuevos!==null) ? (nuevos - meta) : null;
        return { asesora: row.asesora, anio: row.anio, mes: row.mes, acumulado: row.cantidad, nuevos, dif };
      });
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true, registros }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: false, error: e.message }));
    }
    return;
  }
  // POST manual: permite ajustar un mes puntual a mano si hace falta corregir algo,
  // aparte de la actualización automática vía subida de Excel.
  if (urlPath === '/api/contifico-clientes/registros' && req.method === 'POST') {
    try {
      const { asesora, anio, mes, cantidad } = await bodyJSON(req);
      if (!asesora || !anio || !mes) {
        res.writeHead(400, {'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok: false, error: 'Faltan asesora, anio o mes' }));
        return;
      }
      await pool.query(`
        INSERT INTO contifico_clientes_registros (asesora, anio, mes, cantidad, actualizado_at) VALUES ($1, $2, $3, $4, NOW())
        ON CONFLICT (asesora, anio, mes) DO UPDATE SET cantidad = $4, actualizado_at = NOW()
      `, [asesora, anio, mes, parseInt(cantidad)||0]);
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: false, error: e.message }));
    }
    return;
  }

  // CASA ABIERTA: nombre de la estética registrada cada mes, por asesora (en el
  // servidor, no localStorage, para que se vea igual desde cualquier dispositivo).
  // GET ?anio=2026 devuelve el histórico del año completo (todas las asesoras).
  if (urlPath === '/api/casa-abierta/registros' && req.method === 'GET') {
    try {
      const anio = parseInt(urlObj.searchParams.get('anio')) || new Date().getFullYear();
      const r = await pool.query('SELECT asesora, anio, mes, nombre_estetica FROM casa_abierta_registros WHERE anio=$1', [anio]);
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true, registros: r.rows }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: false, error: e.message }));
    }
    return;
  }
  if (urlPath === '/api/casa-abierta/registros' && req.method === 'POST') {
    try {
      const { asesora, anio, mes, nombre_estetica } = await bodyJSON(req);
      if (!asesora || !anio || !mes || !nombre_estetica) {
        res.writeHead(400, {'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok: false, error: 'Faltan asesora, anio, mes o nombre_estetica' }));
        return;
      }
      await pool.query(`
        INSERT INTO casa_abierta_registros (asesora, anio, mes, nombre_estetica, actualizado_at) VALUES ($1, $2, $3, $4, NOW())
        ON CONFLICT (asesora, anio, mes) DO UPDATE SET nombre_estetica = $4, actualizado_at = NOW()
      `, [asesora, anio, mes, String(nombre_estetica).trim()]);
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: true }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok: false, error: e.message }));
    }
    return;
  }


  // CONSULTAR INVENTARIO POR MARCA: /api/inventario?marca=ZIAJA
  if (urlPath === '/api/inventario' && req.method === 'GET') {
    try {
      const marca = (urlObj.searchParams.get('marca')||'').toUpperCase().trim();
      if (!marca) {
        res.writeHead(400, {'Content-Type':'application/json'});
        res.end(JSON.stringify({ ok:false, error: 'Falta el parámetro marca' }));
        return;
      }
      const resultado = construirInventarioPorMarca(marca, {
        meses: parseInt(urlObj.searchParams.get('meses')) || 3,
        incluirMesActual: urlObj.searchParams.get('proyectar') === '1'
      });
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, marca, ...resultado }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error: e.message }));
    }
    return;
  }

  // DESCARGAR BACKUP DIRECTO (sin correo, ya que Railway bloquea SMTP en este plan)
  // Estado y disparo manual del backup a Drive
  // RESTAURAR desde un archivo de respaldo (.json o .json.gz). Destructivo.
  if (urlPath === '/api/backup/restaurar' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    try {
      const buf = await bodyBuffer(req);
      const archivo = parseMultipartFile(buf, req.headers['content-type']);
      if (!archivo) throw new Error('No se encontró el archivo (campo "file")');
      if (String(urlObj.searchParams.get('confirmar')||'').toUpperCase() !== 'RESTAURAR') {
        throw new Error('Falta la confirmación: hay que escribir RESTAURAR para continuar');
      }

      // Descomprimir si viene en .gz
      let crudo = archivo.buffer;
      if (crudo[0] === 0x1f && crudo[1] === 0x8b) {
        crudo = await new Promise((ok, err) => zlib.gunzip(crudo, (e,b) => e ? err(e) : ok(b)));
      }
      let datos;
      try { datos = JSON.parse(crudo.toString('utf8')); }
      catch(e) { throw new Error('El archivo no es un backup válido (no se pudo leer como JSON)'); }
      if (!datos.tablas) throw new Error('El archivo no tiene la estructura de un backup de esta app');

      // Red de seguridad: respaldar el estado ACTUAL antes de sobrescribirlo
      let seguridad = null;
      if (b2Configurado() || driveConfigurado()) {
        try { const r = await respaldarAutomatico(); seguridad = r.archivo || null; } catch(e) {}
      }

      const tablasParam = String(urlObj.searchParams.get('tablas')||'').split(',').map(x=>x.trim()).filter(Boolean);
      const informe = await restaurarBackup(datos, { tablas: tablasParam });

      console.log(`⚠️ RESTAURACIÓN completada: ${informe.filas} filas en ${informe.restauradas.length} tablas`);
      res.writeHead(200,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, generado_en: datos.generado_en || null, respaldo_previo: seguridad, ...informe }));
    } catch(e) {
      res.writeHead(400,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error: e.message }));
    }
    return;
  }

  if (urlPath === '/api/backup/nube' && req.method === 'GET') {
    if (bloquearSiNoAdmin(req, res)) return;
    res.writeHead(200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok:true,
      destino: b2Configurado() ? 'Backblaze B2' : (driveConfigurado() ? 'Google Drive' : null),
      configurado: b2Configurado() || driveConfigurado(),
      conservar: b2Configurado() ? B2_CONSERVAR : GD_CONSERVAR, ...BACKUP_ESTADO }));
    return;
  }
  if (urlPath === '/api/backup/nube' && req.method === 'POST') {
    if (bloquearSiNoAdmin(req, res)) return;
    if (!b2Configurado() && !driveConfigurado()) {
      res.writeHead(400,{'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error:'No hay destino configurado. Faltan las variables B2_KEY_ID y B2_APP_KEY en Railway.' }));
      return;
    }
    const r = await respaldarAutomatico();
    res.writeHead(r.error?500:200,{'Content-Type':'application/json'});
    res.end(JSON.stringify({ ok: !r.error, ...r }));
    return;
  }

  if (urlPath === '/api/backup/descargar' && req.method === 'GET') {
    try {
      const backup = await generarBackupCompleto();
      const json = JSON.stringify(backup);
      const fechaStr = fmtDateEC(nowEC()).split('/').join('-');
      await registrarDescargaBackup();
      res.writeHead(200, {
        'Content-Type': 'application/json',
        'Content-Disposition': `attachment; filename="backup_cosetika_${fechaStr}.json"`
      });
      res.end(json);
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error: e.message }));
    }
    return;
  }

  // ESTADO DEL BACKUP: cuándo fue la última descarga y si ya toca hacer una nueva
  if (urlPath === '/api/backup/estado' && req.method === 'GET') {
    try {
      const estado = await obtenerEstadoBackup();
      res.writeHead(200, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:true, ...estado }));
    } catch(e) {
      res.writeHead(500, {'Content-Type':'application/json'});
      res.end(JSON.stringify({ ok:false, error: e.message }));
    }
    return;
  }

  // STATIC FILES

  let filePath = urlPath==='/' ? path.join(__dirname,'index.html')
    : urlPath==='/login' ? path.join(__dirname,'login.html')
    : urlPath==='/bot' ? path.join(__dirname,'bot.html')
    : urlPath==='/sofia.jpg' ? path.join(__dirname,'sofia.jpg')
    : path.join(__dirname, urlPath);

  if (fs.existsSync(filePath) && fs.statSync(filePath).isFile()) {
    const ext = path.extname(filePath);
    const headers = {'Content-Type': MIME[ext]||'text/plain'};
    // HTML siempre fresco — evita que el navegador sirva versiones viejas tras un deploy
    if(ext === '.html' || ext === '.js') headers['Cache-Control'] = 'no-cache, must-revalidate';
    res.writeHead(200, headers);
    fs.createReadStream(filePath).pipe(res);
  } else {
    res.writeHead(200,{'Content-Type':'text/html','Cache-Control':'no-cache, must-revalidate'});
    fs.createReadStream(path.join(__dirname,'index.html')).pipe(res);
  }
});

server.listen(PORT,'0.0.0.0',()=>console.log(`Cosétika Dashboard running on port ${PORT}`));
