/**
 * PERSO: el comedor del personal de Vik JI.
 * Cada empleado avisa desde el celular qué va a comer cada día en el almuerzo y/o la cena
 * (plato común o vegetariano) o que no va a comer, y la cocina ve las cantidades por día, comida y hotel.
 * Todo se guarda en la planilla "PERSO - Comedor del personal Vik JI".
 * Se publica como app web que se ejecuta con la cuenta del responsable, así nadie necesita acceso a la planilla.
 */
const ID_PLANILLA = '1WyCP46l9c8nNuLiJHpe_bXIlMAXxNuMXZoQoRRRmt1c';
const HOJA_AJUSTES = 'Ajustes';
const HOJA_MENU = 'Menú';
const HOJA_PEDIDOS = 'Pedidos';
const HOJA_PERSONAL = 'Personal';
const HOJA_OPINIONES = 'Opiniones';
const HOJA_ENVIOS = 'Envíos';
// Ajustes, desde la fila 12: Propiedad | Correo del chef (uno o varios, separados por coma)
const FILA_CHEFS_DESDE = 12, FILA_CHEFS_HASTA = 17;
// Ajustes, costos y compras: B20 costo común | B21 costo vegetariano | B22 costo sin TACC | B23 costo postre (fruta)
// | B24 margen de compra (%) | B25 correos administración | B26 correos gerencia general | B27 correos compras
const CELDA_COSTO_COMUN = 'B20', CELDA_COSTO_VEG = 'B21', CELDA_COSTO_TACC = 'B22', CELDA_COSTO_POSTRE = 'B23', CELDA_MARGEN = 'B24';
const CELDA_CORREOS_ADMIN = 'B25', CELDA_CORREOS_GERENCIA = 'B26', CELDA_CORREOS_COMPRAS = 'B27';
const HOJA_COSTOS = 'Costos', HOJA_COMPRAS = 'Compras';
const DIAS_COMPRA = 14; // la lista de compras cubre dos semanas, de lunes a domingo de la semana siguiente
const ZONA = 'America/Montevideo';

// Ajustes: B4 hora de cierre (del día anterior) | B5 hoteles | B6 sectores | B7 cierre semanal | B8 clave de la cocina
// | B9 hora de cierre de la cena (del mismo día; vacío = igual que el almuerzo)
const CELDA_HORA = 'B4', CELDA_HOTELES = 'B5', CELDA_SECTORES = 'B6', CELDA_SEMANAL = 'B7', CELDA_CLAVE = 'B8', CELDA_HORA_CENA = 'B9';
// Menú, desde la fila 4: Fecha | Día | Plato común | Plato vegetariano | Sin TACC | Postre (no se usa: siempre fruta de estación) | Ingredientes común | Ingredientes vegetariano
// | (I a N: conteos del almuerzo) | O Cena común | P Cena vegetariana | Q Cena sin TACC | (R a V: conteos de la cena)
const FILA_MENU_DESDE = 4, FILA_MENU_HASTA = 40;
// Pedidos: Fecha | Día | Nombre | Celular | Plato | Restricciones | Detalle | Elegido el | Actualizado el | Hotel | Sector | Comida
const COLUMNAS_PEDIDOS = 12;
// Personal: Celular | WhatsApp | Nombre | Hotel | Sector | Recibe el menú | Restricciones | Detalle | Se registró el | Actualizado el | Comidas
const COLUMNAS_PERSONAL = 11;
// Opiniones: Fecha | Nombre | Celular | Tema | Comentario | Leída | Hotel
const COLUMNAS_OPINIONES = 7;

const PLATOS = ['Común', 'Vegetariano'];
const COMIDAS = ['Almuerzo', 'Cena'];
const POSTRE = 'Fruta de estación'; // El postre es siempre fruta de estación, en el almuerzo y en la cena.
const CANCELADO = 'Cancelado';
const RESTRICCIONES = ['Celíaco (sin TACC)', 'Vegano', 'Sin lactosa', 'Diabetes (sin azúcar)', 'Bajo en sal', 'Alergia', 'Otra'];
const PIDEN_DETALLE = ['Alergia', 'Otra'];
const TEMAS_OPINION = ['La comida', 'Las porciones', 'El horario', 'La app', 'Otra cosa'];

/** La comida de un pedido: las filas sin dato son del almuerzo. */
function comidaDe_(v) { return String(v || '').trim() === 'Cena' ? 'Cena' : 'Almuerzo'; }
/** Comidas que hace una persona, a partir del texto de Personal (vacío = solo almuerzo). */
function comidasDe_(v) { const l = lista_(v).filter(function (c) { return COMIDAS.indexOf(c) > -1; }); return l.length ? l : ['Almuerzo']; }

function doGet() {
  return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;font-size:18px;padding:24px">PERSO se usa desde la app: <a href="https://vikretreats.github.io/perso/" target="_top">abrir PERSO</a>.</p>')
    .setTitle('PERSO · Vik JI');
}

function hoja_(nombre) {
  const h = SpreadsheetApp.openById(ID_PLANILLA).getSheetByName(nombre);
  if (!h) throw new Error('No encuentro la hoja "' + nombre + '" en la planilla.');
  return h;
}

function ahora_() { return "'" + Utilities.formatDate(new Date(), ZONA, 'dd/MM/yyyy HH:mm'); }
function soloNumeros_(t) { return String(t || '').replace(/\D/g, ''); }

/** Evita que un texto escrito por alguien se tome como fórmula en la planilla. */
function texto_(t, largo) {
  t = String(t == null ? '' : t).replace(/\s+/g, ' ').trim().slice(0, largo);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

/** Pasa una fecha de la planilla (fecha o texto dd/mm/aaaa) a texto dd/mm/aaaa. */
function fechaTexto_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ZONA, 'dd/MM/yyyy');
  const m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? ('0' + m[1]).slice(-2) + '/' + ('0' + m[2]).slice(-2) + '/' + m[3] : '';
}

/** Celular uruguayo (099 123 456) al formato de WhatsApp (59899123456). */
function whatsapp_(cel) {
  cel = soloNumeros_(cel);
  if (/^598\d{8}$/.test(cel)) return cel;
  if (/^09\d{7}$/.test(cel)) return '598' + cel.slice(1);
  if (/^9\d{7}$/.test(cel)) return '598' + cel;
  return cel;
}

function lista_(t) { return String(t || '').split(',').map(function (x) { return x.trim(); }).filter(function (x) { return x; }); }

function ajustes_() {
  const a = hoja_(HOJA_AJUSTES);
  const h = Number(a.getRange(CELDA_HORA).getValue());
  const s = Number(a.getRange(CELDA_SEMANAL).getValue());
  const hcTexto = String(a.getRange(CELDA_HORA_CENA).getValue()).trim();
  const hc = Number(hcTexto);
  return {
    horaCena: (hcTexto !== '' && isFinite(hc) && hc >= 0 && hc <= 23) ? Math.floor(hc) : null,
    hora: (isFinite(h) && h >= 0 && h <= 23) ? Math.floor(h) : 18,
    hoteles: lista_(a.getRange(CELDA_HOTELES).getValue()),
    sectores: lista_(a.getRange(CELDA_SECTORES).getValue()),
    semanal: (isFinite(s) && s >= 1 && s <= 7) ? Math.floor(s) : 0
  };
}

/** El día se cierra el día anterior a la hora de cierre; con cierre semanal, ese día de la semana anterior si es antes. */
function cierre_(fecha, hora, semanal) {
  const p = fecha.split('/');
  const d = new Date(Number(p[2]), Number(p[1]) - 1, Number(p[0]));
  let c = new Date(d.getFullYear(), d.getMonth(), d.getDate() - 1, hora, 0, 0);
  if (semanal) {
    const desdeLunes = (d.getDay() + 6) % 7;
    const cs = new Date(d.getFullYear(), d.getMonth(), d.getDate() - desdeLunes - 7 + (semanal - 1), hora, 0, 0);
    if (cs.getTime() < c.getTime()) c = cs;
  }
  return c;
}

/** La cena cierra el mismo día a la hora de B9; si B9 está vacía, igual que el almuerzo. */
function cierreCena_(fecha, aj) {
  if (aj.horaCena === null) return cierre_(fecha, aj.hora, aj.semanal);
  const p = fecha.split('/');
  let c = new Date(Number(p[2]), Number(p[1]) - 1, Number(p[0]), aj.horaCena, 0, 0);
  if (aj.semanal) { const cs = cierre_(fecha, aj.hora, aj.semanal); if (cs.getTime() < c.getTime()) c = cs; }
  return c;
}

function leerMenu_(aj) {
  aj = aj || ajustes_();
  const filas = hoja_(HOJA_MENU).getRange(FILA_MENU_DESDE, 1, FILA_MENU_HASTA - FILA_MENU_DESDE + 1, 17).getValues();
  const ahora = new Date();
  const dias = [];
  const t = function (v) { return String(v == null ? '' : v).trim(); };
  const armar = function (c, x) {
    x.cerrado = ahora.getTime() >= c.getTime();
    x.cierra = Utilities.formatDate(c, ZONA, 'dd/MM') + ' a las ' + Utilities.formatDate(c, ZONA, 'HH:mm');
    return x;
  };
  filas.forEach(function (f) {
    const fecha = fechaTexto_(f[0]);
    if (!fecha) return;
    const comidas = {};
    if (t(f[2]) || t(f[3])) comidas.Almuerzo = armar(cierre_(fecha, aj.hora, aj.semanal), { comun: t(f[2]), vegetariano: t(f[3]), sinTacc: t(f[4]), postre: POSTRE, ingComun: t(f[6]), ingVegetariano: t(f[7]) });
    if (t(f[14]) || t(f[15])) comidas.Cena = armar(cierreCena_(fecha, aj), { comun: t(f[14]), vegetariano: t(f[15]), sinTacc: t(f[16]), postre: POSTRE, ingComun: '', ingVegetariano: '' });
    if (!comidas.Almuerzo && !comidas.Cena) return;
    dias.push({ fecha: fecha, dia: t(f[1]), comidas: comidas, cerrado: (!comidas.Almuerzo || comidas.Almuerzo.cerrado) && (!comidas.Cena || comidas.Cena.cerrado) });
  });
  return { dias: dias, hora: ('0' + aj.hora).slice(-2) + ':00', horaCena: aj.horaCena === null ? '' : ('0' + aj.horaCena).slice(-2) + ':00', semanal: aj.semanal };
}

function validarPersona_(datos) {
  const nombre = texto_(datos.nombre, 80);
  const cel = soloNumeros_(datos.celular);
  if (nombre.replace(/[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ]/g, '').length < 3) throw new Error('Escribí tu nombre y apellido.');
  if (cel.length < 8 || cel.length > 15) throw new Error('El celular tiene que tener entre 8 y 15 números, por ejemplo 099123456.');
  return { nombre: nombre, cel: cel };
}

function validarRestricciones_(datos) {
  const restr = (Array.isArray(datos.restricciones) ? datos.restricciones : []).filter(function (r) { return RESTRICCIONES.indexOf(r) > -1; });
  const pide = restr.some(function (r) { return PIDEN_DETALLE.indexOf(r) > -1; });
  const detalle = texto_(datos.detalle, 200);
  if (pide && !detalle) throw new Error('Contanos a qué sos alérgico o cuál es la otra restricción.');
  return { texto: restr.join(', '), detalle: pide ? detalle : '' };
}

/** Hotel y sector: el hotel tiene que ser uno de la lista; el sector, de la lista o escrito (Otro). */
function validarLugar_(datos, aj) {
  const hotel = String(datos.hotel || '').trim();
  if (aj.hoteles.indexOf(hotel) < 0) throw new Error('Elegí dónde trabajás.');
  const sector = texto_(datos.sector, 60);
  if (sector.replace(/[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ]/g, '').length < 2) throw new Error('Elegí tu sector.');
  return { hotel: hotel, sector: sector };
}

function validarComidas_(datos) {
  const l = (Array.isArray(datos.comidas) ? datos.comidas : []).filter(function (c) { return COMIDAS.indexOf(c) > -1; });
  if (!l.length) throw new Error('Elegí si comés almuerzo, cena o las dos.');
  return COMIDAS.filter(function (c) { return l.indexOf(c) > -1; });
}

/** Busca a una persona en Personal. Devuelve { fila, valores } o null. */
function buscarPersona_(cel) {
  const hoja = hoja_(HOJA_PERSONAL);
  const ultima = hoja.getLastRow();
  if (ultima < 2) return null;
  const filas = hoja.getRange(2, 1, ultima - 1, COLUMNAS_PERSONAL).getValues();
  for (let i = 0; i < filas.length; i++) if (soloNumeros_(filas[i][0]) === cel) return { fila: i + 2, valores: filas[i] };
  return null;
}

/** Crea o actualiza a la persona en Personal. Hay que llamarla con el candado tomado. */
function guardarPersona_(p, cambios) {
  const hoja = hoja_(HOJA_PERSONAL);
  const actual = buscarPersona_(p.cel);
  const v = actual ? actual.valores : null;
  const val = function (clave, i, porDefecto) { return cambios[clave] === undefined ? (v ? v[i] : porDefecto) : cambios[clave]; };
  const alta = v ? "'" + (v[8] instanceof Date ? Utilities.formatDate(v[8], ZONA, 'dd/MM/yyyy HH:mm') : String(v[8])) : ahora_();
  const fila = ["'" + p.cel, "'" + whatsapp_(p.cel), p.nombre, val('hotel', 3, ''), val('sector', 4, ''),
    cambios.acepta === undefined ? (v ? v[5] : 'No') : (cambios.acepta ? 'Sí' : 'No'),
    val('restricciones', 6, ''), val('detalle', 7, ''), alta, ahora_(), cambios.comidas ? cambios.comidas.join(', ') : (v ? v[10] : 'Almuerzo')];
  if (actual) {
    hoja.getRange(actual.fila, 1, 1, COLUMNAS_PERSONAL).setValues([fila]);
  } else {
    const ultima = hoja.getLastRow();
    if (ultima + 1 > hoja.getMaxRows()) hoja.insertRowsAfter(hoja.getMaxRows(), 500);
    hoja.getRange(ultima + 1, 1, 1, COLUMNAS_PERSONAL).setValues([fila]);
  }
  return { nuevo: !actual, hotel: fila[3], sector: fila[4], comidas: comidasDe_(fila[10]) };
}

/** Pasa nombre, restricciones, hotel y sector a los pedidos de los días que siguen abiertos. */
function actualizarPedidosAbiertos_(p, r, lugar, aj) {
  const abiertos = {};
  leerMenu_(aj).dias.forEach(function (d) { Object.keys(d.comidas).forEach(function (c) { if (!d.comidas[c].cerrado) abiertos[d.fecha + '|' + c] = true; }); });
  const pedidos = hoja_(HOJA_PEDIDOS);
  const ultima = pedidos.getLastRow();
  if (ultima < 2) return;
  pedidos.getRange(2, 1, ultima - 1, COLUMNAS_PEDIDOS).getValues().forEach(function (f, i) {
    if (soloNumeros_(f[3]) === p.cel && abiertos[fechaTexto_(f[0]) + '|' + comidaDe_(f[11])]) {
      pedidos.getRange(i + 2, 3, 1, 5).setValues([[p.nombre, "'" + p.cel, f[4], r.texto, r.detalle]]);
      pedidos.getRange(i + 2, 10, 1, 2).setValues([[lugar.hotel, lugar.sector]]);
    }
  });
}

/** Alta o cambio de datos de un empleado. datos = { nombre, celular, hotel, sector, comidas, acepta, restricciones, detalle } */
function registrarPersona(datos) {
  datos = datos || {};
  const p = validarPersona_(datos);
  const aj = ajustes_();
  const lugar = validarLugar_(datos, aj);
  const r = validarRestricciones_(datos);
  const comidas = validarComidas_(datos);
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  let res;
  try {
    res = guardarPersona_(p, { hotel: lugar.hotel, sector: lugar.sector, comidas: comidas, acepta: datos.acepta === true, restricciones: r.texto, detalle: r.detalle });
    actualizarPedidosAbiertos_(p, r, lugar, aj);
    SpreadsheetApp.flush();
  } finally {
    candado.releaseLock();
  }
  return { nuevo: res.nuevo };
}

/** El menú de los próximos días, las listas de hoteles y sectores y, si llega un celular, lo que ya eligió esa persona. */
function obtenerMenu(celular) {
  const aj = ajustes_();
  const datos = leerMenu_(aj);
  datos.hoteles = aj.hoteles;
  datos.sectores = aj.sectores;
  datos.elegidos = {};
  const cel = soloNumeros_(celular);
  if (cel.length >= 8) {
    const pedidos = hoja_(HOJA_PEDIDOS);
    if (pedidos.getLastRow() > 1) {
      const fechas = datos.dias.map(function (d) { return d.fecha; });
      pedidos.getRange(2, 1, pedidos.getLastRow() - 1, COLUMNAS_PEDIDOS).getValues().forEach(function (f) {
        const fecha = fechaTexto_(f[0]);
        if (soloNumeros_(f[3]) === cel && fechas.indexOf(fecha) > -1) {
          if (!datos.elegidos[fecha]) datos.elegidos[fecha] = {};
          datos.elegidos[fecha][comidaDe_(f[11])] = String(f[4]);
        }
      });
    }
  }
  return datos;
}

/**
 * Guarda lo que eligió la persona para uno o más días abiertos.
 * datos = { nombre, celular, hotel, sector, restricciones, detalle, elecciones: [{ fecha, comida, plato }] }
 */
function guardarSemana(datos) {
  datos = datos || {};
  const p = validarPersona_(datos);
  const aj = ajustes_();
  const r = validarRestricciones_(datos);
  const menu = leerMenu_(aj);
  const porFecha = {};
  menu.dias.forEach(function (d) { porFecha[d.fecha] = d; });
  const elecciones = (Array.isArray(datos.elecciones) ? datos.elecciones : []).map(function (e) {
    return e ? { fecha: String(e.fecha || ''), comida: comidaDe_(e.comida), plato: e.plato } : null;
  }).filter(function (e) {
    const d = e && porFecha[e.fecha], c = d && d.comidas[e.comida];
    return c && !c.cerrado && PLATOS.indexOf(e.plato) > -1;
  });
  if (!elecciones.length) throw new Error('Ese día ya cerró o no está en el menú.');
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  try {
    const persona = buscarPersona_(p.cel);
    let lugar = persona ? { hotel: String(persona.valores[3] || ''), sector: String(persona.valores[4] || '') } : { hotel: '', sector: '' };
    if (datos.hotel !== undefined) lugar = validarLugar_(datos, aj);
    const pedidos = hoja_(HOJA_PEDIDOS);
    const ultima = pedidos.getLastRow();
    const indice = {};
    if (ultima > 1) pedidos.getRange(2, 1, ultima - 1, COLUMNAS_PEDIDOS).getValues().forEach(function (f, i) { indice[fechaTexto_(f[0]) + '|' + soloNumeros_(f[3]) + '|' + comidaDe_(f[11])] = i + 2; });
    const nuevas = [];
    elecciones.forEach(function (e) {
      const fila = indice[e.fecha + '|' + p.cel + '|' + e.comida];
      if (fila) {
        pedidos.getRange(fila, 3, 1, 5).setValues([[p.nombre, "'" + p.cel, e.plato, r.texto, r.detalle]]);
        pedidos.getRange(fila, 9).setValue(ahora_());
        pedidos.getRange(fila, 10, 1, 2).setValues([[lugar.hotel, lugar.sector]]);
      } else {
        nuevas.push(["'" + e.fecha, porFecha[e.fecha].dia, p.nombre, "'" + p.cel, e.plato, r.texto, r.detalle, ahora_(), ahora_(), lugar.hotel, lugar.sector, e.comida]);
      }
    });
    if (nuevas.length) {
      if (ultima + nuevas.length > pedidos.getMaxRows()) pedidos.insertRowsAfter(pedidos.getMaxRows(), nuevas.length + 500);
      pedidos.getRange(ultima + 1, 1, nuevas.length, COLUMNAS_PEDIDOS).setValues(nuevas);
    }
    if (!persona && datos.hotel !== undefined) guardarPersona_(p, { hotel: lugar.hotel, sector: lugar.sector, restricciones: r.texto, detalle: r.detalle });
    SpreadsheetApp.flush();
  } finally {
    candado.releaseLock();
  }
  return { guardados: elecciones.map(function (e) { return { fecha: e.fecha, comida: e.comida, plato: e.plato }; }) };
}

/** "No voy": deja esa comida del día como Cancelado, así la cocina lo descuenta. datos = { nombre, celular, fecha, comida } */
function cancelarDia(datos) {
  datos = datos || {};
  const p = validarPersona_(datos);
  const aj = ajustes_();
  const comida = comidaDe_(datos.comida);
  const d = leerMenu_(aj).dias.filter(function (x) { return x.fecha === String(datos.fecha || ''); })[0];
  const cm = d && d.comidas[comida];
  if (!cm) throw new Error('No encuentro ese día en el menú.');
  if (cm.cerrado) throw new Error('Ya cerró. Se podía avisar hasta el ' + cm.cierra + '.');
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  try {
    const pedidos = hoja_(HOJA_PEDIDOS);
    const ultima = pedidos.getLastRow();
    let fila = 0;
    if (ultima > 1) pedidos.getRange(2, 1, ultima - 1, COLUMNAS_PEDIDOS).getValues().forEach(function (f, i) {
      if (!fila && fechaTexto_(f[0]) === d.fecha && soloNumeros_(f[3]) === p.cel && comidaDe_(f[11]) === comida) fila = i + 2;
    });
    if (fila) {
      pedidos.getRange(fila, 5).setValue(CANCELADO);
      pedidos.getRange(fila, 9).setValue(ahora_());
    } else {
      const persona = buscarPersona_(p.cel);
      if (ultima + 1 > pedidos.getMaxRows()) pedidos.insertRowsAfter(pedidos.getMaxRows(), 500);
      pedidos.getRange(ultima + 1, 1, 1, COLUMNAS_PEDIDOS).setValues([["'" + d.fecha, d.dia, p.nombre, "'" + p.cel, CANCELADO, '', '', ahora_(), ahora_(),
        persona ? persona.valores[3] : '', persona ? persona.valores[4] : '', comida]]);
    }
    SpreadsheetApp.flush();
  } finally {
    candado.releaseLock();
  }
  return { fecha: d.fecha, comida: comida, plato: CANCELADO };
}

/** Opinión o sugerencia. datos = { nombre, celular, tema, texto } */
function guardarOpinion(datos) {
  datos = datos || {};
  const p = validarPersona_(datos);
  const tema = TEMAS_OPINION.indexOf(datos.tema) > -1 ? datos.tema : 'Otra cosa';
  const texto = texto_(datos.texto, 600);
  if (texto.replace(/[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9]/g, '').length < 3) throw new Error('Escribí tu comentario antes de enviar.');
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  try {
    const hoja = hoja_(HOJA_OPINIONES);
    const ultima = hoja.getLastRow();
    const hoy = Utilities.formatDate(new Date(), ZONA, 'dd/MM/yyyy');
    if (ultima > 1) {
      const desde = Math.max(2, ultima - 300);
      const n = hoja.getRange(desde, 1, ultima - desde + 1, 3).getDisplayValues().filter(function (f) {
        return String(f[0]).indexOf(hoy) === 0 && soloNumeros_(f[2]) === p.cel;
      }).length;
      if (n >= 5) throw new Error('Ya mandaste varias opiniones hoy. ¡Gracias! Probá de nuevo mañana.');
    }
    const persona = buscarPersona_(p.cel);
    if (ultima + 1 > hoja.getMaxRows()) hoja.insertRowsAfter(hoja.getMaxRows(), 500);
    hoja.getRange(ultima + 1, 1, 1, COLUMNAS_OPINIONES).setValues([[ahora_(), p.nombre, "'" + p.cel, tema, texto, 'No', persona ? persona.valores[3] : '']]);
    SpreadsheetApp.flush();
  } finally {
    candado.releaseLock();
  }
  return { ok: true };
}

/* ---------- Pantalla de la cocina (pide la clave de Ajustes B8) ---------- */

function revisarClave_(clave) {
  const cache = CacheService.getScriptCache();
  const fallos = Number(cache.get('fallos_cocina') || 0);
  if (fallos >= 8) throw new Error('Demasiados intentos con la clave equivocada. Esperá 15 minutos.');
  const buena = String(hoja_(HOJA_AJUSTES).getRange(CELDA_CLAVE).getDisplayValue()).trim();
  if (!buena || buena.length < 4) throw new Error('Falta poner la clave de la cocina en la hoja Ajustes (celda B8, al menos 4 caracteres).');
  if (String(clave || '').trim() !== buena) {
    cache.put('fallos_cocina', String(fallos + 1), 900);
    throw new Error('Clave equivocada.');
  }
}

/** Todo lo que necesita la cocina: cantidades por día y por hotel, especiales, sin elegir y mensajes. */
function cocinaDatos(clave) {
  revisarClave_(clave);
  const aj = ajustes_();
  const menu = leerMenu_(aj);
  const hoteles = aj.hoteles.slice();
  // Personal anotado por hotel y por comida (según lo que marcó cada uno: almuerzo, cena o las dos)
  const anotados = { Almuerzo: {}, Cena: {} }, total = { Almuerzo: 0, Cena: 0 };
  const sumarHotel = function (h) { if (hoteles.indexOf(h) < 0) hoteles.push(h); COMIDAS.forEach(function (c) { if (anotados[c][h] === undefined) anotados[c][h] = 0; }); };
  hoteles.forEach(sumarHotel);
  const per = hoja_(HOJA_PERSONAL);
  if (per.getLastRow() > 1) per.getRange(2, 1, per.getLastRow() - 1, COLUMNAS_PERSONAL).getValues().forEach(function (f) {
    if (!soloNumeros_(f[0])) return;
    const h = String(f[3] || '') || 'Sin hotel';
    sumarHotel(h);
    comidasDe_(f[10]).forEach(function (c) { anotados[c][h]++; total[c]++; });
  });
  const vacio = function () { return { comun: 0, veg: 0, celiacos: 0, cancelados: 0 }; };
  const porFecha = {};
  const dias = menu.dias.map(function (d) {
    const x = { fecha: d.fecha, dia: d.dia, comidas: {} };
    Object.keys(d.comidas).forEach(function (c) {
      const m = d.comidas[c];
      x.comidas[c] = { comun: m.comun, vegetariano: m.vegetariano, sinTacc: m.sinTacc, postre: m.postre, cerrado: m.cerrado, cierra: m.cierra, porHotel: {}, especiales: [] };
      hoteles.forEach(function (h) { x.comidas[c].porHotel[h] = vacio(); });
    });
    porFecha[d.fecha] = x;
    return x;
  });
  const ped = hoja_(HOJA_PEDIDOS);
  if (ped.getLastRow() > 1) ped.getRange(2, 1, ped.getLastRow() - 1, COLUMNAS_PEDIDOS).getValues().forEach(function (f) {
    const d = porFecha[fechaTexto_(f[0])];
    const m = d && d.comidas[comidaDe_(f[11])];
    if (!m) return;
    const h = String(f[9] || '') || 'Sin hotel';
    if (!m.porHotel[h]) { m.porHotel[h] = vacio(); sumarHotel(h); }
    const c = m.porHotel[h];
    if (f[4] === CANCELADO) { c.cancelados++; return; }
    if (f[4] === 'Vegetariano') c.veg++; else c.comun++;
    const r = String(f[5] || '');
    if (r.indexOf('Celíaco') > -1) c.celiacos++;
    if (r) m.especiales.push({ nombre: String(f[2]), hotel: h, sector: String(f[10] || ''), plato: String(f[4]), restricciones: r, detalle: String(f[6] || '') });
  });
  dias.forEach(function (d) { Object.keys(d.comidas).forEach(function (c) { d.comidas[c].especiales.sort(function (a, b) { return a.hotel.localeCompare(b.hotel) || a.nombre.localeCompare(b.nombre); }); }); });
  return { dias: dias, hoteles: hoteles, anotados: anotados, totalAnotados: total, hora: menu.hora, horaCena: menu.horaCena, mensajes: leerOpiniones_(), actualizado: Utilities.formatDate(new Date(), ZONA, 'dd/MM/yyyy HH:mm') };
}

function leerOpiniones_() {
  const hoja = hoja_(HOJA_OPINIONES);
  const lista = [];
  if (hoja.getLastRow() > 1) {
    const ultima = hoja.getLastRow(), desde = Math.max(2, ultima - 199);
    hoja.getRange(desde, 1, ultima - desde + 1, COLUMNAS_OPINIONES).getDisplayValues().forEach(function (f, i) {
      if (!String(f[4]).trim()) return;
      const l = String(f[5]).trim().toLowerCase();
      lista.push({ fila: desde + i, fecha: f[0], nombre: f[1], celular: f[2], tema: f[3], texto: f[4], hotel: f[6], wa: whatsapp_(f[2]), leida: l === 'sí' || l === 'si' });
    });
  }
  lista.reverse();
  return { lista: lista, sinLeer: lista.filter(function (o) { return !o.leida; }).length };
}

function marcarMensaje(clave, fila, leida) {
  revisarClave_(clave);
  fila = Number(fila);
  const hoja = hoja_(HOJA_OPINIONES);
  if (!(fila >= 2 && fila <= hoja.getLastRow())) throw new Error('No encuentro ese mensaje.');
  hoja.getRange(fila, 6).setValue(leida === false ? 'No' : 'Sí');
  return leerOpiniones_();
}

function marcarTodosLeidos(clave) {
  revisarClave_(clave);
  const hoja = hoja_(HOJA_OPINIONES);
  const ultima = hoja.getLastRow();
  if (ultima >= 2) {
    const v = hoja.getRange(2, 5, ultima - 1, 2).getDisplayValues().map(function (f) { return [String(f[0]).trim() ? 'Sí' : f[1]]; });
    hoja.getRange(2, 6, ultima - 1, 1).setValues(v);
  }
  return leerOpiniones_();
}

/* ---------- Resumen por correo al chef de cada propiedad ---------- */

/** Correos de los chefs por propiedad, de Ajustes (desde la fila 12). */
function correosChefs_() {
  const filas = hoja_(HOJA_AJUSTES).getRange(FILA_CHEFS_DESDE, 1, FILA_CHEFS_HASTA - FILA_CHEFS_DESDE + 1, 2).getDisplayValues();
  const m = {};
  filas.forEach(function (f) {
    const prop = String(f[0]).trim();
    const correos = lista_(f[1]).filter(function (c) { return /^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$/.test(c); });
    if (prop && correos.length) m[prop] = correos;
  });
  return m;
}

function esc_(t) { return String(t == null ? '' : t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

/** Arma el resumen de una comida de un día para una propiedad. */
function armarResumen_(d, comida, prop, pedidos, personal) {
  const m = d.comidas[comida];
  const r = { comun: [], veg: [], no: [], sinAvisar: [], especiales: [] };
  const avisaron = {};
  pedidos.forEach(function (f) {
    if (fechaTexto_(f[0]) !== d.fecha || comidaDe_(f[11]) !== comida || String(f[9] || '') !== prop) return;
    avisaron[soloNumeros_(f[3])] = true;
    const p = { nombre: String(f[2]), sector: String(f[10] || ''), plato: String(f[4]), restricciones: String(f[5] || ''), detalle: String(f[6] || '') };
    if (p.plato === CANCELADO) { r.no.push(p); return; }
    (p.plato === 'Vegetariano' ? r.veg : r.comun).push(p);
    if (p.restricciones) r.especiales.push(p);
  });
  personal.forEach(function (f) {
    const cel = soloNumeros_(f[0]);
    if (!cel || avisaron[cel] || String(f[3] || '') !== prop || comidasDe_(f[10]).indexOf(comida) < 0) return;
    r.sinAvisar.push({ nombre: String(f[2]), sector: String(f[4] || ''), restricciones: String(f[6] || ''), detalle: String(f[7] || '') });
  });
  const orden = function (a, b) { return a.nombre.localeCompare(b.nombre); };
  ['comun', 'veg', 'no', 'sinAvisar', 'especiales'].forEach(function (k) { r[k].sort(orden); });
  r.celiacos = r.comun.concat(r.veg).filter(function (p) { return p.restricciones.indexOf('Celíaco') > -1; }).length;
  r.total = r.comun.length + r.veg.length;
  r.menu = m;
  return r;
}

/** Una comida del resumen diario (almuerzo o cena), como sección del correo. */
function htmlResumen_(d, comida, prop, r) {
  const celda = 'padding:6px 10px;border-bottom:1px solid #e4e4e4;text-align:left;vertical-align:top';
  const nombres = function (l) { return l.length ? l.map(function (p) { return esc_(p.nombre) + (p.sector ? ' <span style="color:#5f6368">(' + esc_(p.sector) + ')</span>' : '') + (p.restricciones ? ' <b style="color:#c5221f">[' + esc_(p.restricciones) + (p.detalle ? ': ' + esc_(p.detalle) : '') + ']</b>' : ''); }).join(', ') : '<span style="color:#5f6368">Nadie</span>'; };
  let h = '<h2 style="margin:18px 0 4px;padding-top:12px;border-top:3px solid #002fa7">' + comida + '</h2>';
  h += '<div style="color:#5f6368;margin-bottom:12px">' + (r.menu.cerrado ? 'Cantidades finales: los pedidos cerraron el ' + esc_(r.menu.cierra) + '.' : 'Todavía se puede cambiar hasta el ' + esc_(r.menu.cierra) + ': puede variar un poco.') + '</div>';
  h += '<p style="margin:0 0 12px;line-height:1.5"><b>Común:</b> ' + esc_(r.menu.comun) + '<br><b>Vegetariano:</b> ' + esc_(r.menu.vegetariano) + (r.menu.sinTacc ? '<br><b>Sin TACC:</b> ' + esc_(r.menu.sinTacc) : '') + (r.menu.postre ? '<br><b>Postre:</b> ' + esc_(r.menu.postre) : '') + '</p>';
  h += '<table style="border-collapse:collapse;margin-bottom:16px"><tr><td style="' + celda + '"><b>Total a cocinar</b></td><td style="' + celda + ';font-size:20px"><b>' + r.total + '</b></td></tr>' +
    '<tr><td style="' + celda + '">Plato común</td><td style="' + celda + '">' + r.comun.length + '</td></tr>' +
    '<tr><td style="' + celda + '">Vegetariano</td><td style="' + celda + '">' + r.veg.length + '</td></tr>' +
    '<tr><td style="' + celda + '">Sin TACC (incluidos en el total)</td><td style="' + celda + '">' + r.celiacos + '</td></tr>' +
    '<tr><td style="' + celda + '">' + (comida === 'Cena' ? 'No cenan' : 'No almuerzan') + '</td><td style="' + celda + '">' + r.no.length + '</td></tr>' +
    '<tr><td style="' + celda + '">Sin avisar</td><td style="' + celda + '">' + r.sinAvisar.length + '</td></tr></table>';
  h += '<h3 style="margin:0 0 6px">Restricciones alimentarias (' + r.especiales.length + ')</h3>';
  if (r.especiales.length) {
    h += '<table style="border-collapse:collapse;margin-bottom:16px;width:100%"><tr style="background:#f4f4f2"><th style="' + celda + '">Nombre</th><th style="' + celda + '">Sector</th><th style="' + celda + '">Plato</th><th style="' + celda + '">Restricción</th><th style="' + celda + '">Detalle</th></tr>' +
      r.especiales.map(function (p) { return '<tr><td style="' + celda + '">' + esc_(p.nombre) + '</td><td style="' + celda + '">' + esc_(p.sector) + '</td><td style="' + celda + '">' + esc_(p.plato) + '</td><td style="' + celda + ';color:#c5221f"><b>' + esc_(p.restricciones) + '</b></td><td style="' + celda + '">' + esc_(p.detalle) + '</td></tr>'; }).join('') + '</table>';
  } else h += '<p style="color:#5f6368;margin:0 0 16px">Nadie con restricciones.</p>';
  h += '<h3 style="margin:0 0 6px">Quién come qué</h3><p style="line-height:1.6;margin:0 0 16px"><b>Común (' + r.comun.length + '):</b> ' + nombres(r.comun) + '<br><b>Vegetariano (' + r.veg.length + '):</b> ' + nombres(r.veg) +
    '<br><b>' + (comida === 'Cena' ? 'No cenan' : 'No almuerzan') + ' (' + r.no.length + '):</b> ' + nombres(r.no) + '<br><b>Sin avisar (' + r.sinAvisar.length + '):</b> ' + nombres(r.sinAvisar) + '</p>';
  return h;
}

/** El correo diario de una propiedad: todas las comidas del día siguiente. */
function htmlDia_(d, prop, partes) {
  let h = '<div style="font-family:Arial,sans-serif;font-size:15px;color:#111;max-width:680px">';
  h += '<div style="font-size:20px;font-weight:bold;letter-spacing:.12em">VIK JI · <span style="color:#002fa7">PERSO</span></div>';
  h += '<h1 style="font-size:22px;margin:12px 0 4px">' + esc_(prop) + ' · ' + esc_(d.dia) + ' ' + d.fecha + '</h1>';
  h += '<div style="color:#5f6368">Lo que hay que cocinar mañana: ' + partes.map(function (x) { return x.comida.toLowerCase() + ' ' + x.r.total; }).join(' · ') + '.</div>';
  partes.forEach(function (x) { h += htmlResumen_(d, x.comida, prop, x.r); });
  h += '<p style="color:#5f6368;font-size:13px">"Sin avisar" son los anotados en PERSO de ' + esc_(prop) + ' que hacen esa comida y no eligieron ni avisaron que no venían. Correo automático de PERSO, el comedor del personal de Vik JI.</p></div>';
  return h;
}

function textoResumen_(d, comida, prop, r) {
  const l = function (x) { return x.map(function (p) { return p.nombre + (p.restricciones ? ' [' + p.restricciones.toUpperCase() + ']' : ''); }).join(', ') || 'Nadie'; };
  return comida.toUpperCase() + '\nTotal a cocinar: ' + r.total + ' (común ' + r.comun.length + ', vegetariano ' + r.veg.length + ', sin TACC ' + r.celiacos + ')\n' +
    'No vienen: ' + r.no.length + ' · Sin avisar: ' + r.sinAvisar.length + '\n\nRestricciones:\n' +
    (r.especiales.length ? r.especiales.map(function (p) { return '- ' + p.nombre + ' (' + p.sector + ', ' + p.plato + '): ' + p.restricciones + (p.detalle ? ' · ' + p.detalle : ''); }).join('\n') : 'Nadie') +
    '\n\nComún: ' + l(r.comun) + '\nVegetariano: ' + l(r.veg) + '\nNo vienen: ' + l(r.no) + '\nSin avisar: ' + l(r.sinAvisar);
}

function textoDia_(d, prop, partes) {
  return 'PERSO · ' + prop + ' · ' + d.dia + ' ' + d.fecha + '\n\n' + partes.map(function (x) { return textoResumen_(d, x.comida, prop, x.r); }).join('\n\n');
}

function correoDia_(d, prop, pedidos, personal) {
  const partes = Object.keys(d.comidas).map(function (comida) { return { comida: comida, r: armarResumen_(d, comida, prop, pedidos, personal) }; });
  const restr = partes.reduce(function (n, x) { return n + x.r.especiales.length; }, 0);
  return {
    asunto: 'PERSO · ' + prop + ' · ' + d.dia + ' ' + d.fecha + ': ' + partes.map(function (x) { return x.r.total + ' ' + (x.comida === 'Cena' ? 'cenas' : 'almuerzos'); }).join(', ') + (restr ? ', ' + restr + ' con restricciones' : ''),
    texto: textoDia_(d, prop, partes), html: htmlDia_(d, prop, partes),
    total: partes.reduce(function (n, x) { return n + x.r.total; }, 0), restr: restr
  };
}

/**
 * Se ejecuta sola cada 15 minutos (ver instalarAvisos). Todos los días, desde la hora de cierre (Ajustes B4, 18:00),
 * le manda al chef de cada propiedad un solo correo con lo que hay que cocinar al día siguiente (almuerzo y cena).
 * Sale una vez por día y propiedad; cada envío queda anotado en la hoja Envíos.
 */
function enviarResumenes() {
  const candado = LockService.getScriptLock();
  if (!candado.tryLock(30000)) return;
  try {
    const aj = ajustes_();
    const ahora = new Date();
    if (Number(Utilities.formatDate(ahora, ZONA, 'HH')) < aj.hora) return;
    const chefs = correosChefs_();
    if (!Object.keys(chefs).length) return;
    const manana = Utilities.formatDate(new Date(ahora.getFullYear(), ahora.getMonth(), ahora.getDate() + 1), ZONA, 'dd/MM/yyyy');
    const d = leerMenu_(aj).dias.filter(function (x) { return x.fecha === manana; })[0];
    if (!d) return;
    const envios = hoja_(HOJA_ENVIOS);
    const hechos = {};
    if (envios.getLastRow() > 1) envios.getRange(2, 1, envios.getLastRow() - 1, 3).getDisplayValues().forEach(function (f) { hechos[f[0] + '|' + f[2]] = true; });
    const ped = hoja_(HOJA_PEDIDOS), per = hoja_(HOJA_PERSONAL);
    let pedidos = null, personal = null;
    Object.keys(chefs).forEach(function (prop) {
      if (hechos[d.fecha + '|' + prop]) return;
      if (!pedidos) {
        pedidos = ped.getLastRow() > 1 ? ped.getRange(2, 1, ped.getLastRow() - 1, COLUMNAS_PEDIDOS).getValues() : [];
        personal = per.getLastRow() > 1 ? per.getRange(2, 1, per.getLastRow() - 1, COLUMNAS_PERSONAL).getValues() : [];
      }
      const c = correoDia_(d, prop, pedidos, personal);
      MailApp.sendEmail({ to: chefs[prop].join(','), subject: c.asunto, body: c.texto, htmlBody: c.html, name: 'PERSO · Vik JI' });
      envios.appendRow(["'" + d.fecha, Object.keys(d.comidas).join(' y '), prop, chefs[prop].join(', '), ahora_(), c.total, c.restr]);
      hechos[d.fecha + '|' + prop] = true;
    });
  } finally {
    candado.releaseLock();
  }
}

/** Ejecutar UNA vez desde el editor: deja enviarResumenes revisando cada 15 minutos (manda a las 18:00) e informeSemanal los lunes a las 08:00. */
function instalarAvisos() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['enviarResumenes', 'informeSemanal'].indexOf(t.getHandlerFunction()) > -1) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('enviarResumenes').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('informeSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).nearMinute(0).inTimezone(ZONA).create();
  enviarResumenes();
}

/** Para probar: manda a tu propio correo el resumen del próximo día con menú (primera propiedad con chef), sin anotarlo en Envíos. */
function probarResumen() {
  const aj = ajustes_();
  const menu = leerMenu_(aj);
  const manana = Utilities.formatDate(new Date(new Date().getTime() + 86400000), ZONA, 'yyyyMMdd');
  const d = menu.dias.filter(function (x) { const p = x.fecha.split('/'); return p[2] + p[1] + p[0] >= manana; })[0] || menu.dias[0];
  if (!d) throw new Error('No hay menú cargado.');
  const prop = Object.keys(correosChefs_())[0] || aj.hoteles[0];
  const ped = hoja_(HOJA_PEDIDOS), per = hoja_(HOJA_PERSONAL);
  const c = correoDia_(d, prop, ped.getLastRow() > 1 ? ped.getRange(2, 1, ped.getLastRow() - 1, COLUMNAS_PEDIDOS).getValues() : [],
    per.getLastRow() > 1 ? per.getRange(2, 1, per.getLastRow() - 1, COLUMNAS_PERSONAL).getValues() : []);
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: '[Prueba] ' + c.asunto, body: c.texto, htmlBody: c.html, name: 'PERSO · Vik JI' });
}

/* ---------- Informe semanal: costos (administración y gerencia) y lista de compras (compras) ---------- */

function numeroAjuste_(celda) {
  const t = String(hoja_(HOJA_AJUSTES).getRange(celda).getValue()).replace(/[$\s]/g, '').replace(',', '.');
  const n = Number(t);
  return t !== '' && isFinite(n) && n >= 0 ? n : null;
}
function correosAjuste_(celda) {
  return lista_(hoja_(HOJA_AJUSTES).getRange(celda).getDisplayValue()).filter(function (c) { return /^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$/.test(c); });
}
function claveFecha_(f) { const p = f.split('/'); return p[2] + p[1] + p[0]; }
function sumarDias_(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
function textoFecha_(d) { return Utilities.formatDate(d, ZONA, 'dd/MM/yyyy'); }
function plata_(n) { return n === null ? '—' : '$ ' + Math.round(n).toLocaleString('es-UY'); }
/** Costo por persona de cada día, de la hoja Menú: W común y X vegetariano del almuerzo, Y común y Z vegetariano de la cena. */
function costosMenu_() {
  const filas = hoja_(HOJA_MENU).getRange(FILA_MENU_DESDE, 1, FILA_MENU_HASTA - FILA_MENU_DESDE + 1, 26).getValues();
  const num = function (v) { const n = Number(String(v == null ? '' : v).replace(/[^0-9,.-]/g, '').replace(',', '.')); return String(v).trim() !== '' && isFinite(n) ? n : null; };
  const r = {};
  filas.forEach(function (f) {
    const fecha = fechaTexto_(f[0]);
    if (fecha) r[fecha] = { Almuerzo: { comun: num(f[22]), veg: num(f[23]) }, Cena: { comun: num(f[24]), veg: num(f[25]) } };
  });
  return r;
}

function tipoPorcion_(plato, restricciones) {
  if (String(restricciones || '').indexOf('Celíaco') > -1) return 'tacc';
  return plato === 'Vegetariano' ? 'veg' : 'comun';
}

/** Costos de una semana (de lunes a domingo) a partir de lo que pidió el personal. */
function armarCostos_(desde, hasta, pedidos, costos, porDiaMenu) {
  const kd = claveFecha_(textoFecha_(desde)), kh = claveFecha_(textoFecha_(hasta));
  const porProp = {}, porDia = {};
  const nuevo = function () { return { comun: 0, veg: 0, tacc: 0, almuerzos: 0, cenas: 0, costo: 0 }; };
  let faltaCosto = false;
  pedidos.forEach(function (f) {
    const fecha = fechaTexto_(f[0]);
    if (!fecha || f[4] === CANCELADO) return;
    const k = claveFecha_(fecha);
    if (k < kd || k > kh) return;
    const prop = String(f[9] || '') || 'Sin lugar', tipo = tipoPorcion_(f[4], f[5]);
    // El costo del plato sale del día (hoja Menú); si ese día no lo tiene, del de Ajustes. Los celíacos suman el recargo sin TACC.
    const clase = f[4] === 'Vegetariano' ? 'veg' : 'comun';
    const delDia = ((porDiaMenu || {})[fecha] || {})[comidaDe_(f[11])] || {};
    const c = delDia[clase] != null ? delDia[clase] : costos[clase];
    if (c === null || costos.postre === null) faltaCosto = true;
    const monto = (c || 0) + (costos.postre || 0) + (tipo === 'tacc' ? (costos.tacc || 0) : 0);
    [porProp[prop] = porProp[prop] || nuevo(), porDia[fecha] = porDia[fecha] || nuevo()].forEach(function (x) {
      x[tipo]++; x[comidaDe_(f[11]) === 'Cena' ? 'cenas' : 'almuerzos']++; x.costo += monto;
    });
  });
  const total = nuevo();
  Object.keys(porProp).forEach(function (p) { ['comun', 'veg', 'tacc', 'almuerzos', 'cenas', 'costo'].forEach(function (k) { total[k] += porProp[p][k]; }); });
  return { porProp: porProp, porDia: porDia, total: total, faltaCosto: faltaCosto, desde: textoFecha_(desde), hasta: textoFecha_(hasta) };
}

/** Lista de compras para los próximos 14 días: lo ya pedido más el margen; en las comidas sin pedidos, los anotados. */
function armarCompras_(desde, menu, pedidos, personal, margen) {
  const kd = claveFecha_(textoFecha_(desde)), kh = claveFecha_(textoFecha_(sumarDias_(desde, DIAS_COMPRA - 1)));
  // Proporción de vegetarianos según lo pedido hasta ahora (si no hay datos, 20 %)
  let v = 0, t = 0;
  pedidos.forEach(function (f) { if (f[4] === 'Vegetariano') { v++; t++; } else if (f[4] === 'Común') t++; });
  const partVeg = t >= 10 ? v / t : 0.2;
  const anot = { Almuerzo: { total: 0, tacc: 0 }, Cena: { total: 0, tacc: 0 } };
  personal.forEach(function (f) {
    if (!soloNumeros_(f[0])) return;
    comidasDe_(f[10]).forEach(function (c) { anot[c].total++; if (String(f[6] || '').indexOf('Celíaco') > -1) anot[c].tacc++; });
  });
  const conMargen = function (n) { return n ? Math.ceil(n * (1 + margen / 100)) : 0; };
  const filas = [], insumos = {};
  let fruta = 0;
  const sumarInsumos = function (texto, porciones, plato) {
    if (!porciones) return;
    String(texto || '').split(/,| y /).map(function (x) { return x.trim().replace(/\.$/, ''); }).filter(function (x) { return x.length > 1; }).forEach(function (x) {
      const k = x.charAt(0).toUpperCase() + x.slice(1).toLowerCase();
      if (!insumos[k]) insumos[k] = { porciones: 0, platos: {} };
      insumos[k].porciones += porciones; insumos[k].platos[plato] = true;
    });
  };
  menu.dias.forEach(function (d) {
    const k = claveFecha_(d.fecha);
    if (k < kd || k > kh) return;
    Object.keys(d.comidas).forEach(function (comida) {
      const m = d.comidas[comida];
      const p = { comun: 0, veg: 0, tacc: 0 };
      pedidos.forEach(function (f) {
        if (fechaTexto_(f[0]) !== d.fecha || comidaDe_(f[11]) !== comida || f[4] === CANCELADO) return;
        p[tipoPorcion_(f[4], f[5])]++;
      });
      let estimado = false;
      if (!p.comun && !p.veg && !p.tacc && anot[comida].total) {
        estimado = true;
        p.tacc = anot[comida].tacc;
        const resto = anot[comida].total - p.tacc;
        p.veg = Math.round(resto * partVeg);
        p.comun = resto - p.veg;
      }
      const fila = { fecha: d.fecha, dia: d.dia, comida: comida, menu: m, estimado: estimado,
        comun: conMargen(p.comun), veg: conMargen(p.veg), tacc: conMargen(p.tacc) };
      fila.total = fila.comun + fila.veg + fila.tacc;
      filas.push(fila);
      fruta += fila.total;
      sumarInsumos(m.ingComun, fila.comun, m.comun);
      sumarInsumos(m.ingVegetariano, fila.veg, m.vegetariano);
    });
  });
  const listaInsumos = Object.keys(insumos).sort().map(function (k) { return { insumo: k, porciones: insumos[k].porciones, platos: Object.keys(insumos[k].platos) }; });
  return { filas: filas, insumos: listaInsumos, fruta: fruta, margen: margen, partVeg: partVeg, desde: textoFecha_(desde), hasta: textoFecha_(sumarDias_(desde, DIAS_COMPRA - 1)) };
}

const ESTILO_CELDA_ = 'padding:6px 10px;border-bottom:1px solid #e4e4e4;text-align:left;vertical-align:top';
function tablaHtml_(cabeza, filas) {
  return '<table style="border-collapse:collapse;margin-bottom:16px;width:100%"><tr style="background:#f4f4f2">' + cabeza.map(function (c) { return '<th style="' + ESTILO_CELDA_ + '">' + c + '</th>'; }).join('') + '</tr>' +
    filas.map(function (f) { return '<tr>' + f.map(function (c) { return '<td style="' + ESTILO_CELDA_ + '">' + c + '</td>'; }).join('') + '</tr>'; }).join('') + '</table>';
}
function cabeceraHtml_(titulo, sub) {
  return '<div style="font-family:Arial,sans-serif;font-size:15px;color:#111;max-width:760px"><div style="font-size:20px;font-weight:bold;letter-spacing:.12em">VIK JI · <span style="color:#002fa7">PERSO</span></div>' +
    '<h2 style="margin:12px 0 4px">' + titulo + '</h2><div style="color:#5f6368;margin-bottom:14px">' + sub + '</div>';
}

function htmlCostos_(r, costos) {
  let h = cabeceraHtml_('Costos del comedor del personal', 'Semana del ' + r.desde + ' al ' + r.hasta + '. Se cuentan los platos pedidos (sin los que avisaron que no venían).');
  if (r.faltaCosto) h += '<p style="background:#fef7e0;color:#7a4100;padding:10px;border-radius:8px">Faltan costos: hay días sin costo en la hoja Menú (columnas W a Z) y sin costo de respaldo en Ajustes (B20, B21 o B23). Los importes están incompletos.</p>';
  h += '<p style="margin:0 0 12px"><b>Total de la semana: ' + plata_(r.faltaCosto && !r.total.costo ? null : r.total.costo) + '</b> · ' + (r.total.almuerzos + r.total.cenas) + ' platos (' + r.total.almuerzos + ' almuerzos, ' + r.total.cenas + ' cenas)' +
    (r.total.almuerzos + r.total.cenas ? ' · promedio ' + plata_(r.total.costo / (r.total.almuerzos + r.total.cenas)) + ' por plato' : '') + '</p>';
  h += '<h3 style="margin:0 0 6px">Por propiedad</h3>' + tablaHtml_(['Propiedad', 'Almuerzos', 'Cenas', 'Común', 'Vegetariano', 'Sin TACC', 'Costo'],
    Object.keys(r.porProp).sort().map(function (p) { const x = r.porProp[p]; return [esc_(p), x.almuerzos, x.cenas, x.comun, x.veg, x.tacc, '<b>' + plata_(x.costo) + '</b>']; })
      .concat([['<b>Total</b>', r.total.almuerzos, r.total.cenas, r.total.comun, r.total.veg, r.total.tacc, '<b>' + plata_(r.total.costo) + '</b>']]));
  h += '<h3 style="margin:0 0 6px">Por día</h3>' + tablaHtml_(['Fecha', 'Almuerzos', 'Cenas', 'Costo'],
    Object.keys(r.porDia).sort(function (a, b) { return claveFecha_(a).localeCompare(claveFecha_(b)); }).map(function (f) { const x = r.porDia[f]; return [f, x.almuerzos, x.cenas, plata_(x.costo)]; }));
  h += '<p style="color:#5f6368;font-size:13px">Cada plato suma el costo por persona de ese día (hoja Menú, columnas W a Z) más el postre (' + plata_(costos.postre) + '). Los celíacos suman además el recargo sin TACC (' + plata_(costos.tacc) + '). Si un día no tiene costo, se usa el de Ajustes: común ' + plata_(costos.comun) + ', vegetariano ' + plata_(costos.veg) +
    '. El detalle queda en la hoja Costos de la planilla.</p></div>';
  return h;
}

function htmlCompras_(c) {
  let h = cabeceraHtml_('Lista de compras del comedor del personal', 'Para dos semanas: del ' + c.desde + ' al ' + c.hasta + '. Porciones con ' + c.margen + ' % de margen.');
  if (!c.filas.length) return h + '<p>No hay menú cargado para esas fechas en la hoja Menú.</p></div>';
  h += '<h3 style="margin:0 0 6px">Platos por día</h3>' + tablaHtml_(['Fecha', 'Comida', 'Plato común', 'Vegetariano', 'Sin TACC', 'Total'],
    c.filas.map(function (f) {
      return [esc_(f.dia) + ' ' + f.fecha.slice(0, 5) + (f.estimado ? '<br><span style="color:#b06000;font-size:12px">estimado</span>' : ''), f.comida,
        f.comun + ' · ' + esc_(f.menu.comun), f.veg + ' · ' + esc_(f.menu.vegetariano), f.tacc ? f.tacc + (f.menu.sinTacc ? ' · ' + esc_(f.menu.sinTacc) : '') : '0', '<b>' + f.total + '</b>'];
    }));
  h += '<h3 style="margin:0 0 6px">Insumos</h3><p style="margin:0 0 8px;color:#5f6368">En cuántas porciones entra cada ingrediente, según los ingredientes cargados en la hoja Menú.</p>' +
    tablaHtml_(['Insumo', 'Porciones', 'Platos'], c.insumos.map(function (i) { return [esc_(i.insumo), '<b>' + i.porciones + '</b>', esc_(i.platos.join(' · '))]; })
      .concat([['Fruta de estación (postre)', '<b>' + c.fruta + '</b>', 'Todas las comidas']]));
  h += '<p style="color:#5f6368;font-size:13px">"Estimado": esa comida todavía no tiene pedidos, así que se calculó con los anotados que hacen esa comida (con ' + Math.round(c.partVeg * 100) + ' % vegetariano). La lista completa queda en la hoja Compras de la planilla.</p></div>';
  return h;
}

/** Lunes a las 08:00: costos de la semana que terminó (administración y gerencia) y compras para las dos semanas que empiezan (compras). */
function informeSemanal() { informeSemanal_(new Date(), false); }

/** Para probar: manda los dos correos a tu propia cuenta, sin escribir en las hojas Costos ni Compras. */
function probarInforme() { informeSemanal_(new Date(), true); }

function informeSemanal_(hoy, prueba) {
  const aj = ajustes_();
  const lunes = sumarDias_(hoy, -((hoy.getDay() + 6) % 7));
  const costos = { comun: numeroAjuste_(CELDA_COSTO_COMUN), veg: numeroAjuste_(CELDA_COSTO_VEG), tacc: numeroAjuste_(CELDA_COSTO_TACC), postre: numeroAjuste_(CELDA_COSTO_POSTRE) };
  const margenAj = numeroAjuste_(CELDA_MARGEN);
  const margen = margenAj === null ? 10 : margenAj;
  const ped = hoja_(HOJA_PEDIDOS), per = hoja_(HOJA_PERSONAL);
  const pedidos = ped.getLastRow() > 1 ? ped.getRange(2, 1, ped.getLastRow() - 1, COLUMNAS_PEDIDOS).getValues() : [];
  const personal = per.getLastRow() > 1 ? per.getRange(2, 1, per.getLastRow() - 1, COLUMNAS_PERSONAL).getValues() : [];
  const rc = armarCostos_(sumarDias_(lunes, -7), sumarDias_(lunes, -1), pedidos, costos, costosMenu_());
  const rp = armarCompras_(lunes, leerMenu_(aj), pedidos, personal, margen);
  const yo = prueba ? [Session.getEffectiveUser().getEmail()] : null;
  const pre = prueba ? '[Prueba] ' : '';

  const destCostos = yo || correosAjuste_(CELDA_CORREOS_ADMIN).concat(correosAjuste_(CELDA_CORREOS_GERENCIA));
  if (destCostos.length) MailApp.sendEmail({
    to: destCostos.join(','), name: 'PERSO · Vik JI',
    subject: pre + 'PERSO · Costos de la semana ' + rc.desde.slice(0, 5) + ' al ' + rc.hasta.slice(0, 5) + ': ' + plata_(rc.total.costo) + ' (' + (rc.total.almuerzos + rc.total.cenas) + ' platos)',
    body: 'Costos del comedor del personal, semana del ' + rc.desde + ' al ' + rc.hasta + ': ' + plata_(rc.total.costo) + ', ' + (rc.total.almuerzos + rc.total.cenas) + ' platos. El detalle está en la versión HTML de este correo y en la hoja Costos.',
    htmlBody: htmlCostos_(rc, costos)
  });
  const destCompras = yo || correosAjuste_(CELDA_CORREOS_COMPRAS);
  if (destCompras.length) MailApp.sendEmail({
    to: destCompras.join(','), name: 'PERSO · Vik JI',
    subject: pre + 'PERSO · Lista de compras del ' + rp.desde.slice(0, 5) + ' al ' + rp.hasta.slice(0, 5),
    body: 'Lista de compras del comedor del personal para el ' + rp.desde + ' al ' + rp.hasta + '. El detalle está en la versión HTML de este correo y en la hoja Compras.',
    htmlBody: htmlCompras_(rp)
  });
  if (prueba) return;

  // Hoja Costos: una fila por propiedad y semana (se agrega abajo)
  const hc = hoja_(HOJA_COSTOS);
  const filasC = Object.keys(rc.porProp).sort().map(function (p) {
    const x = rc.porProp[p];
    return ["'" + rc.desde, "'" + rc.hasta, p, x.almuerzos, x.cenas, x.comun, x.veg, x.tacc, x.almuerzos + x.cenas, Math.round(x.costo), ahora_()];
  });
  if (filasC.length) hc.getRange(hc.getLastRow() + 1, 1, filasC.length, 11).setValues(filasC);
  // Hoja Compras: se reemplaza con la lista nueva
  const hp = hoja_(HOJA_COMPRAS);
  if (hp.getLastRow() > 2) hp.getRange(3, 1, hp.getLastRow() - 2, 8).clearContent();
  hp.getRange('A1').setValue('Lista de compras del ' + rp.desde + ' al ' + rp.hasta + ' (margen ' + margen + ' %). Generada el ' + Utilities.formatDate(new Date(), ZONA, 'dd/MM/yyyy HH:mm') + '.');
  const filasP = rp.filas.map(function (f) {
    return ["'" + f.fecha, f.dia, f.comida, f.menu.comun, f.comun, f.menu.vegetariano, f.veg, f.tacc];
  });
  filasP.push(['', '', '', '', '', '', '', '']);
  filasP.push(['Insumo', 'Porciones', 'Platos', '', '', '', '', '']);
  rp.insumos.forEach(function (i) { filasP.push([i.insumo, i.porciones, i.platos.join(' · '), '', '', '', '', '']); });
  filasP.push(['Fruta de estación (postre)', rp.fruta, 'Todas las comidas', '', '', '', '', '']);
  hp.getRange(3, 1, filasP.length, 8).setValues(filasP);
}

/**
 * Conexión para la app PERSO (la que se instala en el celular) y la pantalla de la cocina.
 * Recibe { fn, args } y solo deja usar estas funciones.
 */
function doPost(e) {
  let respuesta;
  try {
    const pedido = JSON.parse(e && e.postData ? e.postData.contents : '{}');
    const permitidas = {
      obtenerMenu: obtenerMenu, registrarPersona: registrarPersona, guardarSemana: guardarSemana, cancelarDia: cancelarDia, guardarOpinion: guardarOpinion,
      cocinaDatos: cocinaDatos, marcarMensaje: marcarMensaje, marcarTodosLeidos: marcarTodosLeidos
    };
    const funcion = permitidas[pedido.fn];
    if (!funcion) throw new Error('Acción no válida.');
    respuesta = { ok: true, data: funcion.apply(null, Array.isArray(pedido.args) ? pedido.args.slice(0, 3) : []) };
  } catch (err) {
    respuesta = { ok: false, error: err && err.message ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(respuesta)).setMimeType(ContentService.MimeType.JSON);
}
