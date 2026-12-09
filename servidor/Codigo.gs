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
const ZONA = 'America/Montevideo';

// Ajustes: B4 hora de cierre (del día anterior) | B5 hoteles | B6 sectores | B7 cierre semanal | B8 clave de la cocina
// | B9 hora de cierre de la cena (del mismo día; vacío = igual que el almuerzo)
const CELDA_HORA = 'B4', CELDA_HOTELES = 'B5', CELDA_SECTORES = 'B6', CELDA_SEMANAL = 'B7', CELDA_CLAVE = 'B8', CELDA_HORA_CENA = 'B9';
// Menú, desde la fila 4: Fecha | Día | Plato común | Plato vegetariano | Sin TACC | Postre del día | Ingredientes común | Ingredientes vegetariano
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
const CANCELADO = 'Cancelado';
const RESTRICCIONES = ['Celíaco (sin TACC)', 'Vegano', 'Sin lactosa', 'Diabetes (sin azúcar)', 'Bajo en sal', 'Alergia', 'Otra'];
const PIDEN_DETALLE = ['Alergia', 'Otra'];
const TEMAS_OPINION = ['La comida', 'Las porciones', 'El horario', 'La app', 'Otra cosa'];

/** La comida de un pedido: las filas sin dato son del almuerzo. */
function comidaDe_(v) { return String(v || '').trim() === 'Cena' ? 'Cena' : 'Almuerzo'; }
/** Comidas que hace una persona, a partir del texto de Personal (vacío = solo almuerzo). */
function comidasDe_(v) { const l = lista_(v).filter(function (c) { return COMIDAS.indexOf(c) > -1; }); return l.length ? l : ['Almuerzo']; }

function doGet() {
  return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;font-size:18px;padding:24px">PERSO se usa desde la app: <a href="https://shermidauru.github.io/perso/" target="_top">abrir PERSO</a>.</p>')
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
    if (t(f[2]) || t(f[3])) comidas.Almuerzo = armar(cierre_(fecha, aj.hora, aj.semanal), { comun: t(f[2]), vegetariano: t(f[3]), sinTacc: t(f[4]), postre: t(f[5]), ingComun: t(f[6]), ingVegetariano: t(f[7]) });
    if (t(f[14]) || t(f[15])) comidas.Cena = armar(cierreCena_(fecha, aj), { comun: t(f[14]), vegetariano: t(f[15]), sinTacc: t(f[16]), postre: '', ingComun: '', ingVegetariano: '' });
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
  if (aj.hoteles.indexOf(hotel) < 0) throw new Error('Elegí en qué hotel trabajás.');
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
