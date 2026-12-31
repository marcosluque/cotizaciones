/*
 * ============================================================================
 *  COTIZACIONES · Datos de inversión en Google Sheets
 * ============================================================================
 *
 *  Una sola fórmula para consultar precios, eventos, rentabilidades, riesgo,
 *  dividendos y cartera de acciones, ETF, fondos e índices, con datos de
 *  Yahoo Finance.
 *
 *  INSTALACIÓN
 *    1. En tu hoja de cálculo abre Extensiones > Apps Script.
 *    2. Borra lo que haya, pega este archivo entero y guarda (Ctrl + S).
 *    3. En Archivo > Configuración elige la región España (solo hay que
 *       cambiarla si no es la opción por defecto), para usar coma decimal y
 *       separar los argumentos con punto y coma.
 *
 * ============================================================================
 *  1. LA IDEA
 * ============================================================================
 *  Cada fórmula es una pregunta, y siempre se escribe en el mismo orden:
 *
 *      =CT( activo ; dato ; cuándo ; divisa ; país )
 *            ¿de qué? ¿qué?  ¿de cuándo?  ¿en qué moneda?  ¿qué inflación?
 *
 *  Solo el activo es obligatorio. Lo demás se añade cuando hace falta.
 *  CT y COTIZACIONES son la misma función.
 *
 *  ACTIVO: el código de Yahoo Finance.
 *      IVV (ETF en EE. UU.)     I500.DE (ETF en Alemania)
 *      ITX.MC (Inditex)         ^SP500TR (índice con dividendos)
 *  DATO: el nombre de lo que quieres saber (apartado 3).
 *  Los textos van entre comillas. Todo puede estar también en celdas.
 *
 * ============================================================================
 *  2. EL "CUÁNDO": se escribe igual para todos los datos
 * ============================================================================
 *    "5a"  "18m"  "7s"  "30d"    Los últimos años, meses, semanas o días
 *    "ytd"                       Desde que empezó el año
 *    "2024"                      Un año natural
 *    "2024_3t"   "2024_08"       Un trimestre o un mes
 *    "inicio"                    Desde el primer dato disponible
 *    "2019"; "2024"              De un año (o mes, o fecha) a otro
 *    "31/12/2023"; "30/6/2025"   Entre dos fechas ("actual" vale como final)
 *    "3a"; "31/12/2022"          Un periodo que acaba en una fecha
 *
 *  Cómo se mide: todo periodo parte del último cierre ANTERIOR a él. Así, 2024
 *  incluye desde el último cierre de diciembre de 2023 hasta el de 2024, y
 *  "2019"; "2024" va del último cierre de 2018 al de 2024. Si un día no hubo
 *  cotización, se usa la anterior. En las listas de un periodo, los dividendos
 *  y eventos corresponden únicamente a las fechas de dentro del periodo.
 *
 * ============================================================================
 *  3. LOS DATOS, SEGÚN LA PREGUNTA
 * ============================================================================
 *
 *  A) ¿CUÁNTO VALE?
 *    =CT("IVV")                              Todo el histórico de cotizaciones
 *                                            y eventos
 *    =CT("IVV"; "5a")                        Cotizaciones y eventos de 5 años
 *    =CT("IVV"; "2024")                      Cotizaciones y eventos de 2024
 *                                            (incluye último cierre de dic 2023)
 *    =CT("IVV"; "2024_3t")                   De un trimestre (o mes: "2024_08")
 *    =CT("IVV"; "ytd")                       Desde el cierre del año anterior
 *    =CT("IVV"; "1/1/2024"; "30/6/2024")     Cotizaciones y eventos entre fechas
 *    =CT("IVV"; "2019"; "2024")              De un año (o mes) a otro
 *    =CT("IVV"; "3a"; "31/12/2022")          Un periodo acabado en una fecha
 *    =CT("IVV"; "31/12/2024")                Precio en una fecha
 *    =CT("IVV"; "actual")                    Último precio
 *    =CT("IVV"; "actual_fecha")              De cuándo es ese precio
 *    =CT("IVV"; "cierre"; "2024")            Último precio de un año, mes o
 *                                            trimestre
 *    =CT("IVV"; "max")                       Precio máximo histórico
 *    =CT("IVV"; "max_fecha")                 Qué día se alcanzó ese máximo
 *    =CT("IVV"; "min"; "52s")                Mínimo del periodo
 *    =CT("IVV"; "min_fecha"; "52s")          Qué día fue
 *    =CT("IVV"; "grafica"; "5a")             Minigráfica del precio en la celda
 *  Las listas muestran Fecha y Cierre, y añaden las columnas Dividendo y/o
 *  Eventos (splits, contrasplits, ganancias de capital, etc.) solo cuando
 *  hay datos de ese tipo en el rango de fechas pedido. "max", "min", sus
 *  fechas y la gráfica usan el histórico entero si no dices cuándo. Son
 *  precios de cierre, sin contar dividendos.
 *
 *  B) ¿CUÁNTO HA RENTADO?  (con los dividendos reinvertidos)
 *    =CT("IVV"; "rentabilidad")              Total desde el inicio
 *    =CT("IVV"; "rentabilidad"; "5a")        Total del periodo
 *    =CT("IVV"; "rentabilidad"; "2024")      De un año
 *    =CT("IVV"; "rentabilidad"; "2019"; "2024")
 *    =CT("IVV"; "rentabilidad_anualizada"; "5a")
 *                                            Media compuesta por año
 *    =CT("IVV"; "rentabilidad_anualizada")   La misma media, desde el inicio
 *    =CT("IVV"; "fecha_inicio")              Primer dato que tiene Yahoo
 *    =CT("IVV"; "fecha_lanzamiento")         Creación del fondo o ETF
 *    =CT("IVV"; "tabla")                     Precio, dividendos (si los hay) y
 *                                            rentabilidad año a año
 *    =CT("IVV"; "tabla"; "6m")               Igual, cada 6 meses
 *  Para pedir la rentabilidad de un periodo o año hay que incluir siempre
 *  "rentabilidad" (si pones solo el periodo, devuelve la lista de precios).
 *  Si no dices cuándo, "rentabilidad" y "rentabilidad_anualizada" se calculan
 *  desde el inicio. Si el "cuándo" apunta a una celda vacía, queda en blanco.
 *
 *  C) ¿CUÁNTO RIESGO HA TENIDO?
 *    =CT("IVV"; "volatilidad")               Anualizada; si no dices cuándo, 1a
 *    =CT("IVV"; "volatilidad"; "5a")
 *    =CT("IVV"; "drawdown_actual")           Cuánto está por debajo del máximo
 *    =CT("IVV"; "maximo_drawdown")           La peor caída desde un máximo
 *    =CT("IVV"; "maximo_drawdown"; "5a")
 *  Los drawdown usan todo el histórico si no dices cuándo.
 *
 *  D) ¿CUÁNTO REPARTE?  (dividendos brutos, por participación)
 *    =CT("IVV"; "dividendos"; "2024")        Lo repartido en el periodo
 *    =CT("IVV"; "dividendos"; "5a")
 *    =CT("IVV"; "dividendos_sobre_compra"; "5a")
 *                                            Lo repartido / precio al empezar
 *    =CT("IVV"; "tabla_dividendos")          Tabla solo con los dividendos
 *    =CT("IVV"; "tabla_dividendos"; "2024")  Solo los dividendos del periodo
 *    =CT("IVV"; "tabla_dividendos"; "2019"; "2024")
 *    =CT("IVV"; "yield")                     Últimos 12 meses / precio actual
 *    =CT("IVV"; "yield"; "2023")             Lo de 2023 / cierre de 2023
 *    =CT("IVV"; "tabla_yield")               Yield anualizado, año a año
 *    =CT("IVV"; "tabla_yield"; "3m")         Igual, cada 3 meses
 *  "dividendos" y "dividendos_sobre_compra" necesitan un periodo. "yield" no
 *  lo admite: solo un año o una fecha concreta.
 *
 *  E) ¿QUÉ ES Y QUÉ LLEVA DENTRO?  (solo el dato actual, no lleva "cuándo")
 *    =CT("IVV"; "nombre")                    Nombre
 *    =CT("IVV"; "link")                      Nombre con enlace a Yahoo
 *    =CT("IVV"; "divisa")                    Moneda en la que cotiza
 *    =CT("IVV"; "ter")                       Gastos anuales
 *    =CT("IVV"; "aum")                       Patrimonio gestionado
 *    =CT("IVV"; "nav")                       Valor liquidativo de un ETF
 *    =CT("IVV"; "per")                       Precio / beneficio (12 meses)
 *    =CT("IVV"; "rotacion")                  Rotación anual de la cartera
 *    =CT("IVV"; "volumen")                   Negociado en la última sesión
 *    =CT("IVV"; "composicion")               Acciones, bonos, efectivo... (tabla)
 *    =CT("IVV"; "acciones")                  También "bonos", "efectivo",
 *                                            "otros", "preferente", "convertibles"
 *    =CT("IVV"; "holdings")                  Principales posiciones (tabla)
 *    =CT("IVV"; "sectores")                  Reparto por sectores (tabla)
 *    =CT("IVV"; "calidad_crediticia")        Rating de los bonos (tabla)
 *  En los siguientes, el tercer dato no es un periodo sino un número de orden:
 *    =CT("IVV"; "posicion"; "1")             Nombre de la 1.ª posición
 *    =CT("IVV"; "concentracion"; "10")       Peso de las 10 mayores
 *    =CT("IVV"; "sector"; "1")               Sector con más peso
 *    =CT("IVV"; "porcentaje_sector"; "1")    Cuánto pesa
 *
 * ============================================================================
 *  4. CÓMO AJUSTAR LA RESPUESTA
 * ============================================================================
 *  DIVISA ("EUR", "USD", "GBP", "JPY", "CHF"...): se añade al final y convierte
 *  precios, rentabilidades, riesgo y dividendos. No sirve para "aum" ni "nav".
 *    =CT("IVV"; "rentabilidad"; "2024"; "EUR")
 *    =CT("IVV"; "2024"; "EUR")
 *
 *  SIN DIVIDENDOS: "sin_dividendos" como argumento o "_sin_dividendos" pegado
 *  al dato (rentabilidad, riesgo y "tabla").
 *    =CT("IVV"; "rentabilidad"; "sin_dividendos")
 *    =CT("IVV"; "rentabilidad"; "2024"; "sin_dividendos")
 *    =CT("IVV"; "rentabilidad_sin_dividendos"; "2024")
 *
 *  DESCONTANDO LA INFLACIÓN: "_real" pegado al dato (rentabilidades y "tabla").
 *  Sin país (o con "ES") usa el IPC de España del INE, desde 1961: los datos
 *  anteriores a 2002 van guardados en el script y el resto se descarga. Con
 *  otro país ("DE", "FR", "EUROZONA"...) usa el IPCA de Eurostat.
 *    =CT("IVV"; "rentabilidad_real"; "2024"; "EUR")
 *    =CT("IVV"; "rentabilidad_anualizada_real"; "5a"; "EUR"; "DE")
 *  Si el activo cotiza en otra moneda, pon "EUR": si no, mezclarías una
 *  rentabilidad en dólares con una inflación en euros.
 *
 * ============================================================================
 *  5. OTRAS FORMAS QUE TAMBIÉN FUNCIONAN
 * ============================================================================
 *  Dato y periodo pegados:   "maximo_drawdown_5a"   "yield_2023"
 *                            "dividendos_2024"      "2024_cierre"
 *                            "rentabilidad_5a"      "rentabilidad_2024"
 *                            "tabla_dividendos_2024"
 *  Sufijos:                  "rentabilidad_2024_sin_dividendos"   "rentabilidad_EUR"
 *  Nombres antiguos:         "anualizado", "rentabilidad_inicio",
 *                            "anualizada_inicio"
 *  Gráfica con el dato primero:  =CT("grafica"; "IVV"; "5a")
 *
 * ============================================================================
 *  6. A TENER EN CUENTA
 * ============================================================================
 *  - Los datos de Yahoo no son oficiales y pueden tener errores o huecos.
 *    Contrasta antes de publicar o decidir. Esto no es asesoramiento.
 *  - Las rentabilidades son antes de impuestos y de gastos de tu bróker.
 *  - Las respuestas de Yahoo se guardan hasta 15 minutos para no repetir
 *    descargas, así que el último precio puede llevar ese retraso.
 *  - "link", "holdings" y "grafica" reescriben la fórmula para funcionar.
 *  - El formato de la celda se pone al escribir la fórmula; puedes cambiarlo.
 *  - En ETF "swap" (sintéticos), la cartera puede no coincidir con el índice.
 *  - Algunas ampliaciones con derechos (scrip) pueden no estar ajustadas.
 *  - El tipo de cambio es el de Yahoo (no es el oficial del BCE). Para las
 *    fechas anteriores a las suyas se usa el diario de Eurostat: ECU hasta
 *    1998 y euro desde 1999, a partir de julio de 1974.
 *  - La inflación se calcula por meses completos: IPC del INE para España
 *    (desde 1961) e IPCA de Eurostat para el resto (suele empezar en 1996).
 *    Si no hay dato, "_real" queda en blanco.
 */


/* ============================================================================
 *  FUNCIONES PARA LA HOJA
 * ========================================================================== */

/**
 * Precios, eventos, rentabilidades, dividendos y cartera de un activo de Yahoo Finance.
 * Ejemplo: =COTIZACIONES("IVV"; "rentabilidad"; "2024")
 *
 * @param {"IVV"} codigo Código del activo en Yahoo Finance.
 * @param {"actual"} opcion Qué quieres saber: "actual", "2024", "5a", "max", "yield", "ter"... Sin ella, todo el histórico con eventos.
 * @param {"2019"} dato1 Opcional: fecha, año, periodo, "sin_dividendos", divisa o país.
 * @param {"2024"} dato2 Opcional.
 * @param {"EUR"} dato3 Opcional.
 * @param {"DE"} dato4 Opcional.
 * @return El dato o la tabla pedida.
 * @customfunction
 */
function COTIZACIONES(codigo, opcion, dato1, dato2, dato3, dato4) {
  try {
    const pedido = separarReal_([opcion, dato1, dato2, dato3, dato4]);
    REAL_ = pedido.real;
    PAIS_ = pedido.pais;
    REAL_USADO_ = false;

    const sinDiv = separarSinDividendos_(pedido.args);
    SIN_DIVIDENDOS_ = sinDiv.sinDiv;
    SIN_DIVIDENDOS_USADO_ = false;

    const sinDivisa = separarDivisa_(sinDiv.args);
    DIVISA_ = sinDivisa.divisa;

    const args = sinDivisa.args;
    // El "cuándo" apunta a una celda vacía: en blanco, no otra cifra
    if (sinDivisa.primerVacio && admitePeriodo_(args[0])) return "";

    const resultado = calcular_.apply(null, [codigo].concat(args));
    // Mejor un error que dar como real una cifra sin descontar la inflación
    if (REAL_ && !REAL_USADO_ && resultado !== "") {
      throw new Error('"_REAL" solo sirve para rentabilidades y tablas');
    }
    if (SIN_DIVIDENDOS_ && !SIN_DIVIDENDOS_USADO_ && resultado !== "") {
      throw new Error('"sin_dividendos" solo sirve para rentabilidades, riesgo y "tabla"');
    }
    return resultado;
  } finally {
    DIVISA_ = "";
    REAL_ = false;
    PAIS_ = "ES";
    REAL_USADO_ = false;
    SIN_DIVIDENDOS_ = false;
    SIN_DIVIDENDOS_USADO_ = false;
  }
}

/**
 * Forma corta de COTIZACIONES. Ejemplo: =CT("IVV"; "actual")
 *
 * @param {"IVV"} codigo Código del activo en Yahoo Finance.
 * @param {"actual"} opcion Qué quieres saber. Sin ella, todo el histórico con eventos.
 * @param {"2019"} dato1 Opcional: fecha, año, periodo, "sin_dividendos", divisa o país.
 * @param {"2024"} dato2 Opcional.
 * @param {"EUR"} dato3 Opcional.
 * @param {"DE"} dato4 Opcional.
 * @return El dato o la tabla pedida.
 * @customfunction
 */
function CT(codigo, opcion, dato1, dato2, dato3, dato4) {
  return COTIZACIONES(codigo, opcion, dato1, dato2, dato3, dato4);
}

/**
 * Se ejecuta solo al editar. Una función personalizada no puede crear enlaces
 * ni dar formato, así que lo hace este disparador. El formato se pone al
 * introducir la fórmula: lo que cambies después a mano se respeta.
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const tope = Date.now() + 20000; // margen de seguridad bajo el límite de 30 s
  e.range.getFormulas().forEach((fila, i) => fila.forEach((formula, j) => {
    if (!formula) return;
    const celda = e.range.getCell(i + 1, j + 1);
    const nueva = conEnlace_(formula, celda);
    if (nueva) celda.setFormula(nueva);
    try {
      darFormato_(celda, formula, tope);
    } catch (err) {
      console.log("Sin formato: " + err); // el formato nunca debe estorbar
    }
  }));
}


/* ============================================================================
 *  CONFIGURACIÓN
 * ========================================================================== */

const URL_YAHOO_ = "https://es.finance.yahoo.com/quote/";
const FORMATOS_ = {
  PCT: "#,##0.00%",
  PRECIO: "#,##0.00####", // de 2 a 6 decimales, según el dato
  ENTERO: "#,##0",
  RATIO: "#,##0.00",
  FECHA: "dd/mm/yyyy",
  FECHA_HORA: "dd/mm/yyyy hh:mm"
};
const MONEDAS_ = "EUR|USD|GBP|JPY|CHF|CAD|AUD|NZD|SEK|NOK|DKK|HKD|SGD|CNY|INR|" +
  "BRL|MXN|ZAR|PLN|CZK|HUF|TRY|KRW|TWD|ILS|THB|IDR|RON";
// Países y agregados de Eurostat. Si alguno no tiene dato, queda en blanco.
const PAISES_ = ("AT BE BG HR CY CZ DK EE FI FR DE EL HU IE IT LV LT LU MT NL PL PT RO " +
  "SK SI ES SE IS NO CH UK US RS MK ME AL TR XK " +
  "EA EA19 EA20 EA21 EU EU27_2020 EEA").split(" ");
const ALIAS_PAIS_ = {
  GR: "EL", GB: "UK", EUROZONA: "EA", EZ: "EA", UE: "EU",
  USA: "US", ESPAÑA: "ES", ESPANA: "ES"
};
/** "YTD" o número (opcional) + días, semanas, meses o años. */
const UNIDADES_ = /^(\d*)(ANOS|ANO|A|YRS|YR|Y|MESES|MES|M|SEMANAS|SEMANA|SEM|S|W|DIAS|DIA|D)$/;
/** Clases de activo: campo de Yahoo, nombre y formas de pedirlo. */
const CLASES_ = [
  { campo: "cashPosition", nombre: "Efectivo", patron: /^(EFECTIVO|LIQUIDEZ)$/ },
  { campo: "stockPosition", nombre: "Acciones", patron: /^ACCION(ES)?$/ },
  { campo: "bondPosition", nombre: "Bonos", patron: /^BONOS?$/ },
  { campo: "otherPosition", nombre: "Otros", patron: /^OTROS?$/ },
  { campo: "preferredPosition", nombre: "Preferente", patron: /^PREFERENTES?$/ },
  { campo: "convertiblePosition", nombre: "Convertibles", patron: /^CONVERTIBLES?$/ }
];
const SECTORES_ = {
  technology: "Tecnología", financial_services: "Servicios financieros",
  healthcare: "Salud", consumer_cyclical: "Consumo cíclico",
  consumer_defensive: "Consumo defensivo", communication_services: "Comunicaciones",
  industrials: "Industria", energy: "Energía", utilities: "Servicios públicos",
  basic_materials: "Materiales básicos", realestate: "Inmobiliario"
};
const RATINGS_ = {
  us_government: "Gobierno de EE. UU.", aaa: "AAA", aa: "AA", a: "A", bbb: "BBB",
  bb: "BB", b: "B", below_b: "Inferior a B", other: "Otros"
};
let DIVISA_ = ""; // divisa pedida en la fórmula en curso
let REAL_ = false; // se pidió rentabilidad real
let PAIS_ = "ES";
let REAL_USADO_ = false;
let SIN_DIVIDENDOS_ = false;
let SIN_DIVIDENDOS_USADO_ = false;


/* ============================================================================
 *  1. LECTURA DE LA FÓRMULA
 * ========================================================================== */

/** ¿El tercer argumento de esta opción es un "cuándo" o un número de orden? */
function admitePeriodo_(opcion) {
  if (opcion === undefined || opcion === null) return false;
  const sufijos = new RegExp("_(" + MONEDAS_ + "|SIN[_\\s-]?DIVIDENDOS?|REAL)(?=_|$)", "gi");
  const o = String(opcion).trim()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(sufijos, "");
  return /^(rentabilidad(_anualizad[oa])?|anualizad[oa]|dividendos(_sobre_compra)?|volatilidad|max(_fecha)?|min(_fecha)?|(maximo|max)_drawd[oa]wn|drawd[oa]wn_actual|tabla(_dividendos|_yield)?|yield|cierre|posicion|concentracion|sector|porcentaje_sector|grafica)$/i.test(o);
}

/** Interpreta la opción pedida y llama a quien la calcula. */
function calcular_(codigo, opcion, fecha1, fecha2) {
  if (!codigo) return "";
  if (/^\s*GR[AÁ]FICA/i.test(String(codigo))) {
    throw new Error('Vuelve a introducir la fórmula o usa =SPARKLINE(CT(código; "grafica"; periodo))');
  }
  codigo = String(codigo).trim().toUpperCase();

  if (DIVISA_ && /^(AUM|NAV)$/i.test(String(opcion).trim())) {
    throw new Error("AUM y NAV no se convierten: Yahoo no indica en qué divisa los da");
  }

  // Las celdas vacías de más se ignoran: ("2022"; M8; N8) es igual que ("2022")
  [fecha1, fecha2] = [fecha1, fecha2].filter(x => x !== "" && x !== null && x !== undefined);

  // Solo el código: histórico completo
  if (opcion === undefined) return tabla_(codigo, "", "");

  // Celda de fecha vacía: no devolver nada (evita volcar el histórico por error)
  if (opcion === "" || opcion === null) return "";

  // Una fecha que viene de una celda se pasa a texto "aaaa-mm-dd"
  const esCeldaFecha = Object.prototype.toString.call(opcion) === "[object Date]";
  let texto = (esCeldaFecha ? fechaISO_(opcion) : String(opcion)).trim().toUpperCase();

  const rango = rango_(codigo, texto, fecha1, fecha2);
  if (rango !== null) return rango;

  // Forma separada: ("MAX"; "52S") equivale a ("MAX_52S")
  const unido = unir_(texto, fecha1);
  if (unido === "") return "";
  if (unido) {
    texto = unido;
    fecha1 = undefined;

    // Tercer trozo: ("RENTABILIDAD"; "2022"; "3T")
    const otro = unir_(texto, fecha2);
    if (otro === "") return "";
    if (otro) {
      texto = otro;
      fecha2 = undefined;
    }
  }

  if (texto === "ACTUAL") return actual_(codigo).p;

  if (texto === "ACTUAL_FECHA") return fechaActual_(codigo);

  // onEdit convierte "LINK" en un hipervínculo; la dirección es el resultado de reserva
  if (texto === "LINK" || texto === "URL") {
    return URL_YAHOO_ + encodeURIComponent(codigo) + "/";
  }

  if (texto === "HOLDINGS") return holdings_(codigo);

  if (texto === "NOMBRE") return nombre_(codigo);
  if (texto === "TER") return ter_(codigo);
  if (texto === "PER") {
    // Yahoo solo da el actual: un año o una fecha no deben ignorarse
    if (fecha1 !== undefined) {
      throw new Error("Solo está disponible el PER actual");
    }
    return per_(codigo);
  }
  if (texto === "AUM") return aum_(codigo);
  if (texto === "DIVISA") return divisa_(codigo);

  // Sin el número o el año no hay nada que calcular
  if (/^(POSICI[OÓ]N|SECTOR|PORCENTAJE_SECTOR|CIERRE)$/.test(texto)) return "";

  const dd = texto.match(/^DIVIDENDOS(_SOBRE_COMPRA)?$/);
  if (dd) {
    if (!fecha1 || !fecha2) return "";
    return dividendosEntreFechas_(codigo, fecha1, fecha2, Boolean(dd[1]));
  }

  const entre = texto.match(/^(ANUALIZAD[OA]|RENTABILIDAD)(_ANUALIZAD[OA])?$/);
  if (entre) {
    // Sin ningún periodo: desde el primer dato
    if (fecha1 === undefined && fecha2 === undefined) {
      const anual = /^ANUAL/.test(entre[1]) || Boolean(entre[2]);
      return inicio_(codigo, anual ? "RENTABILIDAD_ANUALIZADA" : "RENTABILIDAD", SIN_DIVIDENDOS_);
    }
    if (!fecha1 || !fecha2) return "";
    const hastaHoy = String(fecha2).trim().toUpperCase() === "ACTUAL";
    const ini = fechaISO_(fecha1);
    const fin = hastaHoy ? "9999-12-31" : fechaISO_(fecha2);
    if (!hastaHoy && fin > hoyISO_()) throw new Error("Fecha futura: " + fin);
    if (ini >= fin) throw new Error("La fecha inicial debe ser anterior a la final");
    const anualizar = /^ANUAL/.test(entre[1]) || Boolean(entre[2]);
    return rentabilidad_(codigo, ini, fin, SIN_DIVIDENDOS_, anualizar);
  }

  const rent = periodo_(codigo, texto);
  if (rent !== null) {
    // Mejor un error que ignorar un argumento y dar otra cifra
    const sobra = [fecha1, fecha2].find(x =>
      x !== undefined && x !== null && x !== "");
    if (sobra !== undefined) throw new Error('No entiendo "' + sobra + '" junto a "' + opcion + '"');
    return rent;
  }

  // Dos fechas: tabla del periodo. Una fecha: cierre de ese día.
  if (fecha1) return tabla_(codigo, opcion, fecha1);
  return valorEn_(codigo, fechaISO_(opcion)).p;
}

/** Quita "_REAL" y el código de país de los argumentos. */
function separarReal_(args) {
  const sufijo = /_REAL(?=_|$)/i;
  const real = args.some(x => typeof x === "string" && sufijo.test(x.trim()));
  let pais = "ES";
  if (!real) return { real: false, pais: pais, args: args };

  const limpios = args.map(x => {
    if (typeof x !== "string") return x;
    const t = x.trim().toUpperCase();
    const codigo = ALIAS_PAIS_[t] || t;
    if (PAISES_.indexOf(codigo) >= 0) { pais = codigo; return undefined; }
    return x.trim().replace(sufijo, "");
  });
  if (limpios[0] === undefined) limpios.shift();
  // El hueco que deja el país no debe desplazar a los demás argumentos ni ocultar celdas vacías
  const sinHuecos = limpios.filter((x, i) =>
    i === 0 || (x !== null && x !== undefined));
  return { real: true, pais: pais, args: sinHuecos };
}

/** Quita "sin_dividendos" (como sufijo o argumento suelto) de los argumentos. */
function separarSinDividendos_(args) {
  const sola = /^SIN[_\s-]?DIVIDENDOS?$/i;
  const sufijo = /_SIN[_\s-]?DIVIDENDOS?(?=_|$)/i;
  let sinDiv = false;

  const limpios = args.map(x => {
    if (typeof x !== "string") return x;
    const t = x.trim();
    if (sola.test(t)) { sinDiv = true; return undefined; }
    if (!sufijo.test(t)) return x;
    sinDiv = true;
    return t.replace(sufijo, "");
  });
  if (limpios[0] === undefined && sinDiv &&
      limpios.slice(1).some(x => x !== "" && x !== null && x !== undefined)) {
    limpios.shift();
  }
  const sinHuecos = limpios.filter((x, i) =>
    i === 0 || (x !== null && x !== undefined));
  return { sinDiv: sinDiv, args: sinHuecos };
}

/** Quita la divisa de los argumentos, sea un sufijo o un argumento suelto. */
function separarDivisa_(args) {
  const sola = new RegExp("^(" + MONEDAS_ + ")$", "i");
  const sufijo = new RegExp("_(" + MONEDAS_ + ")(?=_|$)", "i");
  let divisa = "";

  const limpios = args.map(x => {
    if (typeof x !== "string") return x;
    const t = x.trim();
    if (sola.test(t)) { divisa = t.toUpperCase(); return undefined; }
    const m = t.match(sufijo);
    if (!m) return x;
    divisa = m[1].toUpperCase();
    return t.replace(sufijo, "");
  });
  // Si la opción era solo la divisa, los demás argumentos avanzan un puesto
  if (limpios[0] === undefined && divisa &&
      limpios.slice(1).some(x => x !== null && x !== undefined)) {
    limpios.shift();
  }
  const sinHuecos = limpios.filter((x, i) =>
    i === 0 || (x !== null && x !== undefined));
  const primerVacio = sinHuecos[1] === "";
  // Se quitan los huecos antes de recortar, para no perder ninguna fecha
  const resto = sinHuecos.slice(1).filter(x => x !== "");
  if (resto.length > 2) throw new Error("Sobran argumentos en la fórmula");
  return { divisa: divisa, args: [sinHuecos[0]].concat(resto), primerVacio: primerVacio };
}

/**
 * Junta opción y periodo dados por separado.
 * Devuelve null si no es ese caso y "" si la celda del periodo está vacía.
 */
function unir_(opcion, parametro) {
  const limpiar = x => String(x).trim().toUpperCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, "");
  if (typeof parametro !== "string" && typeof parametro !== "number") return null;

  const o = limpiar(opcion);
  const admitePeriodo = /^(RENTABILIDAD(_ANUALIZAD[OA])?|ANUALIZAD[OA]|(MAXIMO|MAX)_DRAWD[OA]WN|DRAWD[OA]WN_ACTUAL|MAX_FECHA|MIN_FECHA|MAX|MIN|DIVIDENDOS_SOBRE_COMPRA|TABLA_DIVIDENDOS|TABLA_YIELD|TABLA|GRAFICA|VOLATILIDAD|CONCENTRACION|POSICION|SECTOR|PORCENTAJE_SECTOR|DIVIDENDOS|YIELD|CIERRE)$/.test(o);
  const esAnio = /^(?:(?:RENTABILIDAD(?:_ANUALIZAD[OA])?|ANUALIZAD[OA]|(?:MAXIMO|MAX)_DRAWD[OA]WN|DRAWD[OA]WN_ACTUAL|MAX_FECHA|MIN_FECHA|MAX|MIN|DIVIDENDOS(?:_SOBRE_COMPRA)?|TABLA_DIVIDENDOS|GRAFICA|VOLATILIDAD)_)?(19|20)\d{2}$/.test(o);
  if (parametro === "") return admitePeriodo || esAnio ? "" : null;

  const p = limpiar(parametro);
  // ("RENTABILIDAD"; "INICIO"), ("TABLA_DIVIDENDOS"; "INICIO"), ("FECHA"; "INICIO")...
  if (p === "INICIO" && /^(MAX|MIN|MAX_FECHA|MIN_FECHA|(MAXIMO|MAX)_DRAWD[OA]WN|DRAWD[OA]WN_ACTUAL|DIVIDENDOS|DIVIDENDOS_SOBRE_COMPRA|TABLA_DIVIDENDOS|GRAFICA|VOLATILIDAD|FECHA|ANUALIZAD[OA]|RENTABILIDAD(_ANUALIZAD[OA])?)$/.test(o)) {
    return o + "_INICIO";
  }

  // Año + trimestre o mes: ("2022"; "3T") o ("2022"; 8)
  const mes = /^(0?[1-9]|1[0-2])$/.test(p);
  const trimestre = /^([1-4][TQ]|[TQ][1-4])$/.test(p);
  if (esAnio && (mes || trimestre)) return o + "_" + p;
  if ((mes || trimestre) && /^(19|20)\d{2}_CIERRE$/.test(o)) {
    return o.replace("_CIERRE", "_" + p + "_CIERRE");
  }
  const esPeriodo = /^(YTD|MES|(19|20)\d{2}([_-](\d{1,2}|[1-4][TQ]|[TQ][1-4]))?|\d*(ANOS|ANO|A|YRS|YR|Y|MESES|MES|M|SEMANAS|SEMANA|SEM|S|W|DIAS|DIA|D)|\d{1,3})$/.test(p);
  if (!admitePeriodo || !esPeriodo) return null;

  if (o === "CIERRE") return p + "_CIERRE";
  if (/^ANUALIZAD[OA]$/.test(o)) return "RENTABILIDAD_ANUALIZADA_" + p;
  return o + "_" + p;
}

/**
 * Opciones con principio y fin: ("MAX"; "2019"; "2024"), ("125S"; fecha),
 * ("RENTABILIDAD"; "3A"; fecha)... Devuelve null si no es ese caso.
 */
function rango_(codigo, texto, a1, a2) {
  const limpiar = x => String(x).trim().toUpperCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, "");
  const o = limpiar(texto);

  // Yield a una fecha concreta
  if (o === "YIELD" && a1 !== undefined && a2 === undefined) {
    const dia = limite_(a1, true);
    return dia && !dia.natural ? yield_(codigo, dia.f) : null;
  }

  const m = o.match(/^(RENTABILIDAD_ANUALIZAD[OA]|RENTABILIDAD|ANUALIZAD[OA]|MAXIMO_DRAWD[OA]WN|MAX_DRAWD[OA]WN|DRAWD[OA]WN_ACTUAL|MAX_FECHA|MIN_FECHA|MAX|MIN|DIVIDENDOS_SOBRE_COMPRA|DIVIDENDOS|TABLA_DIVIDENDOS|TABLA_YIELD|TABLA|GRAFICA|VOLATILIDAD)(?:_(.+))?$/);
  const metrica = m ? m[1] : "";
  let a, b;
  if (m && !m[2]) {
    a = a1;
    b = a2;
  } else {
    if (a2 !== undefined) return null;
    a = m ? m[2] : o;
    b = a1;
  }
  if (a === undefined || b === undefined) return null;

  const fin = limite_(b, true);
  if (!fin) return null;
  const duracion = typeof a === "string" && esPeriodo_(limpiar(a));
  if (/^TABLA/.test(metrica) && typeof a === "string" && limpiar(a) === "YTD") {
    throw new Error('En "tabla", indica una frecuencia como "1a", "6m" o "3m"');
  }
  const hoy = hoyISO_();
  let ini;
  if (duracion) {
    const ref = fin.f === "9999-12-31" ? actual_(codigo).f : fin.f < hoy ? fin.f : hoy;
    ini = { f: inicioPeriodo_(ref, limpiar(a)), natural: limpiar(a) === "YTD" };
  } else {
    ini = limite_(a, false);
  }
  if (!ini) return null;
  if (fin.natural) {
    if (limite_(b, false).f >= hoy) throw new Error("Periodo futuro: " + b);
  } else if (fin.f !== "9999-12-31" && fin.f > hoy) {
    throw new Error("Fecha futura: " + fin.f);
  }
  if (ini.f >= hoy || ini.f >= fin.f) {
    throw new Error("El inicio debe ser anterior al final");
  }

  if (metrica === "GRAFICA") return columnaPrecios_(codigo, ini.f, fin.f, true);
  if (metrica === "VOLATILIDAD") return volatilidad_(codigo, ini.f, fin.f, SIN_DIVIDENDOS_);
  if (metrica === "TABLA_DIVIDENDOS") {
    // Como "dividendos": el del día de partida no cuenta
    return tablaDividendos_(codigo, restarDias_(ini.f, -1), fin.f);
  }
  if (metrica === "TABLA_YIELD") {
    return duracion
      ? tablaYield_(codigo, limpiar(a), "1900-01-01", fin.f)
      : tablaYield_(codigo, "1A", ini.f, fin.f);
  }
  if (metrica === "TABLA") {
    // Con duración, "6M" es la frecuencia de las filas
    return duracion
      ? resumen_(codigo, limpiar(a), SIN_DIVIDENDOS_, "1900-01-01", fin.f)
      : resumen_(codigo, "1A", SIN_DIVIDENDOS_, ini.f, fin.f);
  }
  if (/^DIVIDENDOS/.test(metrica)) {
    const suma = dividendos_(codigo, restarDias_(ini.f, -1), fin.f < hoy ? fin.f : hoy);
    if (metrica === "DIVIDENDOS") return suma;
    return Math.round(suma / valorEn_(codigo, ini.f).p * 1e6) / 1e6;
  }
  if (/^(MAX|MIN|DRAWD)|DRAWD/.test(metrica)) {
    const tipo = /ACTUAL$/.test(metrica) ? "DD_ACTUAL" : /DRAWD/.test(metrica) ? "DD_MAXIMO" : metrica;
    return nivel_(codigo, tipo, { ini: ini.f, fin: fin.f, natural: ini.natural }, SIN_DIVIDENDOS_);
  }
  if (!metrica && !SIN_DIVIDENDOS_) {
    const evDesde = duracion || ini.natural ? restarDias_(ini.f, -1) : ini.f;
    return tabla_(codigo, ini.f, fin.f, true, evDesde);
  }
  return rentabilidad_(codigo, ini.f, fin.f, SIN_DIVIDENDOS_, /ANUALIZAD/.test(metrica));
}

/** Año, mes, trimestre o fecha como límite de un rango. null si no lo es. */
function limite_(valor, esFin) {
  if (valor instanceof Date || (typeof valor === "number" && valor >= 10000)) {
    return { f: fechaISO_(valor), natural: false };
  }
  const s = String(valor).trim().toUpperCase();
  if (s === "ACTUAL" && esFin) return { f: "9999-12-31", natural: false };

  const m = s.match(/^((?:19|20)\d{2})(?:[_-](?:(0?[1-9]|1[0-2])|([1-4])[TQ]|[TQ]([1-4])))?$/);
  if (m) {
    const anio = Number(m[1]);
    const trimestre = Number(m[3] || m[4] || 0);
    const primero = m[2] ? Number(m[2]) - 1 : trimestre ? 3 * (trimestre - 1) : 0;
    const ultimo = Number(m[2] || 0) || (trimestre ? 3 * trimestre : 12);
    // El rango parte del último cierre anterior al periodo inicial
    const f = new Date(Date.UTC(anio, esFin ? ultimo : primero, 0)).toISOString().slice(0, 10);
    return { f: f, natural: true };
  }
  if (/^(\d{1,2}[\/-]\d{1,2}[\/-](\d{2}|\d{4})|\d{4}-\d{2}-\d{2})$/.test(s)) {
    return { f: fechaISO_(s), natural: false };
  }
  return null;
}

/**
 * Opciones por periodo: cierres, máximos, mínimos, caída, listas de precios y rentabilidades.
 * Devuelve null si el texto no es ninguna de ellas.
 */
function periodo_(codigo, texto) {
  // Sin espacios ni tildes: "Caída_desde_máximo" = "CAIDA_DESDE_MAXIMO"
  let t = texto.replace(/\s+/g, "").normalize("NFD").replace(/[\u0300-\u036f]/g, "");

  if (t === "INICIO") {
    return SIN_DIVIDENDOS_
      ? inicio_(codigo, "RENTABILIDAD", true)
      : tabla_(codigo, "", "");
  }

  const cn = t.match(/^CONCENTRACION(?:_(\d+))?$/);
  if (cn) return concentracion_(codigo, cn[1] ? Number(cn[1]) : 10);

  const ps = t.match(/^POSICION_(\d+)$/);
  if (ps) return posicion_(codigo, Number(ps[1]));

  if (t === "YIELD") return yield_(codigo);
  if (t === "COMPOSICION") return composicion_(codigo);
  if (t === "SECTORES") return reparto_(codigo, "sectorWeightings", SECTORES_);
  const sc = t.match(/^(PORCENTAJE_)?SECTOR_(\d+)$/);
  if (sc) return sector_(codigo, Number(sc[2]), Boolean(sc[1]));
  if (t === "CALIDAD_CREDITICIA") return reparto_(codigo, "bondRatings", RATINGS_);
  const clase = CLASES_.find(c => c.patron.test(t));
  if (clase) return clase_(codigo, clase);

  if (t === "NAV") return nav_(codigo);
  if (t === "ROTACION") return rotacion_(codigo);
  if (t === "FECHA_LANZAMIENTO") return lanzamiento_(codigo);
  if (t === "VOLUMEN") return volumen_(codigo);
  const gr = t.match(/^GRAFICA(?:_(.+))?$/);
  if (gr) return grafica_(codigo, gr[1]);

  const vo = t.match(/^VOLATILIDAD(?:_(.+))?$/);
  if (vo) return volatilidadPeriodo_(codigo, vo[1] || "1A", SIN_DIVIDENDOS_);

  const td = t.match(/^TABLA_DIVIDENDOS(?:_(.+))?$/);
  if (td) {
    const r = intervalo_(codigo, td[1]);
    const hoy = hoyISO_();
    const ini = r.completo ? r.ini : restarDias_(r.ini, -1);
    const fin = r.fin < hoy ? r.fin : hoy;
    return tablaDividendos_(codigo, ini, fin);
  }

  const ty = t.match(/^TABLA_YIELD(?:_(.+))?$/);
  if (ty) return tablaYield_(codigo, ty[1] || "1A", null, null);

  const tb = t.match(/^TABLA(?:_(.+))?$/);
  if (tb) return resumen_(codigo, tb[1] || "1A", SIN_DIVIDENDOS_);

  const c = t.match(/^((?:19|20)\d{2}(?:[_-](?:\d{1,2}|[1-4][TQ]|[TQ][1-4]))?)_CIERRE$/);
  if (c) return cierre_(codigo, c[1]);
  if (/_CIERRE$/.test(t)) throw new Error('"cierre" solo admite un año, trimestre o mes');

  // Admite la grafía DRAWDAWN. Los drawdown van antes que MAX en el patrón.
  const e = t.match(/^((?:MAXIMO|MAX)_DRAWD[OA]WN|DRAWD[OA]WN_ACTUAL|MAX_FECHA|MIN_FECHA|MAX|MIN)(?:_(.+))?$/);
  if (e) {
    let tipo = e[1];
    if (/DRAWD/.test(tipo)) tipo = /ACTUAL$/.test(tipo) ? "DD_ACTUAL" : "DD_MAXIMO";
    return extremo_(codigo, tipo, e[2], SIN_DIVIDENDOS_);
  }

  const ini = t.match(/^(FECHA|ANUALIZAD[OA]|RENTABILIDAD|RENTABILIDAD_ANUALIZAD[OA])_INICIO$/);
  if (ini) {
    const tipoIni = /ANUALIZAD/.test(ini[1]) ? "RENTABILIDAD_ANUALIZADA" : ini[1];
    return inicio_(codigo, tipoIni, SIN_DIVIDENDOS_);
  }

  const dp = t.match(/^(DIVIDENDOS_SOBRE_COMPRA|DIVIDENDOS)_(.+)$/);
  if (dp) return dividendosPeriodo_(codigo, dp[2], dp[1] !== "DIVIDENDOS");

  const dv = t.match(/^YIELD_((?:19|20)\d{2})$/);
  if (dv) return yieldAnual_(codigo, Number(dv[1]));

  // Prefijos "RENTABILIDAD_", "RENTABILIDAD_ANUALIZADA_" y "ANUALIZADA_"
  const pre = t.match(/^(?:RENTABILIDAD(_ANUALIZAD[OA])?|(ANUALIZAD[OA]))_(.+)$/);
  const anualizar = Boolean(pre && (pre[1] || pre[2]));
  if (pre) t = pre[3];
  if (/_ANUALIZAD[OA]$/.test(t)) {
    throw new Error('Escríbelo como "rentabilidad_anualizada_' + (SIN_DIVIDENDOS_ ? "sin_dividendos_" : "") +
      t.replace(/_ANUALIZAD[OA]$/, "").toLowerCase() + '"');
  }

  // Año, mes ("2024_08") o trimestre ("2024_3T") naturales
  const nat = t.match(/^((?:19|20)\d{2})(?:[_-](?:(\d{1,2})|([1-4])[TQ]|[TQ]([1-4])))?$/);
  if (nat) {
    const anio = Number(nat[1]);
    const mes = nat[2] ? Number(nat[2]) : null;
    const trimestre = Number(nat[3] || nat[4] || 0);
    if (mes !== null && (mes < 1 || mes > 12)) throw new Error("Mes no válido: " + mes);

    const primero = mes ? mes - 1 : trimestre ? 3 * (trimestre - 1) : 0; // 0 = enero
    const ultimo = mes || (trimestre ? 3 * trimestre : 12);
    // Parte del último cierre anterior al periodo
    const desde = new Date(Date.UTC(anio, primero, 0)).toISOString().slice(0, 10);
    const hasta = new Date(Date.UTC(anio, ultimo, 0)).toISOString().slice(0, 10);
    if (desde >= hoyISO_()) throw new Error("Periodo futuro: " + t);
    if (!pre && !SIN_DIVIDENDOS_) return tabla_(codigo, desde, hasta, true, restarDias_(desde, -1));
    return rentabilidad_(codigo, desde, hasta, SIN_DIVIDENDOS_, anualizar);
  }

  if (!esPeriodo_(t)) return null;
  const fin = actual_(codigo).f;
  const desde = inicioPeriodo_(fin, t);
  if (!pre && !SIN_DIVIDENDOS_) return tabla_(codigo, desde, "9999-12-31", true, restarDias_(desde, -1));
  return rentabilidad_(codigo, desde, "9999-12-31", SIN_DIVIDENDOS_, anualizar);
}

/** ¿Es "YTD" o un número de días, semanas, meses o años? */
function esPeriodo_(t) {
  return t === "YTD" || UNIDADES_.test(t);
}

/** Fecha de la que parte un periodo que termina en fechaFinal. */
function inicioPeriodo_(fechaFinal, t) {
  if (t === "YTD") return (Number(fechaFinal.slice(0, 4)) - 1) + "-12-31";

  const m = t.match(UNIDADES_);
  const n = Number(m[1] || 1);
  if (!n) throw new Error("Periodo no válido: " + t);
  const unidad = m[2];

  if (unidad.charAt(0) === "D") return restarDias_(fechaFinal, n);
  if (unidad.charAt(0) === "S" || unidad === "W") return restarDias_(fechaFinal, 7 * n);
  return restarMeses_(fechaFinal, unidad.charAt(0) === "M" ? n : 12 * n);
}


/* ============================================================================
 *  2. PRECIOS
 * ========================================================================== */

/** Última cotización disponible: {p, f}. */
function actual_(codigo) {
  const hace20 = new Date(Date.now() - 20 * 86400000).toISOString().slice(0, 10);
  const datos = serie_(codigo, hace20, "9999-12-31");
  if (!datos.length) throw new Error("Sin datos recientes para " + codigo);
  const dato = datos[datos.length - 1];
  dato.meta = datos.meta;
  return dato;
}

/**
 * Fecha de la última valoración.
 * Fondos: solo fecha. Resto (acciones, ETF...): fecha y hora.
 */
function fechaActual_(codigo) {
  const dato = actual_(codigo);
  const meta = dato.meta;
  if (meta.instrumentType === "MUTUALFUND" || !meta.regularMarketTime) {
    const zona = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    return Utilities.parseDate(dato.f, zona, "yyyy-MM-dd");
  }
  return new Date(meta.regularMarketTime * 1000);
}

/** Cierre en una fecha; si ese día no hay dato, el anterior disponible. */
function valorEn_(codigo, objetivo) {
  if (objetivo > hoyISO_()) throw new Error("Fecha futura: " + objetivo);

  const cache = CacheService.getScriptCache();
  const clave = "vh|" + codigo + "|" + objetivo + "|" + DIVISA_;
  const guardado = cache.get(clave);
  if (guardado && guardado.charAt(0) === "{") return JSON.parse(guardado);

  // 20 días de margen para festivos y fondos que publican con retraso
  const base = Date.parse(objetivo + "T00:00:00Z");
  const desde = new Date(base - 20 * 86400000).toISOString().slice(0, 10);
  const datos = serie_(codigo, desde, objetivo);
  if (!datos.length) throw new Error("Sin datos para " + codigo + " en " + objetivo);

  const dato = datos[datos.length - 1];
  // Fechas antiguas: 6 h de caché. Fechas recientes: 15 min.
  cache.put(clave, JSON.stringify(dato), Date.now() - base > 5 * 86400000 ? 21600 : 900);
  return dato;
}

/** Último cierre de un año, trimestre o mes. */
function cierre_(codigo, periodo) {
  const r = intervalo_(codigo, periodo);
  const datos = serie_(codigo, restarDias_(r.ini, -1), r.fin);
  if (!datos.length) throw new Error("Sin datos para " + codigo + " en ese periodo");
  return datos[datos.length - 1].p;
}

/**
 * Tabla de fecha, cierre y, si los hay en el rango, dividendo y eventos.
 * Si conBase es true, incluye el último cierre <= desde y muestra eventos desde evDesde.
 */
function tabla_(codigo, desde, hasta, conBase, evDesde) {
  const ini = desde ? fechaISO_(desde) : "1900-01-01";
  const fin = hasta ? fechaISO_(hasta) : "9999-12-31";
  if (ini > fin) throw new Error("La fecha inicial es posterior a la final");

  const descargaIni = conBase ? restarDias_(ini, 20) : ini;
  const datos = serie_(codigo, descargaIni, fin);

  let seriePrecios = datos;
  if (conBase) {
    const previos = datos.filter(d => d.f <= ini).length;
    seriePrecios = previos ? datos.slice(previos - 1) : datos;
  }

  const porFecha = new Map();
  seriePrecios.forEach(d => porFecha.set(d.f, {
    p: d.p,
    div: 0,
    tieneDiv: false,
    eventos: []
  }));

  const asegurar = f => {
    if (!porFecha.has(f)) {
      porFecha.set(f, { p: "", div: 0, tieneDiv: false, eventos: [] });
    }
    return porFecha.get(f);
  };

  const inicioEventos = evDesde || ini;
  let hayDividendos = false;
  let hayEventos = false;

  (datos.eventos || []).forEach(ev => {
    if (ev.f < inicioEventos || ev.f > fin) return;
    const fila = asegurar(ev.f);
    if (ev.tipo === "DIV") {
      fila.div += ev.importe;
      fila.tieneDiv = true;
      hayDividendos = true;
    } else if (ev.tipo === "CAPGAIN") {
      fila.eventos.push("Ganancia de capital: " + (Math.round(ev.importe * 1e6) / 1e6));
      hayEventos = true;
    } else {
      fila.eventos.push(ev.texto);
      hayEventos = true;
    }
  });

  const filas = Array.from(porFecha.keys()).sort().map(f => {
    const x = porFecha.get(f);
    const base = [
      Date.parse(f + "T00:00:00Z") / 86400000 + 25569, // número de serie de Sheets
      x.p
    ];
    if (hayDividendos) base.push(x.tieneDiv ? Math.round(x.div * 1e6) / 1e6 : "");
    if (hayEventos) base.push(x.eventos.join(" | "));
    return base;
  });

  if (!filas.length) throw new Error("Sin datos para " + codigo + " en ese periodo");
  const cabecera = ["Fecha", "Cierre"];
  if (hayDividendos) cabecera.push("Dividendo");
  if (hayEventos) cabecera.push("Eventos");
  return [cabecera].concat(filas);
}


/* ============================================================================
 *  3. RENTABILIDAD Y RIESGO
 * ========================================================================== */

/**
 * Rentabilidad entre el cierre de "desde" (o el anterior) y el de "hasta".
 * Los dos precios salen de la misma descarga para que el ajuste sea coherente.
 */
function rentabilidad_(codigo, desde, hasta, sinDiv, anualizar) {
  const margen = restarDias_(desde, 20);
  const datos = serie_(codigo, margen, hasta);
  const previos = datos.filter(d => d.f <= desde);
  if (!previos.length) throw new Error("Sin datos para " + codigo + " en " + desde);

  const inicio = previos[previos.length - 1];
  const final = datos[datos.length - 1];
  let r = valor_(final, sinDiv) / valor_(inicio, sinDiv);
  if (REAL_) {
    const inflacion = inflacion_(inicio.f, final.f);
    if (inflacion === null) return "";
    r /= inflacion;
  }
  if (!anualizar) return r - 1;

  const dias = (Date.parse(final.f) - Date.parse(inicio.f)) / 86400000;
  if (dias <= 0) throw new Error("No hay datos suficientes para anualizar");
  return Math.pow(r, 365.25 / dias) - 1;
}

/** Fecha, rentabilidad o anualizada desde la primera cotización disponible. */
function inicio_(codigo, tipo, sinDiv) {
  const datos = serie_(codigo, "1900-01-01", "9999-12-31");
  if (!datos.length) throw new Error("Sin datos para " + codigo);
  exigirCompleta_(datos);
  const primero = datos[0];
  const final = datos[datos.length - 1];

  if (tipo === "FECHA") {
    const zona = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    return Utilities.parseDate(primero.f, zona, "yyyy-MM-dd");
  }

  let r = valor_(final, sinDiv) / valor_(primero, sinDiv);
  if (REAL_) {
    const inflacion = inflacion_(primero.f, final.f);
    if (inflacion === null) return "";
    r /= inflacion;
  }
  if (tipo === "RENTABILIDAD") return r - 1;

  const dias = (Date.parse(final.f) - Date.parse(primero.f)) / 86400000;
  if (dias <= 0) throw new Error("No hay datos suficientes para anualizar");
  return Math.pow(r, 365.25 / dias) - 1;
}

/**
 * Último dato de cada periodo, del más reciente al más antiguo.
 * Los periodos son naturales (meses, trimestres, semestres, años, semanas);
 * si son de varias semanas, días o una cifra de meses como 5, se cuentan
 * hacia atrás desde el último dato.
 */
function cierresPorPeriodo_(codigo, periodo, ini, fin) {
  const m = periodo.match(UNIDADES_);
  const n = m ? Number(m[1] || 1) : 0;
  if (!n) throw new Error("Periodo de tabla no válido: " + periodo);
  const unidad = /^D/.test(m[2]) ? "D" : /^(S|W)/.test(m[2]) ? "S" : /^M/.test(m[2]) ? "M" : "A";

  // Con fecha inicial se incluye el último cierre anterior, que es la base
  const hasta = fin || "9999-12-31";
  const datos = ini
    ? serieConBase_(codigo, ini, hasta)
    : serie_(codigo, "1900-01-01", hasta);
  if (!datos.length) throw new Error("Sin datos para " + codigo);

  // Posición de una fecha medida en días, semanas, meses o años
  const posicion = f => {
    const dias = Date.parse(f) / 86400000;
    if (unidad === "D") return dias;
    if (unidad === "S") return Math.floor((dias + 3) / 7); // semanas de lunes a domingo
    const anio = Number(f.slice(0, 4));
    return unidad === "A" ? anio : anio * 12 + Number(f.slice(5, 7)) - 1;
  };
  const ultima = posicion(datos[datos.length - 1].f);
  const natural = unidad === "M" && 12 % n === 0;
  const grupo = f => natural
    ? Math.floor(posicion(f) / n)
    : Math.floor((ultima - posicion(f)) / n);

  // La serie va en orden ascendente: en cada grupo queda el último dato
  const porGrupo = new Map();
  datos.forEach(d => porGrupo.set(grupo(d.f), d));
  const cierres = Array.from(porGrupo.values()).reverse();
  cierres.dividendos = (datos.eventos || []).filter(ev => ev.tipo === "DIV");
  return cierres;
}

/** Tabla de fecha, cotización, dividendos (si los hay) y rentabilidad de cada periodo. */
function resumen_(codigo, periodo, sinDiv, ini, fin) {
  const quitarDiv = Boolean(sinDiv || SIN_DIVIDENDOS_);
  if (quitarDiv) SIN_DIVIDENDOS_USADO_ = true;
  if (REAL_) REAL_USADO_ = true;

  const cierres = cierresPorPeriodo_(codigo, periodo, ini, fin);
  const pagos = !quitarDiv && cierres.length > 1
    ? cierres.dividendos
    : [];

  const divs = cierres.map((d, i) => {
    const anterior = cierres[i + 1];
    if (!anterior || !pagos.length) return "";
    const suma = pagos
      .filter(p => p.f > anterior.f && p.f <= d.f)
      .reduce((total, p) => total + p.importe, 0);
    return suma > 0 ? Math.round(suma * 1e6) / 1e6 : "";
  });
  const hayDividendos = divs.some(v => v !== "");

  const filas = cierres.map((d, i) => {
    const anterior = cierres[i + 1];
    const fila = [
      Date.parse(d.f + "T00:00:00Z") / 86400000 + 25569,
      d.p
    ];
    if (hayDividendos) fila.push(divs[i]);
    fila.push(anterior ? variacion_(anterior, d, quitarDiv) : "");
    return fila;
  });

  const titulo = REAL_ ? "Rentabilidad real" : "Rentabilidad";
  const cabecera = ["Fecha", "Cotización"];
  if (hayDividendos) cabecera.push("Dividendos");
  cabecera.push(titulo);
  return [cabecera].concat(filas);
}

/** Variación entre dos datos de una tabla, real si se ha pedido. */
function variacion_(antes, despues, sinDiv) {
  let r = valor_(despues, sinDiv) / valor_(antes, sinDiv);
  if (REAL_) {
    const inflacion = inflacion_(antes.f, despues.f);
    if (inflacion === null) return "";
    r /= inflacion;
  }
  return r - 1;
}

/** Precio de cierre, o precio ajustado por dividendos (rentabilidad total). */
function valor_(dato, sinDiv) {
  if (sinDiv || SIN_DIVIDENDOS_) {
    SIN_DIVIDENDOS_USADO_ = true;
    return dato.p;
  }
  if (dato.a == null) {
    throw new Error('Yahoo no da el precio ajustado por dividendos: añade "sin_dividendos"');
  }
  return dato.a;
}

/** Traduce un "cuándo" suelto ("5A", "YTD", "2024_3T", "INICIO") a dos fechas. */
function intervalo_(codigo, periodo) {
  if (!periodo || periodo === "INICIO") {
    return { ini: "1900-01-01", fin: "9999-12-31", completo: true };
  }
  if (esPeriodo_(periodo)) {
    const ini = inicioPeriodo_(actual_(codigo).f, periodo);
    return { ini: ini, fin: "9999-12-31", natural: periodo === "YTD" };
  }
  const limite = limite_(periodo, false);
  if (!limite || !limite.natural) throw new Error("Periodo no válido: " + periodo);
  if (limite.f >= hoyISO_()) throw new Error("Periodo futuro: " + periodo);
  return { ini: limite.f, fin: limite_(periodo, true).f, natural: true };
}

/** Serie que arranca en el último cierre anterior o igual a "desde". */
function serieConBase_(codigo, desde, hasta) {
  const datos = serie_(codigo, restarDias_(desde, 20), hasta);
  const previos = datos.filter(d => d.f <= desde).length;
  return previos ? datos.slice(previos - 1) : datos;
}

/** Máximo, mínimo (con su fecha) o drawdown de un intervalo. */
function extremo_(codigo, tipo, periodo, sinDiv) {
  return nivel_(codigo, tipo, intervalo_(codigo, periodo), sinDiv);
}

function nivel_(codigo, tipo, r, sinDiv) {
  const esDrawdown = /^DD_/.test(tipo);
  let datos;
  if (r.completo) {
    datos = serie_(codigo, r.ini, r.fin);
    exigirCompleta_(datos);
  } else if (esDrawdown) {
    datos = serieConBase_(codigo, r.ini, r.fin); // la caída parte del cierre previo
  } else {
    // El máximo de 2024 no incluye el cierre de 2023
    datos = serie_(codigo, r.natural ? restarDias_(r.ini, -1) : r.ini, r.fin);
  }
  if (!datos.length) throw new Error("Sin datos para " + codigo + " en ese periodo");

  // Los drawdown son rentabilidades; máximos y mínimos son precios
  const valores = datos.map(d => esDrawdown ? valor_(d, sinDiv) : d.p);
  if (!/_FECHA$/.test(tipo)) return estadistico_(valores, tipo);

  // Fecha: la última vez que se alcanzó ese precio
  const objetivo = estadistico_(valores, tipo.replace("_FECHA", ""));
  const dia = datos[valores.lastIndexOf(objetivo)].f;
  const zona = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return Utilities.parseDate(dia, zona, "yyyy-MM-dd");
}

/** Dividendos de un periodo, o esos dividendos sobre el precio al empezar. */
function dividendosPeriodo_(codigo, periodo, sobreCompra) {
  const r = intervalo_(codigo, periodo);
  const hoy = hoyISO_();
  const fin = r.fin < hoy ? r.fin : hoy;
  const suma = dividendos_(codigo, restarDias_(r.ini, -1), fin);
  if (!sobreCompra) return suma;

  let compra;
  if (r.completo) {
    const datos = serie_(codigo, r.ini, r.fin);
    exigirCompleta_(datos);
    compra = datos[0].p;
  } else {
    compra = valorEn_(codigo, r.ini).p;
  }
  return Math.round(suma / compra * 1e6) / 1e6;
}

/** Volatilidad de "1A", "6M", "YTD", "2022", "INICIO"... */
function volatilidadPeriodo_(codigo, periodo, sinDiv) {
  if (periodo === "INICIO") return volatilidad_(codigo, "1900-01-01", "9999-12-31", sinDiv);
  if (esPeriodo_(periodo)) {
    const fin = actual_(codigo).f;
    return volatilidad_(codigo, inicioPeriodo_(fin, periodo), "9999-12-31", sinDiv);
  }
  const ini = limite_(periodo, false);
  if (!ini || !ini.natural) throw new Error("Periodo de volatilidad no válido: " + periodo);
  if (ini.f >= hoyISO_()) throw new Error("Periodo futuro: " + periodo);
  return volatilidad_(codigo, ini.f, limite_(periodo, true).f, sinDiv);
}

/**
 * Volatilidad anualizada: desviación típica de las variaciones entre
 * cotizaciones consecutivas, multiplicada por la raíz de las que hay al año.
 */
function volatilidad_(codigo, desde, hasta, sinDiv) {
  const completo = desde === "1900-01-01";
  let datos = serie_(codigo, completo ? desde : restarDias_(desde, 20), hasta);
  if (completo) {
    exigirCompleta_(datos);
  } else {
    // Se parte del último cierre anterior o igual al inicio
    const previos = datos.filter(d => d.f <= desde).length;
    if (!previos) throw new Error("Sin datos para " + codigo + " en " + desde);
    datos = datos.slice(previos - 1);
  }
  if (datos.length < 3) throw new Error("Muy pocos datos para calcular la volatilidad");

  const variaciones = datos.slice(1).map((d, i) =>
    valor_(d, sinDiv) / valor_(datos[i], sinDiv) - 1);
  const media = variaciones.reduce((a, b) => a + b, 0) / variaciones.length;
  const varianza = variaciones.reduce((a, b) => a + Math.pow(b - media, 2), 0) /
    (variaciones.length - 1);

  // 252 sesiones al año; 365 si cotiza a diario; menos si el VL no es diario
  const hueco = (Date.parse(datos[datos.length - 1].f) - Date.parse(datos[0].f)) /
    86400000 / variaciones.length;
  const porAnio = hueco < 1.2 ? 365 : hueco > 4 ? 365.25 / hueco : 252;
  return Math.sqrt(varianza * porAnio);
}

/** MAX, MIN, drawdown actual (DD_ACTUAL) o máximo drawdown de una lista. */
function estadistico_(precios, tipo) {
  if (tipo === "MIN") return precios.reduce((a, b) => Math.min(a, b));
  const maximo = precios.reduce((a, b) => Math.max(a, b));
  if (tipo === "MAX") return maximo;
  if (tipo === "DD_ACTUAL") return precios[precios.length - 1] / maximo - 1;

  // Máximo drawdown: la peor caída respecto al máximo alcanzado hasta ese momento
  let pico = precios[0];
  let peor = 0;
  precios.forEach(p => {
    pico = Math.max(pico, p);
    peor = Math.min(peor, p / pico - 1);
  });
  return peor; // cero o negativo
}


/* ============================================================================
 *  4. DIVIDENDOS
 * ========================================================================== */

/** Rentabilidad por dividendo (bruta) de los últimos 12 meses, como decimal. */
function yield_(codigo, fecha) {
  const final = fecha ? valorEn_(codigo, fecha) : actual_(codigo);
  const ref = fecha || final.f;
  // Desde el día siguiente a la misma fecha del año anterior
  const desde = restarDias_(restarMeses_(ref, 12), -1);
  const suma = dividendos_(codigo, desde, fecha || hoyISO_());
  return Math.round(suma / final.p * 1e6) / 1e6; // sin dividendos: 0
}

/** Yield de un año natural: sus dividendos sobre el último cierre del año. */
function yieldAnual_(codigo, anio) {
  const enCurso = Number(hoyISO_().slice(0, 4));
  if (anio > enCurso) throw new Error("Año futuro: " + anio);
  const suma = dividendos_(codigo, anio + "-01-01", anio + "-12-31");
  const cierre = anio === enCurso ? actual_(codigo) : valorEn_(codigo, anio + "-12-31");
  return Math.round(suma / cierre.p * 1e6) / 1e6;
}

/**
 * Dividendos cobrados comprando al cierre de fecha1 y hasta fecha2.
 * El del mismo día de la compra no se cobra.
 */
function dividendosEntreFechas_(codigo, fecha1, fecha2, sobreCompra) {
  const compra = fechaISO_(fecha1);
  const fin = String(fecha2).trim().toUpperCase() === "ACTUAL" ? hoyISO_() : fechaISO_(fecha2);
  if (fin > hoyISO_()) throw new Error("Fecha futura: " + fin);
  if (compra >= fin) throw new Error("La fecha inicial debe ser anterior a la final");

  const suma = dividendos_(codigo, restarDias_(compra, -1), fin);
  if (!sobreCompra) return suma;
  return Math.round(suma / valorEn_(codigo, compra).p * 1e6) / 1e6;
}

/** Tabla únicamente con las fechas ex-dividendo y los importes del periodo. */
function tablaDividendos_(codigo, desde, hasta) {
  const ini = desde ? fechaISO_(desde) : "1900-01-01";
  const hoy = hoyISO_();
  const fin = !hasta || hasta === "9999-12-31" ? hoy : fechaISO_(hasta);
  if (ini > fin) throw new Error("La fecha inicial es posterior a la final");

  const pagos = listaDividendos_(codigo, ini, fin)
    .sort((a, b) => a.f.localeCompare(b.f));
  const filas = pagos.map(p => [
    Date.parse(p.f + "T00:00:00Z") / 86400000 + 25569,
    Math.round(p.importe * 1e6) / 1e6
  ]);
  return [["Fecha", "Dividendo"]].concat(filas);
}

/**
 * Yield anualizado de cada periodo: dividendos cobrados desde la fila anterior,
 * divididos entre la cotización de la fila y llevados a 365 días.
 */
function tablaYield_(codigo, periodo, ini, fin) {
  const cierres = cierresPorPeriodo_(codigo, periodo, ini, fin);
  const pagos = cierres.length > 1 ? cierres.dividendos : [];

  const zona = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const filas = cierres.map((d, i) => {
    const fecha = Utilities.parseDate(d.f, zona, "yyyy-MM-dd");
    const anterior = cierres[i + 1];
    if (!anterior) return [fecha, ""];

    const suma = pagos
      .filter(p => p.f > anterior.f && p.f <= d.f)
      .reduce((total, p) => total + p.importe, 0);
    const dias = (Date.parse(d.f) - Date.parse(anterior.f)) / 86400000;
    return [fecha, suma / d.p * 365.25 / dias];
  });
  return [["Fecha", "Yield"]].concat(filas);
}

/** Suma de dividendos brutos con fecha ex-dividendo entre desde y hasta. */
function dividendos_(codigo, desde, hasta) {
  const suma = listaDividendos_(codigo, desde, hasta)
    .reduce((total, p) => total + p.importe, 0);
  return Math.round(suma * 1e6) / 1e6;
}

/** Dividendos entre dos fechas: [{f: fecha ex-dividendo, importe}]. */
function listaDividendos_(codigo, desde, hasta) {
  const p1 = Date.parse(desde) / 1000 - 2 * 86400;
  const tope = Math.floor(Date.now() / 1000) + 86400;
  const r = descargarConCache_(codigo, p1, Math.min(Date.parse(hasta) / 1000 + 2 * 86400, tope));

  const divs = Object.values((r.events || {}).dividends || {});
  if (!divs.length) return [];

  const desfase = (r.meta.gmtoffset || 0) + 7200;
  const enRango = divs.reduce((lista, d) => {
    const f = new Date((d.date + desfase) * 1000).toISOString().slice(0, 10);
    if (f >= desde && f <= hasta) lista.push({ f: f, importe: d.amount });
    return lista;
  }, []);
  if (!enRango.length || !DIVISA_) return enRango;

  const cambiar = cambio_(r.meta.currency, desde, hasta);
  return enRango.map(d => {
    const tipo = cambiar(d.f);
    if (tipo === null) throw new Error("Sin tipo de cambio a " + DIVISA_ + " en " + d.f);
    return { f: d.f, importe: d.importe * tipo };
  });
}


/* ============================================================================
 *  5. FICHA Y CARTERA
 * ========================================================================== */

/** Datos de cabecera del producto (nombre, divisa...). */
function meta_(codigo) {
  const ahora = Math.floor(Date.now() / 1000);
  return descargarConCache_(codigo, ahora - 20 * 86400, ahora + 86400).meta;
}

/** Nombre largo del producto según Yahoo. */
function nombre_(codigo) {
  const meta = meta_(codigo);
  const nombre = meta.longName || meta.shortName;
  if (!nombre) throw new Error("Yahoo no da el nombre de " + codigo);
  return nombre.replace(/&amp;/g, "&");
}

/** Divisa en la que cotiza. "GBp" son peniques, no libras. */
function divisa_(codigo) {
  const divisa = meta_(codigo).currency;
  if (!divisa) throw new Error("Yahoo no da la divisa de " + codigo);
  return divisa;
}

/** Porcentaje de gastos (neto) como decimal: 0,0007 = 0,07 %. Caché de 6 h. */
function ter_(codigo) {
  const cache = CacheService.getScriptCache();
  const clave = "ter|" + codigo;
  const guardado = cache.get(clave);
  if (guardado) return Number(guardado);

  let ter = terPagina_(codigo);
  if (ter === null) ter = terApi_(codigo);
  if (ter === null) throw new Error("Yahoo no ofrece el TER de " + codigo + " ahora mismo");

  ter = Math.round(ter * 1e6) / 1e6;
  cache.put(clave, String(ter), 21600);
  return ter;
}

/** PER de los últimos doce meses (TTM), según Yahoo. Caché de 6 h. */
function per_(codigo) {
  const cache = CacheService.getScriptCache();
  const clave = "per|" + codigo;
  const guardado = cache.get(clave);
  if (guardado) return Number(guardado);

  // Primero la API; si falla, la página de la cotización
  const res = resumenYahoo_(codigo, "summaryDetail");
  const dato = res && res.summaryDetail && res.summaryDetail.trailingPE;
  let per = dato && typeof dato.raw === "number" ? dato.raw : null;
  if (per === null) {
    const m = paginaYahoo_(codigo).match(
      /(?:PE Ratio \(TTM\)|precio\/(?:utilidad|beneficios?) \((?:TTM|TMTM)\))\s*(\d[\d,]*(?:\.\d+)?)/i);
    if (m) per = Number(m[1].replace(/,/g, ""));
  }
  if (per === null) {
    throw new Error("Yahoo no publica el PER de " + codigo + " (no existe si hay pérdidas)");
  }

  per = Math.round(per * 100) / 100;
  cache.put(clave, String(per), 21600);
  return per;
}

/** Lee un dato de la ficha con caché; error claro si Yahoo no lo tiene. */
function datoFicha_(codigo, nombre, segundos, leer) {
  const cache = CacheService.getScriptCache();
  const clave = "ficha|" + nombre + "|" + codigo;
  const guardado = cache.get(clave);
  if (guardado) return Number(guardado);

  const valor = leer();
  if (valor === null) throw new Error("Yahoo no publica " + nombre + " de " + codigo);
  cache.put(clave, String(valor), segundos);
  return valor;
}

/** Primer campo numérico que exista entre "modulo.campo". null si ninguno. */
function campoYahoo_(res, rutas) {
  for (const ruta of rutas) {
    const partes = ruta.split(".");
    let v = res;
    partes.forEach(p => v = v ? v[p] : null);
    if (v && typeof v.raw === "number") return v.raw;
  }
  return null;
}

/** Valor liquidativo (NAV) que publica Yahoo para un ETF. */
function nav_(codigo) {
  return datoFicha_(codigo, "el NAV", 900, () => {
    const res = resumenYahoo_(codigo, "summaryDetail");
    let nav = campoYahoo_(res, ["summaryDetail.navPrice"]);
    if (nav === null) {
      const m = paginaYahoo_(codigo).match(/\bNAV\s+(\d[\d,]*\.\d+)/);
      if (m) nav = Number(m[1].replace(/,/g, ""));
    }
    return nav;
  });
}

/** Rotación anual de la cartera, como decimal. */
function rotacion_(codigo) {
  return datoFicha_(codigo, "la rotación", 21600, () => {
    const res = resumenYahoo_(codigo, "fundProfile,defaultKeyStatistics");
    return campoYahoo_(res, [
      "fundProfile.feesExpensesInvestment.annualHoldingsTurnover",
      "defaultKeyStatistics.annualHoldingsTurnover"
    ]);
  });
}

/** Fecha de lanzamiento del fondo o ETF. */
function lanzamiento_(codigo) {
  const segundos = datoFicha_(codigo, "la fecha de lanzamiento", 21600, () => {
    const res = resumenYahoo_(codigo, "defaultKeyStatistics");
    let t = campoYahoo_(res, ["defaultKeyStatistics.fundInceptionDate"]);
    if (t === null) {
      const m = paginaYahoo_(codigo).match(/Inception Date\s+(\d{4}-\d{2}-\d{2})/);
      if (m) t = Date.parse(m[1]) / 1000;
    }
    return t;
  });
  const dia = new Date(segundos * 1000).toISOString().slice(0, 10);
  const zona = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return Utilities.parseDate(dia, zona, "yyyy-MM-dd");
}

/** Títulos negociados en la última sesión. */
function volumen_(codigo) {
  const volumen = meta_(codigo).regularMarketVolume;
  if (typeof volumen !== "number") throw new Error("Yahoo no publica el volumen de " + codigo);
  return volumen;
}

/** Precios de un periodo ("5A", "YTD", "2024"...). Sin periodo, todos. */
function grafica_(codigo, periodo) {
  const r = intervalo_(codigo, periodo);
  return columnaPrecios_(codigo, r.ini, r.fin, !r.completo);
}

/** Una columna de precios, para dibujarla con SPARKLINE. */
function columnaPrecios_(codigo, desde, hasta, conBase) {
  const datos = conBase ? serieConBase_(codigo, desde, hasta) : serie_(codigo, desde, hasta);
  const filas = datos.map(d => [d.p]);
  if (!filas.length) throw new Error("Sin datos para " + codigo + " en ese periodo");
  return filas;
}

/** Primer intento: leerlo de la página de la cotización. */
function terPagina_(codigo) {
  const m = paginaYahoo_(codigo).match(
    /(?:Expense Ratio \(net\)|Porcentaje de gastos \(neto\)|Índice de gasto \(neto\))\s*(\d+(?:[.,]\d+)?)\s*%/i);
  return m ? Number(m[1].replace(",", ".")) / 100 : null;
}

/** Segundo intento: API de Yahoo. */
function terApi_(codigo) {
  const res = resumenYahoo_(codigo, "fundProfile");
  const gastos = res && res.fundProfile && res.fundProfile.feesExpensesInvestment;
  const valor = gastos && gastos.annualReportExpenseRatio;
  return valor && typeof valor.raw === "number" ? valor.raw : null;
}

/** Activos netos totales, en unidades. Caché de 6 h. */
function aum_(codigo) {
  const cache = CacheService.getScriptCache();
  const clave = "aum|" + codigo;
  const guardado = cache.get(clave);
  if (guardado) return Number(guardado);

  // Primero la API (cifra exacta); si falla, la página (cifra redondeada)
  const res = resumenYahoo_(codigo, "summaryDetail,defaultKeyStatistics");
  let aum = null;
  if (res) {
    const dato = (res.summaryDetail || {}).totalAssets ||
      (res.defaultKeyStatistics || {}).totalAssets;
    if (dato && typeof dato.raw === "number" && dato.raw > 0) aum = dato.raw;
  }
  if (aum === null) {
    const m = paginaYahoo_(codigo).match(/Net Assets\s*(\d+(?:\.\d+)?)\s*([KMBT])\b/);
    if (m) aum = Math.round(Number(m[1]) * { K: 1e3, M: 1e6, B: 1e9, T: 1e12 }[m[2]]);
  }
  if (aum === null) throw new Error("Yahoo no publica los activos netos de " + codigo);

  cache.put(clave, String(aum), 21600);
  return aum;
}

/** Datos de cartera de Yahoo (posiciones y repartos). Caché de 6 h. */
function cartera_(codigo) {
  const cache = CacheService.getScriptCache();
  const clave = "cart|" + codigo;
  const guardado = cache.get(clave);
  if (guardado) return JSON.parse(guardado);

  const res = resumenYahoo_(codigo, "topHoldings");
  if (!res || !res.topHoldings) {
    throw new Error("Yahoo no ofrece datos de cartera de " + codigo);
  }
  cache.put(clave, JSON.stringify(res.topHoldings), 21600);
  return res.topHoldings;
}

/** Principales posiciones según Yahoo (normalmente 10). Caché de 6 h. */
function holdings_(codigo) {
  const lista = cartera_(codigo).holdings || [];
  if (!lista.length) throw new Error("Yahoo no ofrece las posiciones de " + codigo);

  const tabla = [["Símbolo", "Nombre", "Peso"]].concat(lista.map(h => [
    h.symbol || "",
    h.holdingName || "",
    h.holdingPercent && typeof h.holdingPercent.raw === "number" ? h.holdingPercent.raw : ""
  ]));
  return tabla;
}

/** Nombre de la posición n por peso. Vacío si no existe. */
function posicion_(codigo, n) {
  if (n < 1 || n > 10) return "";
  const filas = holdings_(codigo).slice(1).sort((a, b) => Number(b[2] || 0) - Number(a[2] || 0));
  return filas[n - 1] ? filas[n - 1][1] : "";
}

/** Peso conjunto de las n primeras posiciones, como decimal. Vacío si no hay datos para n. */
function concentracion_(codigo, n) {
  if (n < 1) throw new Error("Usa un número del 1 al 10");
  if (n > 10) return "";

  const pesos = holdings_(codigo).slice(1) // sin la cabecera
    .map(fila => fila[2])
    .filter(p => typeof p === "number")
    .sort((a, b) => b - a);

  if (n > pesos.length) return ""; // Yahoo publica menos posiciones de las pedidas

  const suma = pesos.slice(0, n).reduce((a, b) => a + b, 0);
  return Math.round(suma * 1e6) / 1e6;
}

/** Tabla de dos columnas con la composición por clase de activo. */
function composicion_(codigo) {
  const cartera = cartera_(codigo);
  // Las clases conocidas, en orden, y cualquier otra "...Position" que mande Yahoo
  const campos = CLASES_.map(c => c.campo).concat(Object.keys(cartera)
    .filter(k => /Position$/.test(k) && !CLASES_.some(c => c.campo === k)));

  const filas = campos
    .filter(k => cartera[k] && typeof cartera[k].raw === "number")
    .map(k => {
      const clase = CLASES_.find(c => c.campo === k);
      return [clase ? clase.nombre : k.replace(/Position$/, ""), cartera[k].raw];
    });
  if (!filas.length) throw new Error("Yahoo no publica la composición de " + codigo);
  return filas;
}

/** Peso de una clase de activo, como decimal. */
function clase_(codigo, clase) {
  const dato = cartera_(codigo)[clase.campo];
  if (!dato || typeof dato.raw !== "number") {
    throw new Error("Yahoo no publica " + clase.nombre.toLowerCase() + " de " + codigo);
  }
  return dato.raw;
}

/** Nombre o peso del sector n por peso. Vacío si no existe. */
function sector_(codigo, n, peso) {
  const filas = reparto_(codigo, "sectorWeightings", SECTORES_).filter(f => f[1] > 0);
  const fila = filas[n - 1];
  if (!fila) return "";
  return peso ? fila[1] : fila[0];
}

/** Tabla de sectores o ratings, ordenada de mayor a menor peso. */
function reparto_(codigo, campo, nombres) {
  const filas = [];
  (cartera_(codigo)[campo] || []).forEach(objeto => {
    Object.keys(objeto).forEach(k => {
      if (objeto[k] && typeof objeto[k].raw === "number") {
        filas.push([nombres[k] || k, objeto[k].raw]);
      }
    });
  });
  if (!filas.some(f => f[1] > 0)) {
    throw new Error("Yahoo no publica ese reparto de " + codigo);
  }
  return filas.sort((a, b) => b[1] - a[1]);
}


/* ============================================================================
 *  6. INFLACIÓN Y DIVISAS
 * ========================================================================== */

/** Índice de precios mensual de un país: {"2024-01": índice}. Caché de 6 h. */
function indices_(pais) {
  const cache = CacheService.getScriptCache();
  const clave = pais === "ES" ? "ipc|ine2" : "ipc|" + pais;
  const guardado = cache.get(clave);
  if (guardado) return JSON.parse(guardado);

  const indices = pais === "ES" ? ipcINE_() : ipcaEurostat_(pais);
  if (Object.keys(indices).length) cache.put(clave, JSON.stringify(indices), 21600);
  return indices;
}

/**
 * IPC de España (INE): serie IPC290751 (o tabla 76125 como respaldo) desde 2002
 * y, para lo anterior, los datos guardados en IPC_HISTORICO_.
 */
function ipcINE_() {
  const sirve = serie => {
    const partes = String(serie.Nombre || "").toLowerCase().split(".").map(x => x.trim());
    return partes.indexOf("índice general") > -1 && partes.indexOf("índice") > -1;
  };
  let indices = serieINE_("IPC290751", sirve);
  if (!indices || !indices["2002-01"]) {
    indices = tablaINE_("76125", sirve);
  }
  const primero = Object.keys(indices).sort()[0];
  if (!primero) throw new Error("No se ha encontrado el IPC en el INE");

  const historico = {};
  Object.keys(IPC_HISTORICO_).forEach(anio => {
    IPC_HISTORICO_[anio].split(" ").forEach((v, i) => {
      historico[anio + "-" + ("0" + (12 - i)).slice(-2)] = Number(v);
    });
  });
  if (!historico[primero]) throw new Error("La tabla del INE ya no enlaza con el IPC guardado");

  // Se enlaza por el primer mes común, por si el INE cambia la base
  const factor = indices[primero] / historico[primero];
  Object.keys(historico).filter(m => m < primero)
    .forEach(m => indices[m] = historico[m] * factor);
  return indices;
}

/**
 * IPC general nacional del INE (tabla 50902), base 2025 = 100.
 * Una línea por año, con los meses de DICIEMBRE a ENERO.
 */
const IPC_HISTORICO_ = {
  2002: "61.148 60.946 60.851 60.255 60.03 59.858 60.277 60.274 60.058 59.253 58.768 58.717",
  2001: "58.7757592 58.56336012 58.6071272 58.66762876 58.67578145 58.53418207 58.39086633 58.19477263 57.97550813 57.67600398 57.43399776 57.24605675",
  2000: "57.22588957 57.02850861 56.88690922 56.74187713 56.59555776 56.3591297 56.01886209 55.849801 55.75711777 55.52626786 55.30700336 55.22890915",
  1999: "55.04783358 54.80067829 54.71271503 54.73331131 54.62818449 54.39647641 54.1617647 54.15017929 54.15189565 53.95236925 53.71551209 53.6837595",
  1998: "53.48723672 53.33963009 53.38768806 53.38296808 53.34349189 53.20103433 53.00536972 52.9710426 52.90195926 52.7710871 52.74662903 52.87020667",
  1997: "52.74577085 52.60588782 52.50161918 52.52092819 52.2621875 52.03262486 51.93736709 51.93908345 51.86356377 51.84468386 51.81893851 51.85412382",
  1996: "51.70394265 51.55118695 51.54818333 51.47781272 51.35251872 51.20748662 51.13926147 51.18217037 51.00624386 50.71832511 50.53896589 50.4016574",
  1995: "50.09528782 49.93395034 49.80179091 49.70910768 49.51430125 49.37484731 49.36712371 49.320353 49.30061491 49.04058695 48.75653 48.51881467",
  1994: "48.02107138 47.80995957 47.72714538 47.62373492 47.47913191 47.17447869 46.99039949 46.93976698 46.84408013 46.66043002 46.50681614 46.49008166",
  1993: "46.02494914 45.80740099 45.73059405 45.56067479 45.30450863 45.03504071 44.87456141 44.76342735 44.64027879 44.44547237 44.28971304 44.2755531",
  1992: "43.8644858 43.73318455 43.70529376 43.67911933 43.32168816 42.93035895 42.7913341 42.79948679 42.68792364 42.73383616 42.5797932 42.2978817",
  1991: "41.63794274 41.61520102 41.55212494 41.29252606 40.95783661 40.80636818 40.30605035 40.19019631 40.07648771 39.98981172 39.86022683 39.91600841",
  1990: "39.45688313 39.359909 39.3993852 39.05268125 38.64590483 38.47727284 37.96708596 37.85037374 37.85337737 37.76755956 37.62982198 37.39253573",
  1989: "37.03210094 36.88835611 36.82871273 36.68067701 36.29664231 36.21339904 35.63498701 35.44189694 35.39169352 35.29686484 35.07288036 35.04799319",
  1988: "34.64550767 34.37217795 34.39148695 34.35286894 34.05379387 33.72039169 33.2810045 33.15227779 33.15399415 33.26984819 33.0304165 32.9403078",
  1987: "32.73262871 32.61591648 32.69100707 32.497917 32.20098738 32.21514732 31.89204327 31.88431966 31.92379586 31.8517089 31.6676297 31.53332482",
  1986: "31.29346405 31.16044644 31.23210431 31.11582118 30.79700802 30.70990295 30.4061079 30.12934547 30.04567311 29.97272797 29.87189204 29.73930353",
  1985: "28.90815805 28.78887129 28.56874861 28.42242925 28.11391423 28.0718635 27.91310055 27.96072944 27.87319527 27.58870923 27.41793179 27.22055083",
  1984: "26.72280754 26.54301923 26.40742709 26.24909324 26.19588619 26.01523971 25.62176505 25.44154765 25.30466825 25.18581058 24.98456782 24.89016823",
  1983: "24.51042443 24.13582969 23.8925362 23.57286486 23.38578204 23.07597975 22.99402374 22.86014796 22.76574837 22.45723335 22.32164121 22.21007806",
  1982: "21.84106148 21.36563082 21.29611839 21.08500658 21.0605485 20.91551641 20.65033938 20.45381659 20.16203604 19.90029173 19.70677257 19.55444596",
  1981: "19.15753859 18.87176529 18.70956963 18.50146144 18.35557117 18.13459031 17.78617 17.7707228 17.6883377 17.51412755 17.17214358 17.08546759",
  1980: "16.74519998 16.51435007 16.34743443 16.21742045 16.04664301 15.86084746 15.6398666 15.400864 15.29487901 15.14855964 15.06746181 14.93401512",
  1979: "14.53410413 14.32513777 14.29081064 14.10158237 13.91836135 13.78276921 13.49141775 13.37341826 13.21894621 13.02242343 12.88854764 12.78942807",
  1978: "12.57359628 12.40539338 12.35132816 12.23933592 12.13935817 11.93124998 11.67808745 11.56137523 11.44680845 11.21080948 11.068781 10.96107965",
  1977: "10.78901495 10.7044844 10.6186666 10.45604185 10.31229702 9.988334788 9.671237984 9.4082064 9.326679481 9.160192932 8.946077498 8.814347161",
  1976: "8.53629746 8.448763295 8.29386215 8.180582642 8.029543298 7.962176318 7.913260167 7.962176318 7.613326925 7.462287581 7.293226497 7.211699579",
  1975: "7.127169037 7.014318618 6.968835179 6.968835179 6.859846562 6.753861568 6.648305663 6.630283923 6.549615182 6.436335674 6.394714037 6.334212482",
  1974: "6.246678316 6.162147775 5.996519403 5.933443314 5.841618258 5.746789579 5.679422599 5.654964523 5.58459392 5.464878077 5.348594945 5.330573205",
  1973: "5.299249705 5.242180862 5.235744527 5.154217608 5.066683443 4.984727435 4.931949483 4.858146167 4.787775564 4.720837673 4.682219659 4.674925145",
  1972: "4.640168932 4.604554541 4.597260028 4.565936527 4.502431349 4.456518821 4.396446355 4.386148218 4.364693765 4.364693765 4.322643039 4.326075751",
  1971: "4.322643039 4.266861463 4.20979262 4.163880092 4.114963941 4.107669427 4.107669427 4.090505866 4.065618701 4.023138885 3.981088159 3.984091782",
  1970: "3.942470145 3.93131383 3.921015693 3.882397679 3.864805028 3.804732562 3.734361958 3.72020202 3.744660095 3.724063821 3.695743944 3.709903883",
  1969: "3.692311232 3.653693218 3.621511539 3.60778069 3.600915265 3.58975895 3.561868162 3.603918889 3.603918889 3.561868162 3.54041371 3.561868162",
  1968: "3.570020854 3.546420957 3.523250148 3.512093833 3.517671991 3.515526545 3.5447046 3.534835552 3.546420957 3.515526545 3.479912155 3.479912155",
  1967: "3.470043107 3.470043107 3.399243414 3.385512565 3.376072606 3.327585544 3.325440098 3.354618153 3.343032749 3.297120221 3.283389372 3.258073118",
  1966: "3.256356762 3.235331399 3.179978912 3.160669905 3.170538953 3.164960796 3.166677152 3.160669905 3.115186466 3.085579322 3.085579322 3.088153857",
  1965: "3.093732014 3.076139363 3.011346917 2.995470623 2.967150746 2.952132629 2.948270828 2.961572588 2.949558095 2.928103643 2.905361923 2.856445772",
  1964: "2.828554984 2.795944217 2.732868127 2.688671956 2.662497524 2.621304976 2.565952489 2.532054454 2.525618119 2.51617816 2.508454557 2.506738201",
  1963: "2.510600002 2.501160043 2.470265632 2.463400207 2.468978365 2.443662111 2.417916768 2.463400207 2.449669358 2.451385714 2.404615008 2.38573509",
  1962: "2.380156932 2.350120699 2.2913355 2.269451959 2.255721109 2.261299267 2.261299267 2.249713863 2.221393986 2.190499574 2.171619657 2.161750608",
  1961: "2.16561241 2.161750608 2.128710752 2.12055806 2.118841704 2.115408992 2.115408992 2.126994396 2.132572553 2.126994396 2.136434355 2.154027006"
};

/** Datos mensuales de una serie concreta del INE. null si cambia el código. */
function serieINE_(codigo, sirve) {
  const resp = UrlFetchApp.fetch(
    "https://servicios.ine.es/wstempus/js/ES/DATOS_SERIE/" + codigo + "?det=0",
    { muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) return null;

  const serie = JSON.parse(resp.getContentText());
  if (!serie || !Array.isArray(serie.Data) || (sirve && !sirve(serie))) return null;

  const indices = {};
  serie.Data.forEach(d => {
    if (d.Valor > 0 && d.FK_Periodo >= 1 && d.FK_Periodo <= 12) {
      indices[d.Anyo + "-" + ("0" + d.FK_Periodo).slice(-2)] = d.Valor;
    }
  });
  return indices;
}

/** Datos mensuales de la serie de una tabla del INE que cumpla la condición. */
function tablaINE_(tabla, sirve) {
  const resp = UrlFetchApp.fetch(
    "https://servicios.ine.es/wstempus/js/ES/DATOS_TABLA/" + tabla + "?det=0",
    { muteHttpExceptions: true });
  const estado = resp.getResponseCode();
  if (estado !== 200) throw new Error("El INE no responde (HTTP " + estado + ")");

  const series = JSON.parse(resp.getContentText());
  if (!Array.isArray(series)) throw new Error("El INE no devuelve la tabla " + tabla);
  const serie = series.filter(sirve).sort((a, b) => b.Data.length - a.Data.length)[0];

  const indices = {};
  ((serie && serie.Data) || []).forEach(d => {
    if (d.Valor > 0 && d.FK_Periodo >= 1 && d.FK_Periodo <= 12) {
      indices[d.Anyo + "-" + ("0" + d.FK_Periodo).slice(-2)] = d.Valor;
    }
  });
  return indices;
}

/** IPCA mensual de Eurostat para los demás países. */
function ipcaEurostat_(pais) {
  const resp = UrlFetchApp.fetch(
    "https://ec.europa.eu/eurostat/api/dissemination/statistics/1.0/data/prc_hicp_minr" +
    "?format=JSON&freq=M&unit=I15&coicop18=TOTAL&geo=" + pais,
    { muteHttpExceptions: true });
  const estado = resp.getResponseCode();
  if (estado === 400 || estado === 404) return {}; // sin datos para ese país
  if (estado !== 200) throw new Error("Eurostat no responde (HTTP " + estado + ")");

  const datos = JSON.parse(resp.getContentText());
  const meses = datos && datos.dimension && datos.dimension.time &&
    datos.dimension.time.category && datos.dimension.time.category.index;
  if (!meses || !datos.value) throw new Error("Eurostat ha devuelto una respuesta inesperada");

  const indices = {};
  Object.keys(meses).forEach(mes => {
    const v = datos.value[meses[mes]];
    if (typeof v === "number") indices[mes.replace("M", "-").replace("--", "-")] = v;
  });
  return indices;
}

/** Factor de inflación entre los meses de dos fechas. null si faltan datos. */
function inflacion_(desde, hasta) {
  REAL_USADO_ = true;
  const indices = indices_(PAIS_);
  const meses = Object.keys(indices).sort();
  if (!meses.length) return null;
  const ultimo = meses[meses.length - 1];
  const numero = m => Number(m.slice(0, 4)) * 12 + Number(m.slice(5, 7));
  const actual = numero(hoyISO_().slice(0, 7));

  const valor = fecha => {
    const m = fecha.slice(0, 7);
    if (indices[m] !== undefined) return indices[m];
    // Solo se admite que falte lo recién terminado: aún no se ha publicado
    const reciente = numero(m) >= actual - 1 && numero(m) - numero(ultimo) <= 2;
    return reciente && m > ultimo ? indices[ultimo] : null;
  };

  const ini = valor(desde);
  const fin = valor(hasta);
  return ini === null || fin === null ? null : fin / ini;
}

/**
 * Función fecha -> factor para pasar de la divisa del activo a DIVISA_.
 * Usa el último cambio de Yahoo hasta esa fecha; null si no lo hay.
 */
function cambio_(origen, ini, fin) {
  if (!origen) throw new Error("Yahoo no indica la divisa del activo");
  // Peniques y céntimos: GBp, ILA y ZAc son la centésima parte
  const centesimas = { GBp: "GBP", GBX: "GBP", ILA: "ILS", ZAc: "ZAR" };
  const base = centesimas[origen] || origen.toUpperCase();
  const factor = centesimas[origen] ? 0.01 : 1;
  if (base === DIVISA_) return () => factor;

  const desde = ini <= "1900-01-10" ? "1900-01-01" : restarDias_(ini, 10);
  const tipos = tiposCambio_(base, DIVISA_, desde, fin);
  return fecha => {
    let a = 0, b = tipos.length; // búsqueda del último cambio <= fecha
    while (a < b) {
      const m = (a + b) >> 1;
      if (tipos[m].f <= fecha) a = m + 1; else b = m;
    }
    const t = tipos[a - 1];
    if (!t || Date.parse(fecha) - Date.parse(t.f) > 10 * 86400000) return null;
    return factor * t.p;
  };
}

/**
 * Tipos diarios entre dos divisas: [{f, p}]. Los de Yahoo suelen empezar hacia
 * 2003, así que lo anterior se completa con Eurostat.
 */
function tiposCambio_(origen, destino, ini, fin) {
  let yahoo = [];
  let fallo = null;
  try {
    yahoo = serieYahoo_(origen + destino + "=X", ini, fin);
  } catch (err) {
    fallo = err; // p. ej. un periodo entero anterior a sus datos
  }
  if (yahoo.length && yahoo[0].f <= restarDias_(ini, -7)) return yahoo;

  const hoy = hoyISO_();
  const corte = yahoo.length ? yahoo[0].f : fin < hoy ? fin : hoy;
  const antiguos = cruceEurostat_(origen, destino, corte)
    .filter(t => t.f >= ini && (!yahoo.length || t.f < corte));
  if (!antiguos.length && fallo) throw fallo;
  return antiguos.concat(yahoo);
}

/** Cambio de "origen" a "destino" hasta una fecha, cruzando ambos contra el euro. */
function cruceEurostat_(origen, destino, hasta) {
  const a = origen === "EUR" ? null : porEuro_(origen, hasta);
  const b = destino === "EUR" ? null : porEuro_(destino, hasta);
  return Object.keys(a || b).sort()
    .filter(f => (!a || a[f]) && (!b || b[f]))
    .map(f => ({ f: f, p: (b ? b[f] : 1) / (a ? a[f] : 1) }));
}

/** Unidades de una divisa por 1 ECU/euro, según Eurostat: {"1996-12-30": 1.25}. */
function porEuro_(divisa, hasta) {
  const cache = CacheService.getScriptCache();
  const clave = "ecu|" + divisa + "|" + hasta;
  const guardado = cache.get(clave);
  if (guardado) return descomprimir_(guardado);

  const resp = UrlFetchApp.fetch(
    "https://ec.europa.eu/eurostat/api/dissemination/statistics/1.0/data/ert_bil_eur_d" +
    "?format=JSON&freq=D&statinfo=AVG&unit=NAC&currency=" + divisa +
    "&sinceTimePeriod=1974-07-01&untilTimePeriod=" + hasta,
    { muteHttpExceptions: true });
  const estado = resp.getResponseCode();
  if (estado === 400 || estado === 404) return {}; // divisa sin datos
  if (estado !== 200) throw new Error("Eurostat no responde (HTTP " + estado + ")");

  const datos = JSON.parse(resp.getContentText());
  const dias = datos && datos.dimension && datos.dimension.time &&
    datos.dimension.time.category && datos.dimension.time.category.index;
  if (!dias || !datos.value) throw new Error("Eurostat ha devuelto una respuesta inesperada");

  const tipos = {};
  Object.keys(dias).forEach(f => {
    const v = datos.value[dias[f]];
    if (v > 0) tipos[f] = v;
  });
  const texto = comprimir_(tipos);
  if (texto.length < 100000) cache.put(clave, texto, 21600);
  return tipos;
}

/** Pasa una serie (precios y eventos con importe) a DIVISA_. Descarta las fechas sin tipo de cambio. */
function convertir_(datos, ini, fin) {
  if (!datos.length && !(datos.eventos && datos.eventos.length)) return datos;
  const cambiar = cambio_(datos.meta.currency, ini, fin);
  const redondear = x => Math.round(x * 1e6) / 1e6;
  const salida = [];
  datos.forEach(d => {
    const tipo = cambiar(d.f);
    if (tipo === null) return;
    salida.push({ f: d.f, p: redondear(d.p * tipo), a: d.a == null ? null : redondear(d.a * tipo) });
  });
  const eventos = [];
  (datos.eventos || []).forEach(ev => {
    if (ev.tipo === "DIV" || ev.tipo === "CAPGAIN") {
      const tipo = cambiar(ev.f);
      if (tipo === null) return;
      eventos.push(Object.assign({}, ev, { importe: redondear(ev.importe * tipo) }));
    } else {
      eventos.push(ev);
    }
  });
  salida.meta = datos.meta;
  salida.eventos = eventos;
  salida.recortado = salida.length < datos.length;
  return salida;
}

/** "Desde el inicio" no puede empezar más tarde solo porque falte el cambio. */
function exigirCompleta_(datos) {
  if (datos.recortado) {
    throw new Error("No hay tipo de cambio para todo el histórico: indica fechas");
  }
}


/* ============================================================================
 *  7. CONEXIÓN CON YAHOO FINANCE
 * ========================================================================== */

/** Cierres diarios entre ini y fin: [{f: "yyyy-MM-dd", p: precio}], con datos.eventos. */
function serie_(codigo, ini, fin) {
  const datos = serieYahoo_(codigo, ini, fin);
  return DIVISA_ ? convertir_(datos, ini, fin) : datos;
}

/** La serie tal como la da Yahoo, en la divisa del activo. */
function serieYahoo_(codigo, ini, fin) {
  const p1 = Date.parse(ini + "T00:00:00Z") / 1000 - 2 * 86400;
  const tope = Math.floor(Date.now() / 1000) + 86400;
  const p2 = Math.min(Date.parse(fin.replace("9999", "2999") + "T00:00:00Z") / 1000 + 2 * 86400, tope);
  const r = descargarConCache_(codigo, p1, p2);

  // Cálculo directo de la fecha local (formatDate fila a fila es demasiado lento).
  // Las 2 h de margen absorben el cambio de horario de verano en velas diarias.
  const meta = r.meta;
  const desfase = (meta.gmtoffset || 0) + 7200;
  const dia = ts => new Date((ts + desfase) * 1000).toISOString().slice(0, 10);

  const tiempos = r.timestamp || [];
  const cierres = (r.indicators.quote[0] || {}).close || [];
  const ajustados = ((r.indicators.adjclose || [])[0] || {}).adjclose || [];
  const mapa = new Map(); // una sola fila por fecha: [cierre, ajustado]

  for (let i = 0; i < tiempos.length; i++) {
    if (cierres[i] > 0) mapa.set(dia(tiempos[i]), [cierres[i], ajustados[i]]);
  }

  // La cotización más reciente a veces solo está en la cabecera
  if (meta.regularMarketTime && meta.regularMarketPrice > 0) {
    let f;
    if (meta.exchangeTimezoneName) {
      try {
        f = Utilities.formatDate(
          new Date(meta.regularMarketTime * 1000), meta.exchangeTimezoneName, "yyyy-MM-dd");
      } catch (err) {
        f = new Date((meta.regularMarketTime + (meta.gmtoffset || 0)) * 1000)
          .toISOString().slice(0, 10);
      }
    } else {
      f = new Date((meta.regularMarketTime + (meta.gmtoffset || 0)) * 1000)
        .toISOString().slice(0, 10);
    }
    const previo = mapa.get(f);
    const factor = previo && previo[0] > 0 && previo[1] != null ? previo[1] / previo[0] : 1;
    mapa.set(f, [meta.regularMarketPrice,
      ajustados.length ? meta.regularMarketPrice * factor : null]);
  }

  corregirSplits_(mapa, (r.events || {}).splits, dia);

  const datos = Array.from(mapa.keys())
    .filter(f => f >= ini && f <= fin)
    .sort()
    .map(f => ({
      f: f,
      p: Math.round(mapa.get(f)[0] * 1e6) / 1e6,
      a: mapa.get(f)[1] != null ? Math.round(mapa.get(f)[1] * 1e6) / 1e6 : null
    }));

  datos.meta = meta;
  datos.eventos = extraerEventos_(r.events, dia, ini, fin);
  return datos;
}

/** Extrae dividendos, splits, contrasplits y cualquier otro evento de Yahoo. */
function extraerEventos_(events, dia, ini, fin) {
  const lista = [];
  if (!events) return lista;

  Object.keys(events).forEach(clave => {
    const grupo = events[clave];
    if (!grupo || typeof grupo !== "object") return;
    const items = Array.isArray(grupo) ? grupo : Object.values(grupo);

    items.forEach(ev => {
      if (!ev || typeof ev !== "object") return;
      const ts = ev.date != null ? ev.date
        : ev.startDate != null ? ev.startDate
        : ev.timestamp != null ? ev.timestamp
        : ev.time;
      if (typeof ts !== "number") return;
      const f = dia(ts);
      if (f < ini || f > fin) return;

      if (clave === "dividends") {
        if (typeof ev.amount === "number") {
          lista.push({ tipo: "DIV", f: f, importe: ev.amount });
        }
        return;
      }

      if (clave === "splits") {
        const num = Number(ev.numerator);
        const den = Number(ev.denominator);
        const ratio = ev.splitRatio || (num && den ? num + ":" + den : "");
        const esContra = num > 0 && den > 0 && num < den;
        const etiqueta = (esContra ? "Contrasplit" : "Split") + (ratio ? " " + ratio : "");
        lista.push({ tipo: "SPLIT", f: f, texto: etiqueta });
        return;
      }

      if (clave === "capitalGains") {
        if (typeof ev.amount === "number") {
          lista.push({ tipo: "CAPGAIN", f: f, importe: ev.amount });
        }
        return;
      }

      // Cualquier otro evento que devuelva Yahoo (resultados, etc.)
      const nombres = { earnings: "Resultados", earn: "Resultados" };
      const detalles = Object.keys(ev)
        .filter(k => k !== "date" && k !== "startDate" && k !== "timestamp" && k !== "time" && ev[k] != null)
        .map(k => k + ": " + (typeof ev[k] === "object" && ev[k].raw !== undefined ? ev[k].raw : ev[k]));
      const titulo = nombres[clave] || clave;
      lista.push({
        tipo: "OTRO",
        f: f,
        texto: detalles.length ? titulo + " (" + detalles.join(", ") + ")" : titulo
      });
    });
  });

  return lista;
}

/**
 * Red de seguridad: Yahoo entrega los precios ya ajustados por splits, pero a
 * veces falla. Si la serie conserva el salto del split, se ajusta lo anterior.
 * Solo se puede detectar con factores grandes (5x4 o más).
 */
function corregirSplits_(mapa, splits, dia) {
  const fechas = Array.from(mapa.keys()).sort();
  Object.values(splits || {})
    .sort((a, b) => a.date - b.date)
    .forEach(split => {
      const factor = split.numerator / split.denominator;
      if (!(factor >= 1.25 || factor <= 0.8)) return;

      const fecha = dia(split.date);
      const i = fechas.findIndex(f => f >= fecha);
      if (i <= 0) return;

      [0, 1].forEach(col => { // cierre y ajustado, por separado
        const salto = mapa.get(fechas[i - 1])[col] / mapa.get(fechas[i])[col];
        if (!(Math.abs(Math.log(salto / factor)) < 0.15)) return; // ya ajustado
        for (let j = 0; j < i; j++) {
          const fila = mapa.get(fechas[j]);
          if (fila[col] != null) fila[col] /= factor;
        }
      });
    });
}

/**
 * Igual que descargar_, pero guarda la respuesta 15 minutos (comprimida) para
 * que varias celdas no pidan lo mismo. Lo que supera 100 KB no se guarda.
 */
function descargarConCache_(codigo, desde, hasta) {
  const cache = CacheService.getScriptCache();
  const clave = ["yf", codigo, Math.floor(desde / 86400), Math.floor(hasta / 86400)].join("|");
  const guardado = cache.get(clave);
  if (guardado) return descomprimir_(guardado);

  const r = descargar_(codigo, desde, hasta);
  const texto = comprimir_(r);
  if (texto.length < 100000) cache.put(clave, texto, 900);
  return r;
}

/** Objeto -> texto comprimido, para que quepa en la caché. */
function comprimir_(objeto) {
  return Utilities.base64Encode(
    Utilities.gzip(Utilities.newBlob(JSON.stringify(objeto))).getBytes());
}

/** El camino inverso de comprimir_. */
function descomprimir_(texto) {
  const zip = Utilities.newBlob(Utilities.base64Decode(texto), "application/x-gzip");
  return JSON.parse(Utilities.ungzip(zip).getDataAsString());
}

/** Llama a Yahoo, alternando servidores y reintentando si hay bloqueo temporal. */
function descargar_(codigo, desde, hasta) {
  const servidores = ["query1", "query2", "query1", "query2"];
  let estado = 0;

  for (let i = 0; i < servidores.length; i++) {
    const url = "https://" + servidores[i] + ".finance.yahoo.com/v8/finance/chart/" +
      encodeURIComponent(codigo) +
      "?period1=" + desde + "&period2=" + hasta + "&interval=1d&events=div%2Csplits%2CcapitalGains%2Cearn";

    const resp = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: { "User-Agent": "Mozilla/5.0" }
    });
    estado = resp.getResponseCode();

    if (estado === 200) {
      const json = JSON.parse(resp.getContentText());
      const res = json && json.chart && json.chart.result && json.chart.result[0];
      if (!res) throw new Error("Sin datos de " + codigo + " para ese periodo");
      return res;
    }
    if (estado === 400 || estado === 422) throw new Error("Sin datos de " + codigo + " para ese periodo");
    if (estado === 404) throw new Error("Código no encontrado en Yahoo: " + codigo);
    Utilities.sleep(1000 * (i + 1));
  }
  throw new Error("Yahoo no responde (HTTP " + estado + "). Prueba en unos minutos.");
}

/** Texto de la página de Yahoo, sin etiquetas (caché de 15 min). Vacío si no responde. */
function paginaYahoo_(codigo) {
  const cache = CacheService.getScriptCache();
  const clave = "pag|" + codigo;
  const guardado = cache.get(clave);
  if (guardado) return guardado;

  const resp = UrlFetchApp.fetch(
    "https://finance.yahoo.com/quote/" + encodeURIComponent(codigo) + "/",
    { muteHttpExceptions: true, headers: { "User-Agent": "Mozilla/5.0" } });
  if (resp.getResponseCode() !== 200) return "";

  const texto = resp.getContentText()
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<[^>]+>/g, " ")
    .replace(/\s+/g, " ");
  if (texto.length < 100000) cache.put(clave, texto, 900);
  return texto;
}

/** Cookie y crumb de Yahoo Finance (caché de 30 min). null si falla. */
function sesionYahoo_(forzar) {
  const cache = CacheService.getScriptCache();
  const clave = "yf|sesion";
  if (!forzar) {
    const guardada = cache.get(clave);
    if (guardada) return JSON.parse(guardada);
  }

  const inicio = UrlFetchApp.fetch("https://fc.yahoo.com",
    { muteHttpExceptions: true, headers: { "User-Agent": "Mozilla/5.0" } });
  const cabeceras = inicio.getAllHeaders();
  const claveCookie = Object.keys(cabeceras).find(k => k.toLowerCase() === "set-cookie");
  const cookie = [].concat((claveCookie && cabeceras[claveCookie]) || [])
    .map(c => c.split(";")[0]).join("; ");
  if (!cookie) return null;

  const r1 = UrlFetchApp.fetch("https://query1.finance.yahoo.com/v1/test/getcrumb", {
    muteHttpExceptions: true,
    headers: { "User-Agent": "Mozilla/5.0", "Cookie": cookie }
  });
  const crumb = r1.getContentText().trim();
  if (r1.getResponseCode() !== 200 || !crumb) return null;

  const sesion = { cookie: cookie, crumb: crumb };
  cache.put(clave, JSON.stringify(sesion), 1800);
  return sesion;
}

/** API de resumen de Yahoo, que exige cookie y "crumb". null si falla. */
function resumenYahoo_(codigo, modulos) {
  for (let intento = 0; intento < 2; intento++) {
    const sesion = sesionYahoo_(intento > 0);
    if (!sesion) return null;

    const url = "https://query1.finance.yahoo.com/v10/finance/quoteSummary/" +
      encodeURIComponent(codigo) + "?modules=" + modulos +
      "&crumb=" + encodeURIComponent(sesion.crumb);
    const resp = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: { "User-Agent": "Mozilla/5.0", "Cookie": sesion.cookie }
    });
    const estado = resp.getResponseCode();
    if (estado === 200) {
      const json = JSON.parse(resp.getContentText());
      return (json && json.quoteSummary && json.quoteSummary.result && json.quoteSummary.result[0]) || null;
    }
    if (estado !== 401 && estado !== 403) return null;
  }
  return null;
}


/* ============================================================================
 *  8. FORMATO Y ENLACES
 * ========================================================================== */

/** Aplica el formato que corresponde a una fórmula =CT(...). */
function darFormato_(celda, formula, tope) {
  const args = argumentos_(formula);
  if (!args) return;

  const hoja = celda.getSheet();
  if (/^\s*gr[aá]fica/i.test(String(valorArgumento_(hoja, args[0])))) return;
  const sinReal = separarReal_([1, 2, 3, 4, 5].map(i => valorArgumento_(hoja, args[i]))).args;
  const sinDiv = separarSinDividendos_(sinReal);
  const sinDivisa = separarDivisa_(sinDiv.args);
  const usados = sinDivisa.args.filter(x => x !== "" && x !== undefined);
  // Si el 2.º argumento o el "cuándo" apunta a una celda vacía, CT devuelve "" (no hay nada que formatear)
  if (args.length > 1 && !usados.length && !sinDiv.sinDiv &&
      (!sinDivisa.divisa || sinDivisa.args[0] === "")) return;
  if (sinDivisa.primerVacio && admitePeriodo_(usados[0])) return;
  const tipo = tipoResultado_(usados.length ? usados[0] : undefined, usados[1], sinDiv.sinDiv);
  if (!tipo) return;

  const fila = celda.getRow();
  const col = celda.getColumn();
  const aplicar = (f, c, n, formato) => {
    const filas = Math.min(n, hoja.getMaxRows() - f + 1);
    if (filas < 1 || c > hoja.getMaxColumns()) return;
    hoja.getRange(f, c, filas, 1).setNumberFormat(FORMATOS_[formato]);
  };

  if (tipo === "FECHA_HORA") {
    aplicar(fila, col, 1, tipo);
    if (sinHora_(celda, tope)) aplicar(fila, col, 1, "FECHA"); // fondos: solo fecha
    return;
  }
  if (FORMATOS_[tipo]) return aplicar(fila, col, 1, tipo);

  // Repartos: dos columnas sin cabecera y de tamaño conocido
  const repartos = { COMPOSICION: 6, SECTORES: 11, CALIDAD: 9 };
  if (repartos[tipo]) return aplicar(fila, col + 1, repartos[tipo], "PCT");
  if (tipo === "HOLDINGS") return aplicar(fila + 1, col + 2, 10, "PCT");

  // Tablas largas: hay que esperar a que se calculen para saber su tamaño
  let n = filasDeTabla_(celda, tope);
  const cargada = n !== null;
  // Si aún está cargando, se formatea el hueco libre que va a ocupar
  if (!cargada) {
    n = huecoLibre_(celda, tipo === "TABLA" ? 3 : 2, filasPrevistas_(tipo, usados));
  }
  if (!n) return;
  aplicar(fila + 1, col, n, "FECHA");
  aplicar(fila + 1, col + 1, n, tipo === "TABLA_YIELD" ? "PCT" : "PRECIO");
  if (tipo === "HISTORICO" && cargada && col + 2 <= hoja.getMaxColumns() &&
      hoja.getRange(fila, col + 2).getDisplayValue() === "Dividendo") {
    aplicar(fila + 1, col + 2, n, "PRECIO");
  }
  if (tipo === "TABLA") {
    const col3 = cargada && col + 2 <= hoja.getMaxColumns()
      ? hoja.getRange(fila, col + 2).getDisplayValue()
      : "";
    if (col3 === "Dividendos") {
      aplicar(fila + 1, col + 2, n, "PRECIO");
      aplicar(fila + 1, col + 3, n, "PCT");
    } else if (cargada || sinDiv.sinDiv) {
      // Sin cargar no se sabe si la 3.ª columna son dividendos o rentabilidad
      aplicar(fila + 1, col + 2, n, "PCT");
    }
  }
}

/** Qué formato pide el resultado. null = texto o no se puede saber. */
function tipoResultado_(opcion, fecha1, sinDiv) {
  if (opcion === null) return null;
  if (opcion === undefined) return sinDiv ? null : "HISTORICO";

  const esFecha = x => x instanceof Date ||
    (typeof x === "number" && x >= 10000) ||
    /^(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}|\d{4}-\d{2}-\d{2})$/.test(String(x).trim());
  if (esFecha(opcion)) return fecha1 ? (sinDiv ? "PCT" : "HISTORICO") : "PRECIO";
  // Dos límites (años, meses, trimestres o fechas) dan tabla de precios o rentabilidad sin dividendos
  const esLimite = x => esFecha(x) ||
    /^(19|20)\d{2}([_-](\d{1,2}|[1-4][TQ]|[TQ][1-4]))?$/i.test(String(x).trim());
  if (esLimite(opcion) && fecha1 &&
      (esLimite(fecha1) || /^actual$/i.test(String(fecha1).trim()))) {
    return sinDiv ? "PCT" : "HISTORICO";
  }

  let o = String(opcion).trim().toUpperCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, "");
  if (o === "") return null;
  if (fecha1 !== undefined && fecha1 !== null) o = unir_(o, fecha1) || o;

  if (!sinDiv && (o === "INICIO" || esPeriodo_(o) ||
      /^(19|20)\d{2}([_-](\d{1,2}|[1-4][TQ]|[TQ][1-4]))?$/.test(o))) {
    return "HISTORICO";
  }

  if (/^(NOMBRE|ISIN|DIVISA|LINK|URL)$/.test(o)) return null;
  if (o === "ACTUAL_FECHA") return "FECHA_HORA";
  if (/^(POSICION|SECTOR)(_|$)/.test(o)) return null; // nombres
  if (o === "AUM") return "ENTERO";
  if (/^(MAX|MIN)_FECHA/.test(o)) return "FECHA";
  if (o === "PER") return "RATIO";
  if (o === "NAV") return "PRECIO";
  if (o === "VOLUMEN") return "ENTERO";
  if (o === "FECHA_LANZAMIENTO") return "FECHA";
  if (/^GRAFICA/.test(o)) return null;
  if (/^FECHA_INICIO$/.test(o)) return "FECHA";
  if (o === "HOLDINGS") return "HOLDINGS";
  if (o === "COMPOSICION") return "COMPOSICION";
  if (o === "SECTORES") return "SECTORES";
  if (o === "CALIDAD_CREDITICIA") return "CALIDAD";
  if (/^TABLA_DIVIDENDOS/.test(o)) return "TABLA_DIVIDENDOS";
  if (/^TABLA_YIELD/.test(o)) return "TABLA_YIELD";
  if (/^TABLA/.test(o)) return "TABLA";
  if (/DRAWD/.test(o)) return "PCT";
  if (/^(ACTUAL|MAX|MIN)(_|$)/.test(o) || /_CIERRE$/.test(o) ||
      (/^DIVIDENDOS/.test(o) && !/_SOBRE_COMPRA/.test(o))) return "PRECIO";
  return "PCT"; // rentabilidades, yield, TER y cualquier otro cociente
}

/** Argumentos de =CT(...) o =SI.ERROR(CT(...); ...). null en otro caso. */
function argumentos_(formula) {
  const m = String(formula).match(
    /^=\s*((?:IFERROR|SI\.ERROR)\s*\(\s*)?(?:CT|COTIZACIONES)\s*\(/i);
  if (!m) return null;

  const args = [];
  let actual = "", nivel = 0, comillas = false;
  for (let i = m[0].length; i < formula.length; i++) {
    const c = formula[i];
    if (c === '"') comillas = !comillas;
    if (!comillas) {
      if (c === "(") nivel++;
      if (c === ")") {
        if (nivel === 0) {
          const resto = formula.slice(i + 1).trim();
          // Sin envoltorio no puede haber nada detrás; con SI.ERROR solo su separador o cierre
          if (m[1] ? !/^[;,)]/.test(resto) : resto !== "") return null;
          args.push(actual);
          return args;
        }
        nivel--;
      }
      if ((c === ";" || c === ",") && nivel === 0) {
        args.push(actual);
        actual = "";
        continue;
      }
    }
    actual += c;
  }
  return null;
}

/** Valor de un argumento literal o de una celda. null si es una expresión. */
function valorArgumento_(hoja, texto) {
  if (texto === undefined) return undefined;
  const a = texto.trim();
  const literal = a.match(/^"(.*)"$/);
  if (literal) return literal[1];
  if (/^\d+(\.\d+)?$/.test(a)) return Number(a);
  if (/^(('[^']+'|[\wÀ-ÿ]+)!)?\$?[A-Z]{1,3}\$?\d+$/i.test(a)) {
    const rango = a.indexOf("!") >= 0 ? hoja.getParent().getRange(a) : hoja.getRange(a);
    return rango.getValue();
  }
  return null;
}

/**
 * Espera a la tabla y devuelve cuántas filas tiene, sin la cabecera.
 * 0 si da error y null si sigue cargando o se alcanza el tiempo límite.
 */
function filasDeTabla_(celda, tope) {
  const hoja = celda.getSheet();
  for (let intento = 0; intento < 10; intento++) {
    SpreadsheetApp.flush();
    const texto = celda.getDisplayValue();
    if (texto === "Fecha") {
      const columna = hoja.getRange(celda.getRow(), celda.getColumn(),
        hoja.getMaxRows() - celda.getRow() + 1, 1).getDisplayValues();
      let n = 1;
      while (n < columna.length && columna[n][0] !== "") n++;
      return n - 1;
    }
    if (/^#/.test(texto)) return 0; // error
    if (tope && Date.now() >= tope) return null;
    Utilities.sleep(1000);
  }
  return null;
}

/** Espera al dato de "actual_fecha" y dice si llega sin hora. */
function sinHora_(celda, tope) {
  for (let intento = 0; intento < 5; intento++) {
    SpreadsheetApp.flush();
    const texto = celda.getDisplayValue();
    if (/\d{2}:\d{2}$/.test(texto)) return /00:00$/.test(texto);
    if (tope && Date.now() >= tope) return false;
    Utilities.sleep(1000);
  }
  return false;
}

/** Número máximo de filas que puede tener una tabla (unos 40 años). */
function filasPrevistas_(tipo, usados) {
  if (tipo === "HISTORICO" || tipo === "TABLA_DIVIDENDOS") return 10000;
  const texto = usados.join("_").toUpperCase().replace(/^TABLA(_YIELD)?_?/, "");
  const m = texto.split("_")[0].match(UNIDADES_);
  if (!m) return 42; // tabla anual
  const porAnio = /^D/.test(m[2]) ? 260 : /^(S|W)/.test(m[2]) ? 52 : /^M/.test(m[2]) ? 12 : 1;
  return Math.min(10000, Math.ceil(40 * porAnio / Number(m[1] || 1)) + 2);
}

/** Filas vacías bajo la fórmula, para no tocar el formato de otros datos. */
function huecoLibre_(celda, columnas, maximo) {
  const hoja = celda.getSheet();
  const filas = Math.min(maximo, hoja.getMaxRows() - celda.getRow());
  if (filas < 1) return 0;
  const valores = hoja.getRange(celda.getRow() + 1, celda.getColumn(), filas, columnas).getValues();
  let n = 0;
  while (n < valores.length && valores[n].every(v => v === "")) n++;
  return n;
}

/** Devuelve la fórmula con enlaces, o null si no hay que cambiarla. */
function conEnlace_(formula, celda) {
  // La función no puede dibujar: la gráfica se envuelve en SPARKLINE
  const args = argumentos_(formula);

  // Forma =CT("grafica"; código; periodo o fechas)
  const primero = args && celda ? valorArgumento_(celda.getSheet(), args[0]) : null;
  if (/^=\s*(CT|COTIZACIONES)/i.test(formula) && /^\s*gr[aá]fica/i.test(String(primero)) &&
      args.length > 1) {
    const sep = formula.indexOf(";") >= 0 ? ";" : ",";
    const resto = [args[1], '"' + String(primero).trim() + '"'].concat(args.slice(2));
    return "=SPARKLINE(CT(" + resto.map(a => a.trim()).join(sep + " ") + "))";
  }
  // La opción puede ir escrita en la fórmula o en una celda
  const opcion = args && celda ? valorArgumento_(celda.getSheet(), args[1]) : null;
  if (/^=\s*(CT|COTIZACIONES)/i.test(formula) && /^\s*gr[aá]fica/i.test(String(opcion))) {
    return "=SPARKLINE(" + String(formula).replace(/^=\s*/, "") + ")";
  }

  const m = String(formula).match(
    /^=\s*(?:CT|COTIZACIONES)\s*\((.+?)\s*([;,])\s*"(link|holdings)"\s*\)\s*$/i);
  if (!m || !parentesisCorrectos_(m[1])) return null;

  const arg = m[1].trim();
  const sep = m[2];
  const url = '"' + URL_YAHOO_ + '"';

  if (m[3].toLowerCase() === "link") {
    return "=HYPERLINK(" + url + "&ENCODEURL(" + arg + ')&"/"' + sep +
      " CT(" + arg + sep + ' "NOMBRE"))';
  }

  return "=LET(t" + sep + " CT(" + arg + sep + ' "holdings")' + sep +
    " IF(COLUMNS(t)<3" + sep + " t" + sep +
    " LET(s" + sep + " INDEX(t" + sep + "0" + sep + "1)" + sep +
    " HSTACK(ARRAYFORMULA(IF(s" + '="Símbolo"' + sep + ' "Símbolo"' + sep +
    ' IF(s=""' + sep + ' ""' + sep +
    " HYPERLINK(" + url + "&ENCODEURL(s)" + sep + " s))))" + sep +
    " CHOOSECOLS(t" + sep + "2" + sep + "3)))))";
}

/** Comprueba que el argumento capturado no se sale de su función. */
function parentesisCorrectos_(texto) {
  let nivel = 0;
  for (const c of texto.replace(/"[^"]*"/g, "")) {
    if (c === "(") nivel++;
    if (c === ")" && --nivel < 0) return false;
  }
  return nivel === 0;
}


/* ============================================================================
 *  9. FECHAS
 * ========================================================================== */

/** Fecha de hoy según la zona horaria de la hoja. */
function hoyISO_() {
  const zona = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return Utilities.formatDate(new Date(), zona, "yyyy-MM-dd");
}

/** Convierte la entrada (fecha, número de serie o texto) a "yyyy-MM-dd". */
function fechaISO_(fecha) {
  if (Object.prototype.toString.call(fecha) === "[object Date]") {
    if (isNaN(fecha.getTime())) throw new Error("Fecha no válida");
    const zona = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    return Utilities.formatDate(fecha, zona, "yyyy-MM-dd");
  }
  if (typeof fecha === "number") {
    // 1/12/26 sin comillas en una fórmula es una división, no una fecha
    if (fecha < 10000) throw new Error('Fecha no válida: usa una celda, "1/12/2026" entre comillas o DATE(2026;12;1)');
    return new Date(Date.UTC(1899, 11, 30) + Math.floor(fecha) * 86400000).toISOString().slice(0, 10);
  }
  const t = String(fecha).trim();
  let a, mes, d;
  const m = t.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2}|\d{4})$/); // dd/mm/aa o dd/mm/aaaa
  if (m) {
    a = Number(m[3].length === 2 ? "20" + m[3] : m[3]);
    mes = Number(m[2]);
    d = Number(m[1]);
  } else if (/^\d{4}-\d{2}-\d{2}$/.test(t)) {
    [a, mes, d] = t.split("-").map(Number);
  } else {
    throw new Error("Fecha no válida: " + t);
  }
  const dt = new Date(Date.UTC(a, mes - 1, d));
  if (dt.getUTCFullYear() !== a || dt.getUTCMonth() !== mes - 1 || dt.getUTCDate() !== d) {
    throw new Error("Fecha no válida: " + t);
  }
  return dt.toISOString().slice(0, 10);
}

/** Resta días naturales a una fecha. */
function restarDias_(iso, dias) {
  return new Date(Date.parse(iso) - dias * 86400000).toISOString().slice(0, 10);
}

/** Resta meses a una fecha; 31 de marzo menos 1 mes = último día de febrero. */
function restarMeses_(iso, meses) {
  const p = iso.split("-").map(Number);
  const ultimoDia = new Date(Date.UTC(p[0], p[1] - meses, 0)).getUTCDate();
  return new Date(Date.UTC(p[0], p[1] - 1 - meses, Math.min(p[2], ultimoDia)))
    .toISOString().slice(0, 10);
}