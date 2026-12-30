# =COTIZACIONES()

Una única fórmula personalizada para **Google Sheets** que descarga precios, eventos corporativos, dividendos, rentabilidades, métricas de riesgo y composición de cartera de acciones, ETF, fondos e índices directamente desde **Yahoo Finance**.

> Funciona escribiendo **`=COTIZACIONES(...)`** o su forma corta **`=CT(...)`**.

---

## De un vistazo: ¿qué puedes consultar?

La fórmula siempre sigue el mismo orden (solo el primer dato es obligatorio):

```excel
=CT( activo ; dato ; cuándo ; divisa ; país )
```

### Las funciones principales

| Quiero saber... | Fórmula de ejemplo | Qué devuelve |
| :--- | :--- | :--- |
| **Último precio** | `=CT("IVV"; "actual")` | Precio más reciente |
| **Precio en una fecha** | `=CT("IVV"; "31/12/2024")` | Cierre de ese día (o el anterior hábil) |
| **Histórico de precios y eventos** | `=CT("IVV"; "2024")` | Tabla con cierres, dividendos y eventos de 2024 *(+ último cierre de dic 2023)* |
| **Histórico entre dos fechas** | `=CT("IVV"; "1/1/2024"; "30/6/2024")` | Tabla de precios y eventos entre esas fechas |
| **Minigráfica en la celda** | `=CT("IVV"; "grafica"; "5a")` | Gráfico *sparkline* dentro de la celda |
| **Rentabilidad total (con dividendos)** | `=CT("IVV"; "rentabilidad"; "2024")` | Rentabilidad total del año 2024 |
| **Rentabilidad sin dividendos** | `=CT("IVV"; "rentabilidad"; "2024"; "sin_dividendos")` | Solo variación de precio |
| **Rentabilidad anualizada (CAGR)** | `=CT("IVV"; "rentabilidad_anualizada"; "5a")` | Media compuesta anual |
| **Rentabilidad real (con inflación)** | `=CT("IVV"; "rentabilidad_real"; "5a"; "EUR")` | Descontando el IPCA de Eurostat |
| **Tabla resumen por periodos** | `=CT("IVV"; "tabla")` | Fecha, Cotización, Dividendos *(si hay)* y Rentabilidad año a año |
| **Solo los dividendos del periodo** | `=CT("IVV"; "tabla_dividendos"; "2024")` | Tabla únicamente con fechas ex-dividendo e importes |
| **Yield (últimos 12 meses)** | `=CT("IVV"; "yield")` | Rentabilidad por dividendo bruta |
| **Riesgo (volatilidad / caída)** | `=CT("IVV"; "maximo_drawdown"; "5a")` | Peor caída desde un máximo en 5 años |
| **Datos y cartera de un ETF/fondo** | `=CT("IVV"; "holdings")` | Top 10 posiciones (también `ter`, `aum`, `sectores`, `composicion`...) |

> **Conversión automática de divisa:** añade `"EUR"`, `"USD"`, `"GBP"`, `"CHF"`, etc. al final de cualquier consulta de precios, rentabilidades, riesgo o dividendos:
> `=CT("IVV"; "rentabilidad"; "2024"; "EUR")`

---

### Cómo se ven las tablas principales

* **`=CT("IVV"; "2024")`** *(la columna `Dividendo` y `Eventos` solo aparecen si existen datos en ese periodo; la primera fila muestra siempre el cierre inmediatamente anterior al periodo)*:

| Fecha | Cierre | Dividendo | Eventos |
| :---: | :---: | :---: | :--- |
| 29/12/2023 | 477,42 | | |
| 02/01/2024 | 474,80 | | |
| ... | ... | ... | ... |
| 25/03/2024 | 522,10 | 1,68 | |

* **`=CT("IVV"; "tabla")`** *(la columna `Dividendos` aparece automáticamente si el activo reparte dividendos)*:

| Fecha | Cotización | Dividendos | Rentabilidad |
| :---: | :---: | :---: | :---: |
| 30/12/2026 | 610,25 | 7,42 | 16,40% |
| 31/12/2025 | 531,10 | 6,95 | 18,12% |
| ... | ... | ... | ... |

* **`=CT("IVV"; "tabla_dividendos"; "2024")`**:

| Fecha | Dividendo |
| :---: | :---: |
| 25/03/2024 | 1,68 |
| 24/06/2024 | 1,75 |
| ... | ... |

---

## Instalación (2 minutos)

1. Pulsa en el botón de abajo para abrir el código y haz clic en el icono de **copiar** (arriba a la derecha, *Copy raw file*):

   [![Copiar archivo cotizaciones.gs](https://img.shields.io/badge/Copiar_archivo-cotizaciones.gs-2ea44f?style=for-the-badge)](./cotizaciones.gs)

2. Abre tu hoja de Google Sheets, ve a **Extensiones > Apps Script**, borra lo que haya por defecto, pega el código y guarda (**Ctrl + S**).
3. En tu hoja, ve a **Archivo > Configuración** y elige la región **España** *(solo hay que cambiarla si no es tu opción por defecto)*, para usar coma decimal y separar los argumentos con punto y coma `;`.

> **Nota sobre el formato automático:** el script incluye un disparador `onEdit` que da formato automático a fechas, precios y porcentajes al escribir la fórmula, y reescribe automáticamente `link`, `holdings` y `grafica` para generar hipervínculos y minigráficas.

---

## Cómo funciona la fórmula

### 1. El activo (código de Yahoo Finance)
Usa el ticker exacto que aparece en Yahoo Finance:
* Acciones / ETF EE. UU.: `"IVV"`, `"AAPL"`, `"NVDA"`
* ETF europeos: `"VWCE.DE"`, `"I500.DE"`, `"EQQQ.MI"`
* Bolsa española: `"ITX.MC"`, `"SAN.MC"`
* Índices: `"^SP500TR"`, `"^IBEX"`

### 2. El "cuándo" (funciona igual en todas las métricas)

| Formato | Significado |
| :--- | :--- |
| `"5a"`, `"18m"`, `"7s"`, `"30d"` | Últimos años, meses, semanas o días |
| `"ytd"` | Desde el inicio del año actual |
| `"2024"` | Año natural completo |
| `"2024_3t"`, `"2024_08"` | Un trimestre o un mes concreto |
| `"inicio"` | Desde el primer dato disponible en Yahoo |
| `"2019"; "2024"` | De un año (o mes) a otro |
| `"31/12/2023"; "30/6/2025"` | Entre dos fechas concretas (`"actual"` vale como fecha final) |
| `"3a"; "31/12/2022"` | Un periodo terminado en una fecha concreta |

**Cómo se mide:** todo periodo parte del **último cierre anterior** a él. Por ejemplo, `"2024"` toma como punto de partida el último cierre de diciembre de 2023 hasta el último cierre de 2024. En las listas de cotizaciones de un periodo, se incluye esa fila inicial de referencia y se muestran únicamente los dividendos y eventos ocurridos dentro del periodo pedido.

---

## Guía completa de datos disponibles

### A) Precios y cotizaciones
* `=CT("IVV")` — Todo el histórico disponible (Fecha, Cierre y, si los hay, Dividendo y Eventos).
* `=CT("IVV"; "5a")` / `=CT("IVV"; "2024")` / `=CT("IVV"; "ytd")` — Cotizaciones y eventos de ese periodo (+ último cierre inmediatamente anterior).
* `=CT("IVV"; "1/1/2024"; "30/6/2024")` — Cotizaciones y eventos entre dos fechas.
* `=CT("IVV"; "31/12/2024")` — Precio de cierre en una fecha concreta.
* `=CT("IVV"; "actual")` — Última cotización disponible.
* `=CT("IVV"; "actual_fecha")` — Fecha (y hora, si aplica) de la última valoración.
* `=CT("IVV"; "cierre"; "2024")` — Último cierre de un año, trimestre o mes.
* `=CT("IVV"; "max")` / `=CT("IVV"; "min"; "52s")` — Máximo o mínimo de cierre (histórico o de un periodo).
* `=CT("IVV"; "max_fecha")` / `=CT("IVV"; "min_fecha"; "52s")` — Día en que se alcanzó ese máximo o mínimo.
* `=CT("IVV"; "grafica"; "5a")` — Minigráfica en la celda (también `=CT("grafica"; "IVV"; "5a")`).

### B) Rentabilidades (con dividendos reinvertidos por defecto)
* `=CT("IVV"; "rentabilidad")` — Rentabilidad total acumulada desde el inicio.
* `=CT("IVV"; "rentabilidad"; "5a")` — Rentabilidad total del periodo.
* `=CT("IVV"; "rentabilidad"; "2024")` — Rentabilidad de un año natural.
* `=CT("IVV"; "rentabilidad"; "2019"; "2024")` — Rentabilidad entre dos años o fechas.
* `=CT("IVV"; "rentabilidad_anualizada")` / `=CT("IVV"; "rentabilidad_anualizada"; "5a")` — Rentabilidad anual compuesta (CAGR).
* `=CT("IVV"; "fecha_inicio")` — Primera fecha con cotización en Yahoo.
* `=CT("IVV"; "fecha_lanzamiento")` — Fecha de creación del fondo o ETF.
* `=CT("IVV"; "tabla")` / `=CT("IVV"; "tabla"; "6m")` — Tabla periódica con Fecha, Cotización, Dividendos *(si hay)* y Rentabilidad.

### C) Riesgo
* `=CT("IVV"; "volatilidad")` / `=CT("IVV"; "volatilidad"; "5a")` — Volatilidad anualizada (por defecto, 1 año).
* `=CT("IVV"; "drawdown_actual")` — Caída actual desde el máximo del periodo (por defecto, todo el histórico).
* `=CT("IVV"; "maximo_drawdown")` / `=CT("IVV"; "maximo_drawdown"; "5a")` — Peor caída desde un máximo hasta un valle.

### D) Dividendos (brutos, por participación)
* `=CT("IVV"; "dividendos"; "2024")` / `=CT("IVV"; "dividendos"; "5a")` — Suma de dividendos en el periodo.
* `=CT("IVV"; "dividendos_sobre_compra"; "5a")` — Dividendos cobrados divididos entre el precio al inicio del periodo.
* `=CT("IVV"; "tabla_dividendos")` / `=CT("IVV"; "tabla_dividendos"; "2024")` — Tabla únicamente con los dividendos (Fecha y Dividendo).
* `=CT("IVV"; "yield")` — Dividendos de los últimos 12 meses / precio actual.
* `=CT("IVV"; "yield"; "2023")` — Dividendos de 2023 / cierre de 2023 (también admite una fecha concreta).
* `=CT("IVV"; "tabla_yield")` / `=CT("IVV"; "tabla_yield"; "3m")` — Yield anualizado periodo a periodo.

### E) Ficha y cartera (dato actual)
* `=CT("IVV"; "nombre")` — Nombre del activo.
* `=CT("IVV"; "link")` — Nombre con enlace directo a Yahoo Finance.
* `=CT("IVV"; "divisa")` — Moneda en la que cotiza (`GBp` indica peniques).
* `=CT("IVV"; "ter")` — Ratio de gastos anuales.
* `=CT("IVV"; "aum")` — Patrimonio gestionado.
* `=CT("IVV"; "nav")` — Valor liquidativo (ETF).
* `=CT("IVV"; "per")` — Ratio precio / beneficio (TTM).
* `=CT("IVV"; "rotacion")` — Rotación anual de cartera.
* `=CT("IVV"; "volumen")` — Volumen de la última sesión.
* `=CT("IVV"; "composicion")` — Tabla por clase de activo (también individuales: `"acciones"`, `"bonos"`, `"efectivo"`, `"otros"`, `"preferente"`, `"convertibles"`).
* `=CT("IVV"; "holdings")` — Tabla con las principales posiciones (con enlaces a Yahoo).
* `=CT("IVV"; "sectores")` — Reparto sectorial (tabla).
* `=CT("IVV"; "calidad_crediticia")` — Rating crediticio de los bonos (tabla).
* `=CT("IVV"; "posicion"; "1")` — Nombre de la posición número *N*.
* `=CT("IVV"; "concentracion"; "10")` — Peso acumulado de las *N* mayores posiciones.
* `=CT("IVV"; "sector"; "1")` / `=CT("IVV"; "porcentaje_sector"; "1")` — Nombre o peso del sector número *N*.

---

## Ajustes y modificadores combinables

1. **Cambiar de divisa (`"EUR"`, `"USD"`, `"GBP"`, `"JPY"`, `"CHF"`...):**
   Convierte precios, rentabilidades, riesgo y dividendos al tipo de cambio histórico de cada día. *(No aplica a `aum` ni `nav`).*
   ```excel
   =CT("IVV"; "rentabilidad"; "2024"; "EUR")
   =CT("IVV"; "tabla_dividendos"; "5a"; "EUR")
   ```

2. **Calcular sin dividendos (`"sin_dividendos"` o sufijo `"_sin_dividendos"`):**
   Calcula rentabilidades, tablas resumen, volatilidad o drawdowns usando solo la evolución del precio (sin reinvertir dividendos).
   ```excel
   =CT("IVV"; "rentabilidad"; "sin_dividendos")
   =CT("IVV"; "rentabilidad"; "2024"; "sin_dividendos")
   =CT("IVV"; "rentabilidad_sin_dividendos"; "2019"; "2024"; "EUR")
   ```

3. **Descontar la inflación (`"_real"` + código de país opcional):**
   Usa el IPCA mensual de Eurostat (España por defecto si no indicas país; admite `"DE"`, `"FR"`, `"IT"`, `"EUROZONA"`, `"UE"`, etc.). Funciona en rentabilidades y en `"tabla"`.
   ```excel
   =CT("IVV"; "rentabilidad_real"; "2024"; "EUR")
   =CT("IVV"; "rentabilidad_anualizada_real"; "5a"; "EUR"; "DE")
   ```
   > Si el activo cotiza en otra moneda, añade `"EUR"` para no mezclar una rentabilidad en dólares con una inflación en euros.

---

## Otras formas que también funcionan

* **Dato y periodo juntos:** `"maximo_drawdown_5a"`, `"yield_2023"`, `"dividendos_2024"`, `"2024_cierre"`, `"rentabilidad_5a"`, `"rentabilidad_2024"`, `"tabla_dividendos_2024"`.
* **Sufijos combinados:** `"rentabilidad_2024_sin_dividendos"`, `"rentabilidad_EUR"`.
* **Nombres heredados:** `"anualizado"`, `"rentabilidad_inicio"`, `"anualizada_inicio"`.
* **Argumentos en celdas:** cualquiera de los parámetros (ticker, fecha, periodo, divisa, etc.) puede referenciar a una celda.

---

## A tener en cuenta

* Los datos proceden de **Yahoo Finance** (no son oficiales y pueden contener errores, huecos o retrasos). Contrasta siempre antes de tomar decisiones o publicar cifras. Esto no es asesoramiento financiero.
* Las rentabilidades mostradas son **antes de impuestos** y sin comisiones de bróker.
* Google Sheets cachea los resultados de funciones personalizadas; las cotizaciones históricas se guardan en caché de forma temporal (15 minutos en fechas recientes, 6 horas en datos antiguos/ficha).
* En ETF sintéticos (*swap*), la cartera reportada puede no coincidir con la del índice replicado.
* Algunas ampliaciones con derechos (*scrip dividend*) pueden no venir ajustadas en Yahoo.
* Yahoo no dispone de tipos de cambio muy antiguos, y el tipo aplicado no es el oficial del BCE.
* La inflación corresponde al IPCA de Eurostat calculado por meses completos.
