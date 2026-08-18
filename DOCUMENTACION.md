# Documentación Técnica - Dashboard PDI 2026-2030

## 1. Descripción General

El **Dashboard PDI 2026-2030** es una aplicación web interactiva diseñada para visualizar, gestionar y exportar los **Retos del Plan de Desarrollo Institucional** del **Politécnico Grancolombiano** para el periodo 2026-2030.

### Objetivo
- Consolidar la información de retos estratégicos provenientes de una hoja de cálculo Excel
- Presentarlos en un dashboard visual con múltiples vistas
- Permitir filtrado por unidad institucional y área
- Exportar la información en formato Excel y PDF

### Usuario Objetivo
- Gerentes y directores de unidades institucionales
- Equipo de planeación estratégica
- Vicerrectorías y secretarías del Politécnico Grancolombiano

---

## 2. Arquitectura del Proyecto

### 2.1 Estructura de Archivos

```
Retos_Planeacion/
├── index.html                    # Dashboard principal (archivo activo)
├── dashboard_pdi_v2 completo.html # Versión de respaldo/backup
├── Base retos.xlsx               # Archivo de datos fuente
├── Base retos - copia.xlsx       # Copia de respaldo del archivo de datos
├── README.md                     # Descripción mínima del proyecto
├── .gitignore                    # Reglas de exclusión de git
└── DOCUMENTACION.md              # Este documento
```

### 2.2 Tecnologías Utilizadas

| Tecnología | Versión | Propósito |
|------------|---------|-----------|
| HTML5 | - | Estructura del documento |
| CSS3 | - | Estilos y diseño responsivo |
| JavaScript (ES6+) | - | Lógica de la aplicación |
| SheetJS (xlsx) | 0.18.5 | Lectura de archivos Excel (.xlsx) |
| ExcelJS | 4.4.0 | Generación de archivos Excel exportados |
| Font Awesome | 6.5.0 | Iconografía de la interfaz |
| Google Fonts | - | Tipografías DM Sans y DM Serif Display |

### 2.3 Dependencias Externas (CDN)

```html
<!-- Lectura de Excel -->
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>

<!-- Escritura de Excel -->
<script src="https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js"></script>

<!-- Iconos -->
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.0/css/all.min.css">

<!-- Tipografías -->
<link href="https://fonts.googleapis.com/css2?family=DM+Sans:ital,opsz,wght@0,9..40,300;0,9..40,400;0,9..40,500;0,9..40,600;0,9..40,700;1,9..40,300&family=DM+Serif+Display:ital@0;1&display=swap" rel="stylesheet">
```

---

## 3. Modelo de Datos

### 3.1 Columnas del Archivo Excel (Hoja "Retos")

El archivo Excel debe contener una hoja llamada **"Retos"** con las siguientes columnas:

| Columna | Tipo | Descripción |
|---------|------|-------------|
| `Unidad` | Texto | Unidad institucional a la que pertenece el reto |
| `Area` | Texto | Área específica dentro de la unidad |
| `Proceso` | Texto | Proceso al que está asociado |
| `SubProceso` | Texto | Sub-proceso específico |
| `Lider` | Texto | Nombre del responsable del reto |
| `Reto` | Texto | Nombre del reto estratégico |
| `Descripcion` | Texto | Descripción o actividad del reto |
| `EsProyecto` | Booleano | Indica si es un proyecto (VERDADERO/FALSO) |
| `Indicador` | Texto | Indicador de medición del reto |
| `Linea_VA` | Texto | Línea de valor agregado |
| `Objetivo_VA` | Texto | Objetivo de valor agregado |
| `Entregable` | Texto | Entregable esperado del reto |
| `Linea PDI` | Texto | Línea del Plan de Desarrollo Institucional |
| `Objetivo PDI` | Texto | Objetivo asociado del PDI |
| `Desarrollo Sostenible` | Texto | Subcategoría de DS (Financiero/Ambiental/Social) |
| `Fecha Inicio` | Fecha | Fecha de inicio de la actividad |
| `Fecha Fin` | Fecha | Fecha de finalización de la actividad |
| `Justificacion_Asignacion` | Texto | Justificación de la asignación del reto |

### 3.2 Objeto JavaScript Interno (`RAW_DATA`)

Cada fila del Excel se transforma en un objeto con la siguiente estructura:

```javascript
{
  Unidad: string,
  Area: string,
  Proceso: string,
  SubProceso: string,
  Lider: string,
  Reto: string,
  Descripcion: string,
  EsProyecto: boolean,
  Indicador: string,
  Linea_VA: string,
  Objetivo_VA: string,
  Entregable: string,
  "Linea PDI": string,
  "Objetivo PDI": string,
  DesarrolloSostenible: string,  // Normalizado
  LineaPDI: string,              // Original
  LineaPDIKey: string,           // Clave normalizada para agrupación
  FechaInicio: string|Date,
  FechaFin: string|Date,
  Justificacion_Asignacion: string,
  EntregablesList: string[]      // Se agrega durante procesamiento
}
```

---

## 4. Líneas del PDI (Plan de Desarrollo Institucional)

El PDI 2026-2030 está organizado en **6 líneas estratégicas**, agrupadas en 4 categorías principales:

### 4.1 Líneas Regulares

| Línea | Color | Icono | Gradiente |
|-------|-------|-------|-----------|
| **Calidad e innovación educativa** | `#FF0073` (Rosa) | `fa-graduation-cap` | `linear-gradient(135deg, #FF0073 0%, #C40059 100%)` |
| **Expansión con compromiso** | `#FFB500` (Amarillo) | `fa-chart-line` | `linear-gradient(135deg, #FFB500 0%, #D68F00 100%)` |
| **Experiencia centrada en las personas** | `#00B4E3` (Azul) | `fa-users` | `linear-gradient(135deg, #00B4E3 0%, #0085AB 100%)` |

### 4.2 Línea Desarrollo Sostenible (con 3 subdivisiones)

La línea **Desarrollo Sostenible** se agrupa visualmente en una sola columna pero contiene 3 subcategorías:

| Subcategoría | Color | Icono |
|--------------|-------|-------|
| **Financiero** | `#98CA00` (Verde lima) | `fa-coins` |
| **Ambiental** | `#3AA76D` (Verde bosque) | `fa-tree` |
| **Social** | `#0D6E96` (Azul oscuro) | `fa-hands-holding-circle` |

### 4.3 Normalización de Líneas PDI

La función `normalizeLineaPDIKey()` convierte los valores del Excel a las claves internas:

```javascript
// Mapeo de líneas principales
"CALIDAD E INNOVACION EDUCATIVA" → "Calidad e innovación educativa"
"EXPANSION CON COMPROMISO" → "Expansión con compromiso"
"EXPERIENCIA CENTRADA EN LAS PERSONAS" → "Experiencia centrada en las personas"
"DESARROLLO SOSTENIBLE" → Se subdivide según columna "Desarrollo Sostenible":
  - "FINANCIERO" → "Financiero"
  - "AMBIENTAL" → "Ambiental"
  - "SOCIAL" → "Social" (default)
```

---

## 5. Unidades Institucionales

### 5.1 Las 8 Unidades Consolidadas

El dashboard consolida las unidades en **8 categorías institucionales**:

| # | Unidad Consolidada |
|---|-------------------|
| 1 | VICERRECTORÍA ACADÉMICA |
| 2 | VICERRECTORÍA DEL ESTUDIANTE |
| 3 | VICERRECTORÍA DE CRECIMIENTO |
| 4 | VICERRECTORÍA FINANCIERA |
| 5 | SECRETARIA GENERAL |
| 6 | GERENCIA DE TALENTO HUMANO |
| 7 | GERENCIA DE PLANEACIÓN Y GESTIÓN INSTITUCIONAL |
| 8 | GERENCIA DE EDUCACIÓN VIRTUAL |

### 5.2 Mapa de Áreas por Unidad

Cada unidad consolidada agrupa múltiples áreas del Excel:

```javascript
UNIT_AREA_MAP = {
  "VICERRECTORIA ACADEMICA": [
    "VICERRECTORÍA ACADÉMICA",
    "SECRETARIA ACADÉMICA",
    "FSCC",
    "FNGS",
    "FIDI"
  ],
  "VICERRECTORIA DEL ESTUDIANTE": [
    "VICERRECTORÍA DEL ESTUDIANTE",
    "GERENCIA DE TI",
    "GERENCIA DE SERVICIO Y PERMANENCIA",
    "GERENCIA DE OPERACIONES"
  ],
  "VICERRECTORIA DE CRECIMIENTO": [
    "VICERRECTORÍA DE CRECIMIENTO",
    "GERENCIA DE SERVICIOS CORPORATIVOS",
    "GERENCIA DE MERCADEO",
    "GERENCIA DE MATRICULAS"
  ],
  "VICERRECTORIA FINANCIERA": [
    "VICERRECTORÍA FINANCIERA",
    "DIRECCIÓN DE COMPRAS Y ABASTECIMIENTO",
    "DIRECCIÓN DE CONTABILIDAD",
    "DIRECCIÓN DE INFRAESTRUCTURA",
    "DIRECCIÓN DE RELACIONAMIENTO DE CSU",
    "DIRECCIÓN DE SERVICIOS ADMINISTRATIVOS",
    "DIRECCIÓN PLANEACIÓN FINANCIERA Y TESORERÍA"
  ],
  "SECRETARIA GENERAL": ["SECRETARIA GENERAL"],
  "GERENCIA DE TALENTO HUMANO": ["GERENCIA DE TALENTO HUMANO"],
  "GERENCIA DE PLANEACION Y GESTION INSTITUCIONAL": [
    "GERENCIA DE PLANEACIÓN Y GESTIÓN INSTITUCIONAL"
  ],
  "GERENCIA DE EDUCACION VIRTUAL": [
    "GERENCIA DE EDUCACIÓN VIRTUAL."
  ]
};
```

### 5.3 Lógica de Pertenencia a Unidad (`rowBelongsToUnidadConsolidada`)

Un reto pertenece a una unidad consolidada si:
1. **La columna `Unidad` coincide directamente** con el nombre de la unidad consolidada, **O**
2. **La columna `Unidad` es "RECTORIA"** y el **`Area` coincide** con el nombre de la unidad consolidada

```javascript
function rowBelongsToUnidadConsolidada(row, unidadConsolidada) {
  const target = normalizeText(unidadConsolidada);
  const uRow = normalizeText(row.Unidad);
  const aRow = normalizeText(row.Area);
  return uRow === target || (uRow === "RECTORIA" && aRow === target);
}
```

---

## 6. Funcionalidades Principales

### 6.1 Carga de Datos

#### Carga Automática (`autoLoadExcel`)
Al cargar la página, el dashboard intenta cargar automáticamente el archivo `Base retos.xlsx` mediante una petición `fetch()`:

```
Flujo:
1. Intenta cargar "Base_retos_DASHBOARD_PDI.xlsx"
2. Si falla, intenta cargar "Base retos.xlsx"
3. Si ambas fallan, muestra el botón "Cargar Excel" para carga manual
4. Lee la hoja "Retos" del archivo
5. Convierte los datos a JSON y los almacena en RAW_DATA
6. Renderiza el dashboard
```

#### Carga Manual (`cargarExcel`)
El usuario puede cargar un archivo Excel mediante el botón "Cargar Excel":

```
Flujo:
1. Usuario hace clic en "Cargar Excel"
2. Se abre el selector de archivos (acepta .xlsx, .xls)
3. Se lee el archivo como ArrayBuffer
4. Se parsea con SheetJS (XLSX.read)
5. Se busca la hoja "Retos"
6. Se transforma cada fila al formato interno
7. Se populatean los filtros
8. Se renderiza el dashboard
```

### 6.2 Las 3 Vistas del Dashboard

#### Vista 1: "Retos por Línea" (`activeView = "lineas"`)

Presenta los retos organizados en **columnas por línea PDI**:

```
┌─────────────────┬─────────────────┬─────────────────┬─────────────────┐
│ Calidad e       │ Expansión con   │ Experiencia     │ Desarrollo      │
│ innovación      │ compromiso      │ centrada en     │ Sostenible      │
│ educativa       │                 │ las personas    │ (3 subsecciones)│
├─────────────────┼─────────────────┼─────────────────┼─────────────────┤
│ [Reto 1]        │ [Reto 1]        │ [Reto 1]        │ Financiero:     │
│ [Reto 2]        │ [Reto 2]        │                 │ [Reto 1]        │
│                 │                 │                 │ Ambiental:      │
│                 │                 │                 │ [Reto 1]        │
│                 │                 │                 │ Social:         │
│                 │                 │                 │ [Reto 1]        │
└─────────────────┴─────────────────┴─────────────────┴─────────────────┘
```

- **Filtros disponibles**: Unidad, Área
- **Deduplicación**: NO aplica deduplicación por similitud
- **Agrupación**: Solo por línea PDI

#### Vista 2: "Retos por Unidad" (`activeView = "unidad_linea"`)

Muestra los retos de **una unidad específica** organizados por líneas PDI:

- **Filtros disponibles**: Unidad (obligatorio, 8 opciones)
- **Deduplicación**: SÍ aplica deduplicación por similitud cross-línea
- **Comportamiento**: Si un mismo reto aparece en múltiples líneas, se conserva solo la versión más completa

#### Vista 3: "Desglose Retos" (`activeView = "desglose"`)

Vista tabular detallada con **cronograma tipo Gantt**:

```
┌────┬──────────────┬────────────────┬─────────────┬─────────────┬──────────────────────┐
│ #  │ Objetivo PDI │ Reto           │ F. Inicio   │ F. Fin      │ Cronograma 2026      │
├────┼──────────────┼────────────────┼─────────────┼─────────────┼──────────────────────┤
│ 1  │ Objetivo X   │ Nombre Reto    │ 1 Ene 2026  │ 30 Jun 2026 │ ████████░░░░░░░░░░░░ │
│    │              │ → Actividad 1  │ 1 Ene 2026  │ 15 Mar 2026 │ ████░░░░░░░░░░░░░░░░ │
│    │              │ → Actividad 2  │ 1 Mar 2026  │ 30 Jun 2026 │     ████████░░░░░░░░ │
└────┴──────────────┴────────────────┴─────────────┴─────────────┴──────────────────────┘
```

- **Filtros disponibles**: Área
- **Agrupación**: Por línea PDI → Reto → Actividades
- **Cronograma**: Barras Gantt que muestran duración de cada reto y actividad

### 6.3 Sistema de Filtros

#### Filtros por Vista

| Vista | Filtro Unidad | Filtro Unidad (select 8) | Filtro Área |
|-------|---------------|--------------------------|-------------|
| Retos por Línea | ✅ Select dinámico | ❌ | ✅ Select dinámico |
| Retos por Unidad | ❌ | ✅ Select de 8 unidades | ❌ |
| Desglose Retos | ❌ | ❌ | ✅ Select predefinido |

#### Áreas del Desglose (`AREAS_DESGLOSE`)

El filtro de áreas en la vista de desglose usa una lista predefinida de 16 áreas:

```javascript
const AREAS_DESGLOSE = [
  "VICERRECTORÍA ACADÉMICA",
  "VICERRECTORÍA DEL ESTUDIANTE",
  "VICERRECTORÍA FINANCIERA",
  "VICERRECTORÍA DE CRECIMIENTO",
  "GERENCIA DE TALENTO HUMANO",
  "GERENCIA DE PLANEACIÓN Y GESTIÓN INSTITUCIONAL",
  "GERENCIA DE EDUCACIÓN VIRTUAL.",
  "SECRETARIA GENERAL",
  "GERENCIA DE SERVICIO Y PERMANENCIA",
  "GERENCIA DE OPERACIONES",
  "GERENCIA DE TI",
  "FSCC",
  "FNGS",
  "FIDI",
  "GERENCIA DE MERCADEO",
  "SECRETARIA ACADÉMICA"
];
```

#### Función `getFiltered()`

La función principal de filtrado behave differently según la vista activa:

```javascript
function getFiltered() {
  const { unidad, area } = getFilterState();
  
  // En vista "unidad_linea": usa lógica de consolidación
  if (activeView === "unidad_linea") {
    if (!unidad) return [];
    return RAW_DATA.filter(r => rowBelongsToUnidadConsolidada(r, unidad));
  }
  
  // En otras vistas: filtrado directo por Unidad y/o Área
  return RAW_DATA.filter(r => {
    if (unidad && normalizeText(r.Unidad) !== normalizeText(unidad)) return false;
    if (area && normalizeText(r.Area) !== normalizeText(area)) return false;
    return true;
  });
}
```

### 6.4 Exportación a Excel (`exportExcel`)

Genera un archivo `.xlsx` con formato profesional usando la librería ExcelJS.

#### Formato de Exportación según Vista

| Vista | Nombre de Hoja | Columnas |
|-------|----------------|----------|
| Desglose Retos | "Desglose Retos" | #, OBJETIVO PDI, RETO, ACTIVIDADES, F. INICIO, F. FIN |
| Retos por Unidad | "Retos por Unidad" | UNIDAD, ÁREA, RETO, OBJETIVO PDI, ENTREGABLE(S), INDICADOR |
| Retos por Línea | "Dashboard PDI" | Columnas agrupadas por línea (3 columnas por bloque) |

#### Estructura del Excel Exportado (Vista por Línea)

```
Fila 1: Título "Retos asociados al PDI 2026-2030" (merge cells)
Fila 2: Contexto (Unidad, Área, Líder, Total Retos, Proyectos)
Fila 3: Separador
Fila 4+: Contenido por línea PDI
  - Cabecera de línea (color de fondo = color de la línea)
  - Sub-cabecera (si es Desarrollo Sostenible)
  - Fichas de retos con: nombre, objetivo, entregables, indicador
```

#### Características de la Exportación
- **Orientación**: Landscape
- **Ajuste**: fitToWidth: 1, fitToHeight: 0 (múltiples páginas si es necesario)
- **Márgenes**: left: 0.5, right: 0.4, top: 0.5, bottom: 0.5
- **Formato de fechas**: "DD Mes YYYY" (ej: "15 Mar 2026")
- **Nombre del archivo**: `PDI_{Unidad}_{Area}_2026-2030.xlsx`

### 6.5 Exportación a PDF (`exportPDF`)

Genera una ventana emergente con el dashboard formateado para impresión/PDF.

#### Flujo de Exportación PDF

```
1. Se clona el contenido del dashboard
2. Se crea una ventana emergente con HTML completo
3. Se incluyen estilos CSS específicos para PDF
4. Se implementa paginación automática (máx. 2 páginas)
5. Se optimiza la escala para ajustar el contenido
6. Se abre el diálogo de impresión del navegador
```

#### Características del PDF

- **Orientación**: Landscape (horizontal)
- **Tamaño**: A4
- **Escala automática**: Se ajusta entre 0.48 y 1.0 para optimizar el espacio
- **Paginación**: Divide columnas entre página 1 y página 2
- **Texto seleccionable**: No es imagen, el texto se puede copiar
- **Consejo visible**: "Al guardar como PDF, active Gráficos de fondo"

#### Algoritmo de Paginación PDF

```javascript
// Calcula la altura disponible para la página 1
function pageHeightPx() {
  return (210 - 16) * 96 / 25.4;  // A4 height minus margins in pixels
}

// Divide columnas entre página 1 y página 2
function splitColumnsIntoPages(board, availP1) {
  // Para cada columna:
  // 1. Mide la altura del header
  // 2. Mide la altura de cada card
  // 3. Si cabe en availP1 → página 1
  // 4. Si no cabe → página 2
  // 5. Para columnas DS (Desarrollo Sostenible): intenta mantener subsecciones juntas
}
```

---

## 7. Lógica de Negocio

### 7.1 Normalización de Texto (`normalizeText`)

Función fundamental para comparar textos de manera insensible a acentos, puntuación y mayúsculas:

```javascript
function normalizeText(str) {
  return String(str || "")
    .normalize("NFD")                          // Descompone acentos
    .replace(/[\u0300-\u036f]/g, "")           // Elimina marcas de acento
    .replace(/[.,;:]+$/g, "")                  // Elimina puntuación final
    .trim()                                     // Elimina espacios
    .toUpperCase();                             // Convierte a mayúsculas
}

// Ejemplos:
// "Gerencia de Educación Virtual." → "GERENCIA DE EDUCACION VIRTUAL"
// "Vicerrectoría Académica" → "VICERRECTORIA ACADEMICA"
```

### 7.2 Detección de Retos Similares

El sistema implementa un algoritmo sofisticado para detectar retos duplicados o muy similares:

#### 7.2.1 Normalización para Similitud (`normalizeForSimilarity`)

```javascript
function normalizeForSimilarity(s) {
  return String(s || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()                              // Minúsculas
    .replace(/[^a-z0-9\s]/g, " ")              // Solo alfanuméricos
    .replace(/\s+/g, " ")                       // Colapsa espacios
    .trim();
}

// Ejemplo:
// "Remodelación Bloque A - Piso 1" → "remodelacion bloque a piso 1"
```

#### 7.2.2 Coeficiente de Sørensen-Dice (`diceSimilarity`)

Mide la similitud textual basándose en **bigramas de caracteres** (pares de caracteres consecutivos):

```javascript
function diceSimilarity(a, b) {
  const A = getCharBigrams(a);  // Conjunto de bigramas de a
  const B = getCharBigrams(b);  // Conjunto de bigramas de b
  
  // Fórmula: 2 * |A ∩ B| / (|A| + |B|)
  let inter = 0;
  A.forEach(x => { if (B.has(x)) inter++; });
  return (2 * inter) / (A.size + B.size);
}

// Ejemplo:
// "remodelacion bloque a" → bigramas: {"re", "em", "mo", "de", "el", ...}
// "remodelacion bloque b" → bigramas: {"re", "em", "mo", "de", "el", ...}
// Dice = 0.95 (muy similar, solo difiere en "a" vs "b")
```

#### 7.2.3 Contención de Tokens (`jaccardContainment`)

Extrae tokens significativos (eliminando stopwords en español) y mide la contención:

```javascript
const SIM_STOPWORDS = new Set([
  "de", "del", "la", "el", "los", "las", "lo", "para", "con", "por", "que",
  "una", "uno", "un", "y", "o", "a", "en", "su", "sus", "al", "se", "es",
  "como", "este", "esta", "estos", "estas"
]);

function jaccardContainment(a, b) {
  const ta = new Set(tokensSignificativos(a));
  const tb = new Set(tokensSignificativos(b));
  
  // Contención: fracción del set más pequeño que está en el más grande
  let inter = 0;
  ta.forEach(t => { if (tb.has(t)) inter++; });
  const minSize = Math.min(ta.size, tb.size);
  
  return { containment: inter / minSize };
}
```

#### 7.2.4 Algoritmo de Decisión (`areRetosSimilares`)

```javascript
function areRetosSimilares(a, b) {
  const na = normalizeForSimilarity(a);
  const nb = normalizeForSimilarity(b);
  if (na === nb) return true;                    // Exactamente iguales

  const dice = diceSimilarity(a, b);
  const { containment } = jaccardContainment(a, b);

  // Criterio 1: Casi idénticos textualmente + tokens coinciden mayoritariamente
  if (dice >= 0.95 && containment >= 0.70) return true;
  
  // Criterio 2: Uno contiene casi todo el otro + similitud razonable
  if (containment >= 0.80 && dice >= 0.75) return true;

  return false;
}
```

### 7.3 Score de Completitud (`completenessScore`)

Evalúa qué tan completo es un reto basándose en la presencia y longitud de sus campos clave:

```javascript
function completenessScore(r) {
  const obj = String(r["Objetivo PDI"] || "").trim();
  const ind = String(r.Indicador || "").trim();
  const ent = r.EntregablesList || [];
  const desc = String(r.Descripcion || "").trim();
  
  let score = 0;
  if (obj)    score += 100 + Math.min(obj.length, 400) * 0.10;
  if (ind)    score += 100 + Math.min(ind.length, 400) * 0.10;
  if (ent.length) score += 60 * ent.length + ent.reduce((s, e) => s + Math.min(String(e).length, 400), 0) * 0.05;
  if (desc)   score += 30 + Math.min(desc.length, 400) * 0.05;
  
  return score;
}

// Criterios de puntuación:
// - Objetivo PDI: 100 puntos base + 0.10 por carácter (máx. 40)
// - Indicador: 100 puntos base + 0.10 por carácter (máx. 40)
// - Entregables: 60 puntos por entregable + 0.05 por carácter
// - Descripción: 30 puntos base + 0.05 por carácter
```

### 7.4 Proceso de Deduplicación (`dedupeSimilarItems`)

```javascript
function dedupeSimilarItems(items) {
  // 1. Ordenar por completitud descendente (el más completo primero)
  const sorted = [...items].sort((a, b) => 
    completenessScore(b.reto) - completenessScore(a.reto)
  );
  
  const kept = [];
  const taken = new Array(sorted.length).fill(false);

  // 2. Para cada reto no tomado:
  for (let i = 0; i < sorted.length; i++) {
    if (taken[i]) continue;
    const head = cloneItem(sorted[i]);
    taken[i] = true;

    // 3. Comparar con todos los demás no tomados
    for (let j = i + 1; j < sorted.length; j++) {
      if (taken[j]) continue;
      if (areRetosSimilares(head.reto.Reto, sorted[j].reto.Reto)) {
        taken[j] = true;
        // 4. Fusionar entregables del duplicado en el principal
        mergeEntregablesInto(head.reto, sorted[j].reto);
        head.duplicateCount = (head.duplicateCount || 0) + 1;
      }
    }
    kept.push(head);
  }
  return kept;
}
```

### 7.5 Fusión de Entregables (`mergeEntregablesInto`)

```javascript
function mergeEntregablesInto(dst, src) {
  const norm = e => String(e).toLowerCase().replace(/\s+/g, " ").trim();
  const seen = new Set((dst.EntregablesList || []).map(norm));
  
  (src.EntregablesList || []).forEach(e => {
    const k = norm(e);
    if (!seen.has(k) && k) {
      dst.EntregablesList.push(e);
      seen.add(k);
    }
  });
}
```

### 7.6 Parsing de Fechas Excel (`parseExcelDate`)

Maneja múltiples formatos de fecha que pueden venir del Excel:

```javascript
function parseExcelDate(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val)) return val;  // Ya es Date
  
  // Número serial de Excel (ej: 46023 = 1 Ene 2026)
  if (typeof val === "number") {
    if (val > 40000 && val < 80000) {
      const offset = new Date().getTimezoneOffset() * 60000;
      const d = new Date((val - 25569) * 86400000 + offset);
      if (!isNaN(d)) return d;
    }
  }
  
  // String numérico (serial de Excel como texto)
  const num = Number(s);
  if (!isNaN(num) && num > 40000 && num < 80000) { ... }
  
  // Formato de fecha estándar
  let d = new Date(s);
  if (!isNaN(d) && d.getFullYear() >= 2024) return d;
  
  // Formatos DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY
  const parts = s.split(/[\/\-\.]/);
  if (parts.length === 3) {
    // Intenta DD/MM/YYYY
    d = new Date(+parts[0], +parts[1] - 1, +parts[2]);
    // Intenta YYYY/MM/DD
    d = new Date(+parts[2], +parts[1] - 1, +parts[0]);
  }
  
  return null;
}
```

### 7.7 Generación del Cronograma Gantt (`getGanttFraction`)

```javascript
function getGanttFraction(d) {
  if (!d) return -1;
  if (d.getFullYear() !== 2026) return -1;  // Solo año 2026
  
  // Devuelve fracción del año (0-12)
  // Ejemplo: 15 Ene 2026 → 0.49 (0 meses + 15/30.44)
  // Ejemplo: 1 Mar 2026 → 2.0 (2 meses + 0/30.44)
  return d.getMonth() + d.getDate() / 30.44;
}
```

---

## 8. Interfaz de Usuario

### 8.1 Estructura del Layout

```
┌──────────────────────────────────────────────────────────────┐
│ HEADER (fijo)                                                │
│ [Logo] Plan de Desarrollo Institucional                      │
│ [Cargar Excel] [Exportar Excel] [Exportar PDF]               │
├──────────────────────────────────────────────────────────────┤
│ HERO                                                         │
│ ● PDI ● 2026-2030                                           │
│ Retos asociados al PDI 2026-2030                             │
│ Unidad: Todas | Área: Todas | Líder: — | Total: — | Proy: —│
├──────────────────────────────────────────────────────────────┤
│ VIEW TABS                                                    │
│ [Retos por Línea] [Retos por Unidad] [Desglose Retos]       │
├──────────────────────────────────────────────────────────────┤
│ FILTERS BAR (fijo)                                           │
│ Filtros [Select Unidad] [Select Área] [Limpiar]             │
│                                        ● N retos visibles   │
├──────────────────────────────────────────────────────────────┤
│ BOARD / TABLE                                                │
│ (Contenido dinámico según la vista activa)                   │
│                                                              │
├──────────────────────────────────────────────────────────────┤
│ FOOTER                                                       │
│ Politécnico Grancolombiano · PDI 2026–2030 · Dashboard       │
└──────────────────────────────────────────────────────────────┘
```

### 8.2 Componentes de la Interfaz

#### Header
- **Logo**: Icono con gradiente (`fa-chart-gantt`)
- **Título**: "Plan de Desarrollo Institucional"
- **Subtítulo**: "Dashboard Estratégico · 2026–2030"
- **Botones de acción**: Cargar Excel, Exportar Excel, Exportar PDF

#### Hero Section
- **Píldoras**: "PDI" (azul) y "2026–2030" (gris)
- **Título principal**: "Retos asociados al PDI 2026-2030" (con "PDI 2026-2030" en rosa itálica)
- **Contexto**: Unidad, Área, Líder, Total Retos, Proyectos

#### Filtros
- **Estilo**: Sticky (se queda fijo al hacer scroll)
- **Posición**: Debajo del header (top: 64px)
- **Componentes**: Selects con iconos, botón Limpiar, contador de retos

#### Tarjetas de Retos (`.reto-card`)
```html
<div class="reto-card" style="border-left: 3px solid {color}">
  <div class="reto-card-top">
    <div class="reto-name">Nombre del Reto</div>
    <div class="reto-badges">
      <span class="badge-proyecto">Proyecto</span>  <!-- Si EsProyecto -->
      <span class="badge-merged">+2 similares</span>  <!-- Si se fusionó -->
    </div>
  </div>
  <div class="reto-meta">
    <div class="meta-row">
      <i class="fa-solid fa-crosshairs meta-icon"></i>
      <div class="meta-text">
        <strong>Objetivo PDI</strong>
        Texto del objetivo...
      </div>
    </div>
    <!-- Más metadatos... -->
  </div>
</div>
```

### 8.3 Diseño Responsivo

```css
/* Desktop: 4 columnas */
.board {
  grid-template-columns: repeat(4, 1fr);
}

/* Tablet: 2 columnas */
@media (max-width: 1200px) {
  .board { grid-template-columns: repeat(2, 1fr); }
}

/* Móvil: 1 columna */
@media (max-width: 700px) {
  .board { grid-template-columns: 1fr; }
}
```

---

## 9. Paleta de Colores

### 9.1 Variables CSS

```css
:root {
  --c1: #FF0073;           /* Rosa - Calidad e innovación */
  --c2: #98CA00;           /* Verde lima - Financiero */
  --c3: #FFB500;           /* Amarillo - Expansión */
  --c4: #00B4E3;           /* Azul - Experiencia */
  --bg: #F4F6FA;           /* Fondo principal */
  --surface: #FFFFFF;      /* Superficies */
  --border: #E2E8F0;       /* Bordes */
  --text-primary: #0F172A; /* Texto principal */
  --text-secondary: #475569; /* Texto secundario */
  --text-muted: #94A3B8;   /* Texto apagado */
}
```

### 9.2 Colores por Línea PDI

| Línea | Color Primario | Gradiente |
|-------|---------------|-----------|
| Calidad e innovación educativa | `#FF0073` | `linear-gradient(135deg, #FF0073 0%, #C40059 100%)` |
| Expansión con compromiso | `#FFB500` | `linear-gradient(135deg, #FFB500 0%, #D68F00 100%)` |
| Experiencia centrada en las personas | `#00B4E3` | `linear-gradient(135deg, #00B4E3 0%, #0085AB 100%)` |
| Desarrollo Sostenible | `#1F7A3D` | `linear-gradient(135deg, #2E8B57 0%, #155D2E 100%)` |
| ↳ Financiero | `#98CA00` | `linear-gradient(135deg, #98CA00 0%, #72980A 100%)` |
| ↳ Ambiental | `#3AA76D` | `linear-gradient(135deg, #3AA76D 0%, #1F6F52 100%)` |
| ↳ Social | `#0D6E96` | `linear-gradient(135deg, #0D6E96 0%, #084E6D 100%)` |

---

## 10. Diagrama de Flujo de Datos

### 10.1 Flujo de Inicialización

```
DOMContentLoaded
       │
       ▼
     init()
       │
       ├──→ populateUnidades() [si RAW_DATA tiene datos]
       │         └──→ populateUnidadLineaSelect()
       │
       ├──→ Configurar vista "desglose" por defecto
       │
       ├──→ populateAreasDesglose()
       │
       ├──→ renderBoard()
       │
       ├──→ Ocultar pantalla de carga
       │
       └──→ autoLoadExcel()
                 │
                 ├──→ fetch("Base_retos_DASHBOARD_PDI.xlsx")
                 │         │
                 │         ├──→ Éxito: XLSX.read → sheet_to_json → RAW_DATA
                 │         │
                 │         └──→ Fallo: fetch("Base retos.xlsx")
                 │                       │
                 │                       ├──→ Éxito: XLSX.read → sheet_to_json → RAW_DATA
                 │                       │
                 │                       └──→ Fallo: Mostrar botón "Cargar Excel"
                 │
                 └──→ renderBoard()
```

### 10.2 Flujo de Renderizado por Vista

```
renderBoard()
       │
       ├──→ getFiltered() [obtiene datos filtrados]
       │
       ├──→ Actualizar contexto (Unidad, Área, Líder, Total, Proyectos)
       │
       ├──→ if activeView === "lineas":
       │         └──→ renderBoardPorLineas(filtered, board, {dedupe: false})
       │                   └──→ buildColumnasParaLineas()
       │                             ├──→ getUniqueRetos() por cada línea regular
       │                             └──→ getUniqueRetos() por cada subgrupo DS
       │
       ├──→ if activeView === "unidad_linea":
       │         ├──→ Si no hay unidad: Mostrar mensaje informativo
       │         └──→ renderBoardPorLineas(filtered, board, {dedupe: true})
       │                   └──→ getRetosDedupedPorUnidad()
       │                             ├──→ getUniqueRetos() por cada línea
       │                             ├──→ dedupeSimilarItems() [cross-línea]
       │                             └──→ return {lineaRetos, dsRetos, totalRetos, totalProyectos}
       │
       └──→ if activeView === "desglose":
                 └──→ renderDesgloseRetos()
                           ├──→ Agrupar por LineaPDIKey → Reto → Actividades
                           ├──→ Ordenar líneas según orden canónico
                           └──→ Generar HTML de tabla con Gantt
```

### 10.3 Flujo de Exportación Excel

```
exportExcel()
       │
       ├──→ Validar: ¿ExcelJS cargado? ¿RAW_DATA tiene datos?
       │
       ├──→ getFiltered() [datos filtrados]
       │
       ├──→ Crear Workbook (ExcelJS)
       │
       ├──→ if activeView === "desglose":
       │         ├──→ Crear hoja "Desglose Retos"
       │         ├──→ Configurar columnas
       │         ├──→ Agrupar datos por línea → reto → actividades
       │         ├──→ Renderizar cada reto y actividad
       │         └──→ writeBuffer → Blob → download
       │
       ├──→ if activeView === "unidad":
       │         ├──→ Crear hoja "Retos por Unidad"
       │         ├──→ getUnidadGroups()
       │         ├──→ Renderizar por grupo de unidad
       │         └──→ writeBuffer → Blob → download
       │
       └──→ if activeView === "lineas" o "unidad_linea":
                 ├──→ Crear hoja "Dashboard PDI"
                 ├──→ buildColumnasParaLineas()
                 ├──→ Renderizar headers de línea
                 ├──→ renderRetoCard() para cada reto
                 └──→ writeBuffer → Blob → download
```

---

## 11. Funciones Auxiliares

### 11.1 Escape HTML (`escHtml`)

```javascript
function escHtml(s) {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
```

### 11.2 Obtener Líderes Únicos (`getUniqueLiders`)

```javascript
function getUniqueLiders(data) {
  const liders = new Set();
  data.forEach(r => {
    if (r.Lider && r.Lider.trim()) liders.add(r.Lider.trim());
  });
  return [...liders];
}
```

### 11.3 Obtener Estadísticas del Dashboard (`getDashboardStats`)

```javascript
function getDashboardStats(data) {
  const allSeen = new Set();
  let totalRetos = 0, totalProyectos = 0;
  
  getLineasConRetos(data).forEach(({ retos }) => {
    retos.forEach(r => {
      const k = (r.Reto || "").trim().toLowerCase();
      if (!allSeen.has(k)) {
        allSeen.add(k);
        totalRetos++;
      }
      if (r.EsProyecto) totalProyectos++;
    });
  });
  
  return {
    totalRetos,
    totalProyectos,
    liders: getUniqueLiders(data)
  };
}
```

---

## 12. Consideraciones Técnicas

### 12.1 Seguridad
- No se almacenan datos en servidor (todo es client-side)
- No se envían datos a servicios externos
- Las únicas conexiones externas son para CDN (fonts, xlsx, iconos)

### 12.2 Rendimiento
- La carga inicial se realiza con `fetch()` y se muestra un spinner
- El renderizado se ejecuta después de cargar los datos
- El PDF usa paginación inteligente para evitar páginas vacías
- La exportación Excel usa `writeBuffer()` en lugar de `writeFile()` para mejor compatibilidad

### 12.3 Compatibilidad
- Navegadores modernos (Chrome, Firefox, Safari, Edge)
- Requiere habilitar ventanas emergentes para exportar PDF
- El parsing de fechas soporta múltiples formatos de Excel

### 12.4 Limitaciones
- Solo procesa la hoja "Retos" del Excel
- El Gantt solo muestra el año 2026
- La deduplicación puede no detectar retos con nombres muy diferentes pero contenido similar
- El PDF tiene un máximo de 2 páginas (se ajusta la escala automáticamente)

---

## 13. Guía de Uso

### 13.1 Cargar Datos
1. Hacer clic en "Cargar Excel"
2. Seleccionar el archivo `Base retos.xlsx`
3. Esperar a que se cargue (aparecerá spinner)
4. El dashboard se actualizará automáticamente

### 13.2 Cambiar de Vista
1. Hacer clic en la pestaña deseada:
   - **Retos por Línea**: Vista tipo Kanban por línea PDI
   - **Retos por Unidad**: Vista por unidad institucional
   - **Desglose Retos**: Vista tabular con cronograma

### 13.3 Filtrar Datos
1. Seleccionar una Unidad en el dropdown correspondiente
2. Opcionalmente, seleccionar un Área
3. Los resultados se actualizan en tiempo real
4. Hacer clic en "Limpiar" para resetear filtros

### 13.4 Exportar
1. **Excel**: Hacer clic en "Exportar Excel" → se descarga automáticamente
2. **PDF**: Hacer clic en "Exportar PDF" → se abre ventana de impresión → seleccionar "Guardar como PDF"

---

*Documento generado el 11 de junio de 2026*
*Dashboard PDI 2026-2030 - Politécnico Grancolombiano*
