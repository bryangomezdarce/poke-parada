# Prueba Técnica ETL & Business Intelligence | Pokémon Gen 1

**Proyecto:** extracción de datos desde una API REST, transformación a Excel y visualización interactiva en Power BI.  
**Autor:** Bryan Gomez Darce  
**Alcance principal:** 151 Pokémon de la primera generación (Kanto, IDs 1–151).  
**Fuente oficial:** [PokéAPI v2](https://pokeapi.co/). No requiere API Key.

> Este repositorio documenta la solución desarrollada para la **Prueba Técnica de Selección: Especialista en Extracción de Datos (ETL) y Visualización en Power BI**. Se distinguen los requisitos del enunciado, las funcionalidades observadas y los puntos que aún deben verificarse en el archivo `.pbix`.

## 1. Objetivo

Construir un flujo de datos de extremo a extremo que permita:

1. **Extraer** información directamente de PokéAPI mediante código Python propio, sin utilizar datasets preprocesados de terceros.
2. **Transformar** JSON anidado en tablas normalizadas, con estadísticas, medidas físicas, tipos, habilidades y vínculos a imágenes.
3. **Exportar** los datos a `Datos_Pokemon_Gen1.xlsx` con encabezados y hojas independientes.
4. **Modelar y analizar** la información en Power BI, con relaciones, medidas DAX y visualizaciones interactivas.

La evaluación también considera creatividad visual, resolución de problemas, atención al detalle y capacidad de investigar la API.

## 2. Tecnologías y estructura

- **Python 3** para extracción y transformación.
- **`requests`** para llamadas HTTP a PokéAPI.
- **`pandas` y `openpyxl`** para tablas y exportación a Excel.
- **Power BI Desktop**, Power Query y DAX para el dashboard.
- **`winsound`** para una notificación al finalizar la ejecución en Windows.

```text
pokemon-gen1/
├── main.py                     # Extracción y preparación de datos
├── Datos_Pokemon_Gen1.xlsx     # Resultado del ETL, 7 hojas
├── Dashboard_Pokemon_Gen1.pbix # Reporte
└── README.md                   # Documentación
```

## 3. Arquitectura ETL

```text
PokéAPI v2
  ├─ generation/1
  ├─ pokemon/{id}
  ├─ pokemon-species/{id}
  ├─ ability/{id}
  └─ evolution-chain/{id}
             │
             ▼
         main.py
  extracción → limpieza → normalización → deduplicación
             │
             ▼
  Datos_Pokemon_Gen1.xlsx
             │
             ▼
  Power Query → Modelo relacional → Dashboard
```

### 3.1 Extracción desde PokéAPI

El script obtiene las especies de Gen 1 desde:

- `https://pokeapi.co/api/v2/generation/1`

A continuación consulta, para cada Pokémon:

- `https://pokeapi.co/api/v2/pokemon/{id}`: nombre, dimensiones, experiencia base, estadísticas, tipos, habilidades e imágenes.
- `https://pokeapi.co/api/v2/pokemon-species/{id}`: género posible y enlace a la cadena evolutiva.
- Las URL de **habilidades** y **cadenas evolutivas** devueltas por la API.

El documento de evaluación también propone el listado paginado `https://pokeapi.co/api/v2/pokemon?limit=151&offset=0`; **la implementación entregada utiliza `generation/1`**, que permite identificar las especies de Kanto.

### 3.2 Limpieza y transformación

| Requisito | Implementación en `main.py` |
|---|---|
| 151 Pokémon | Obtiene las especies de la primera generación; el Excel contiene 151 IDs del catálogo principal. |
| Altura en metros | `altura_m = height / 10`. |
| Peso en kilogramos | `peso_kg = weight / 10`. |
| Estadísticas base | HP, Ataque, Defensa, Ataque Especial, Defensa Especial y Velocidad. |
| Total de estadísticas | `total_stats = sum(stats.values())`. |
| Imagen oficial | Prioriza `official-artwork/front_default`; usa `front_default` como alternativa. |
| Tipos múltiples | Una fila por relación Pokémon-tipo y campo `orden_tipo` (1 o 2). |
| Habilidades | Relación Pokémon-habilidad y catálogo con nombre/descripción en español cuando están disponibles. |
| Evoluciones | Recorrido recursivo de `evolves_to`, con ID de cadena y etapa. |
| Duplicados | Elimina duplicados en habilidades, relaciones y evoluciones. |

**Alcance importante:** el catálogo `Dim_Pokemon` contiene solo Gen 1, pero la tabla de evoluciones conserva integrantes de cadenas que fueron introducidos en generaciones posteriores. En esos casos puede faltar el ID y la imagen al cruzar contra el catálogo principal.

## 4. Diccionario del Excel

Archivo de salida: **`Datos_Pokemon_Gen1.xlsx`**. Las siete hojas contienen los siguientes registros en el Excel proporcionado:

| Hoja | Registros | Granularidad / campos |
|---|---:|---|
| `Dim_Pokemon` | **151** | Un Pokémon por fila: `id`, `nombre`, `altura_m`, `peso_kg`, `exp_base`, `hp`, `ataque`, `defensa`, `ataque_especial`, `defensa_especial`, `velocidad`, `total_stats`, `url_imagen`. |
| `Bridge_Pokemon_Tipos` | **218** | Una fila por Pokémon y tipo: `id_pokemon`, `nombre_tipo`, `orden_tipo`. |
| `Dim_Tipos` | **17** | Un tipo por fila: `nombre_tipo`, `cantidad_pokemon`. |
| `Bridge_Pokemon_Habilidades` | **395** | Una relación Pokémon-habilidad: `id_pokemon`, `id_habilidad`. |
| `Dim_Habilidades` | **114** | Una habilidad: `id_habilidad`, `nombre_habilidad`, `descripcion`. |
| `Dim_Generos` | **277** | Un género posible por Pokémon: `id_pokemon`, `genero`. |
| `Dim_Evoluciones` | **188** | Un integrante de una cadena: `id_cadena`, `nombre`, `etapa_evolutiva`, `id`, `url_imagen`. |

El enunciado exige como mínimo **tres hojas** (`Dim_Pokemon`, `Bridge_Pokemon_Tipos` y `Dim_Tipos`). Las otras cuatro enriquecen el análisis con habilidades, géneros y evoluciones.

**Nota de integridad:** `Dim_Evoluciones` contiene **78 cadenas** y **37 registros con ID e imagen vacíos** porque corresponden a especies fuera del catálogo de los 151 Pokémon. Los campos vacíos deben gestionarse en Power Query o en los visuales.

## 5. Modelo de Power BI

El modelo se construye a partir de las hojas del Excel. Relaciones lógicas recomendadas:

```text
Dim_Pokemon[id] (1) ── (*) Bridge_Pokemon_Tipos[id_pokemon]
Dim_Tipos[nombre_tipo] (1) ── (*) Bridge_Pokemon_Tipos[nombre_tipo]
Dim_Pokemon[id] (1) ── (*) Bridge_Pokemon_Habilidades[id_pokemon]
Dim_Habilidades[id_habilidad] (1) ── (*) Bridge_Pokemon_Habilidades[id_habilidad]
Dim_Pokemon[id] (1) ── (*) Dim_Generos[id_pokemon]
Dim_Pokemon[id] (1) ── (*) Dim_Evoluciones[id]
```

## 6. Dashboard e interactividad

El informe mostrado utiliza un tema oscuro y páginas navegables:

### 01. Home

Pantalla de inicio con el logo de Pokémon y botones de navegación a **Stats**, **Evolution** y **Types**.

![home](./img/01.%20home.png)

### 02. Stats

Explorador de Pokémon con búsqueda/segmentación por nombre, imagen, ID, tipos, estadísticas físicas, indicadores de IMC y promedios de ataque, defensa y HP. Incluye una tabla de habilidades y otra de estadísticas base, además de un botón para borrar segmentaciones.

![stats](./img/02.%20stats.png)

### 03. Evolution

Consulta de **cadenas evolutivas** mediante un segmentador de `id_cadena`. Presenta imagen, nombre, ID y etapa evolutiva, ordenados para facilitar el seguimiento de la progresión. Por ejemplo:

**Bulbasaur → Ivysaur → Venusaur**.

![evolution](./img/03.%20evolution.png)

### 04. Types

Exploración por tipo elemental y género (`female`, `male`, `genderless`), con tabla de Pokémon, ataque y ranking. Incluye opción de limpiar segmentaciones.

![types](./img/04.%20types.png)

### 05. Tooltip Evolution

Página auxiliar de información contextual diseñada para mostrar la cadena evolutiva al pasar el cursor sobre un visual en Stats.

![tooltip](./img/05.%20tooltip.png)

## 07. Entregables

1. `main.py` u otro código fuente de extracción.
2. `Datos_Pokemon_Gen1.xlsx`.
3. `poke.pbix` editable.

## 08. Referencias

- **Documento de requisitos:** `Prueba Tecnica Data - Pokemon 1.docx` (documento de evaluación proporcionado).
- **Código implementado:** `main.py`.
- **Resultado de datos:** `Datos_Pokemon_Gen1.xlsx`.
- **API oficial:** [PokéAPI](https://pokeapi.co/).

---
