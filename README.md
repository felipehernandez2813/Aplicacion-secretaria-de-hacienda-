# Tablero de ejecución presupuestal - Presupuesto Anual de Bogotá, cierre 2025

Herramienta visual interactiva construida con **Python + Streamlit + Plotly** a partir de la base
`Base_Ejecucion_Bogota_2025.xlsx` (Consolidado Histórico de Ejecuciones, Secretaría Distrital de
Hacienda). Cifras en pesos corrientes de 2025.

## Contenido del proyecto

```
tablero_presupuesto/
├── app.py                         # Código completo de la herramienta (comentado en español)
├── requirements.txt               # Librerías necesarias (versiones mínimas)
├── README.md                      # Este archivo: instrucciones de ejecución
├── .streamlit/config.toml         # Tema visual
└── datos/
    └── Base_Ejecucion_Bogota_2025.xlsx   # Base original, sin modificar
```

## Opción 1 - Ver la herramienta en línea

**Enlace operativo:** [PENDIENTE - se completa al publicar en Streamlit Cloud]

Abra el enlace en cualquier navegador. No requiere instalar nada.

## Opción 2 - Ejecutar en su computador

Requisitos: **Python 3.10 a 3.13, 64 bits** (https://www.python.org/downloads/). Con versiones más
nuevas de Python algunas librerías pueden no tener instalador disponible todavía (ver *Solución de problemas*).

1. Descomprima el ZIP y abra una terminal (Windows: "Símbolo del sistema" o PowerShell) en la
   carpeta `tablero_presupuesto`.
2. (Opcional, recomendado) cree un entorno virtual:
   ```bash
   python -m venv .venv
   ```
   Actívelo en Windows con `.venv\Scripts\activate`, o en macOS/Linux con `source .venv/bin/activate`.
3. Instale las librerías:
   ```bash
   pip install -r requirements.txt
   ```
4. Ejecute la herramienta:
   ```bash
   streamlit run app.py
   ```
5. Se abrirá el navegador en `http://localhost:8501`. Para detenerla, presione `Ctrl + C` en la terminal.

## Solución de problemas

| Problema | Solución |
|---|---|
| `python no se reconoce como un comando` | Use `py` en lugar de `python` |
| Falla `pip install` con errores de compilación (*meson*, *metadata-generation-failed*) | Su versión de Python es muy reciente. Instale Python 3.13 (64 bits) y use `py -3.13 -m pip install -r requirements.txt` y `py -3.13 -m streamlit run app.py` |
| `No module named streamlit` | La instalación del paso 3 no terminó bien; repítala |
| El navegador no se abre | Abra manualmente `http://localhost:8501` |

## Cómo usar la herramienta

- **Barra lateral:** filtros por tipo de entidad, sector, tipo de gasto y entidad (aplican a todas
  las pestañas) y selector del indicador para comparar (% giros, % compromisos o giros/compromisos).
- **Panorama general:** cifras clave, recorrido del presupuesto aprobado hasta lo pagado, en qué
  quedó cada peso por tipo de gasto y mapa del presupuesto por sector y entidad (clic para ampliar).
- **Una entidad a fondo:** indicadores de una entidad frente al total de Bogotá, texto de lectura
  automático, detalle por tipo de gasto y comparador de hasta 4 entidades.
- **Semáforo de ejecución:** semáforo con límites ajustables, burbujas de compromisos vs. giros y ranking.
- **Lo que quedó por pagar:** concentración del saldo contratado sin pagar, mapa de calor por sector
  y tipo de gasto, y cambios al presupuesto durante 2025.
- **Datos y metodología:** tabla filtrable y descargable (CSV/Excel), glosario y notas de calidad de datos.

## Metodología resumida

- `% Compromisos = Compromisos ÷ Presupuesto disponible`; `% Giros = Giros ÷ Presupuesto disponible`;
  `Giros / Compromisos`; `Comprometido sin girar = Compromisos − Giros`;
  `Sin comprometer = Disponible − Compromisos`; `Modificación = Disponible − Inicial`.
- Al agrupar, los porcentajes se **recalculan** desde la suma de pesos (nunca se promedian).
- Limpieza aplicada al cargar (el Excel original no se modifica): "Administración Centrral" →
  "Administración Central"; los textos se muestran sin tildes para unificarlos; porcentajes recalculados
  (uno venía como texto "0%"); 10 registros con todos sus valores en cero se excluyen de rankings y gráficos.

## Publicación en Streamlit Community Cloud (enlace operativo)

1. Suba esta carpeta a un repositorio público de GitHub.
2. En https://share.streamlit.io inicie sesión con GitHub → **Create app** → elija el repositorio,
   la rama `main` y el archivo `app.py` → **Deploy**.
