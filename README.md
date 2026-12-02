<div align="center">

<img src="assets/logo_tecnm_virtual.png" alt="TecNM" width="120" />
&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
<img src="assets/logo_maestria_ia.png" alt="Maestría en IA" width="110" />

# ☕ Cafetería Universitaria
### Proyecto Integrador — Aprendizaje Automático

**Maestría en Inteligencia Artificial · TecNM · Instituto Tecnológico de Tijuana**

[![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?style=for-the-badge&logo=streamlit&logoColor=white)](https://cafeteria-ml-aprendizaje-auto.streamlit.app)
[![Python](https://img.shields.io/badge/Python-3.12+-3776AB?style=for-the-badge&logo=python&logoColor=white)](https://www.python.org/)
[![scikit-learn](https://img.shields.io/badge/scikit--learn-F7931E?style=for-the-badge&logo=scikit-learn&logoColor=white)](https://scikit-learn.org/)
[![Supabase](https://img.shields.io/badge/Supabase-3ECF8E?style=for-the-badge&logo=supabase&logoColor=white)](https://supabase.com/)
[![Gemini](https://img.shields.io/badge/Gemini_2.5_Flash-8E75B2?style=for-the-badge&logo=google&logoColor=white)](https://ai.google.dev/)

[🚀 **App en vivo**](https://cafeteria-ml-aprendizaje-auto.streamlit.app) · [📄 Reporte PDF](#-reporte-pdf-tipo-tesis) · [📊 Cobertura rúbrica](#-cobertura-de-la-rúbrica)

</div>

---

## 📖 Tabla de contenidos

- [Descripción del proyecto](#-descripción-del-proyecto)
- [Características principales](#-características-principales)
- [Arquitectura](#-arquitectura)
- [Estructura del repositorio](#-estructura-del-repositorio)
- [Dataset](#-dataset)
- [Modelos implementados](#-modelos-implementados)
- [Reporte PDF tipo tesis](#-reporte-pdf-tipo-tesis)
- [Presentación PowerPoint](#-presentación-powerpoint)
- [Cobertura de la rúbrica](#-cobertura-de-la-rúbrica)
- [Instalación y ejecución local](#-instalación-y-ejecución-local)
- [Configuración de secrets](#-configuración-de-secrets)
- [Tecnologías utilizadas](#-tecnologías-utilizadas)
- [Autores](#-autores)
- [Referencias](#-referencias)

---

## 🎯 Descripción del proyecto

Sistema web desarrollado en **Python + Streamlit** que aplica técnicas de **Aprendizaje Automático** sobre datos de clientes de una cafetería universitaria durante el horario matutino (7:00 AM – 11:00 AM).

El proyecto cubre las **4 unidades del temario** de la asignatura y genera un **reporte PDF tipo tesis** de 15 capítulos con análisis asistido por IA (Gemini 2.5 Flash), portada institucional, índices automáticos de contenido/figuras/tablas, y detección de overfitting con métricas train vs test.

**Objetivo general:** predecir el consumo, clasificar la satisfacción, segmentar clientes y optimizar la asignación de personal para apoyar la toma de decisiones operativas basadas en datos.

---

## ✨ Características principales

| Módulo | Descripción |
|---|---|
| 🧠 **U1 — Fundamentos** | Definición de Mitchell (Tarea/Experiencia/Desempeño), clasificación de variables, línea de tiempo histórica |
| 📈 **U2 — Supervisado** | Regresión (Lineal + Árbol) y Clasificación (Logística, KNN, SVM, Árbol) con métricas MSE, R², F1, AUC-ROC |
| 🔍 **U3 — No supervisado** | Distancias (Euclidiana + Jaccard), Clustering (K-Means, Jerárquico, DBSCAN), PCA, Silhouette |
| 🤖 **U4 — Refuerzo** | Q-Learning tabular con Ecuación de Bellman para optimizar asignación de baristas |
| 📊 **KPIs en vivo** | Consumo promedio, satisfacción, % hora pico, outliers — directo en el sidebar |
| 📄 **Reporte PDF** | 15 capítulos + portada institucional + índices automáticos + análisis IA doble capa (técnico + simple) + decisiones operativas |
| 📊 **Presentación PPTX** | 12 diapositivas 16:9 con la paleta de cafetería (Espresso/Latte/Matcha/Cream) generadas con `python-pptx` desde el sidebar |
| 🧪 **Datos sintéticos** | Generador con distribución realista para pruebas |
| ☁️ **Cloud** | Desplegado en Streamlit Community Cloud + Supabase (PostgreSQL) |

---

## 🏗️ Arquitectura

┌─────────────────────┐ ┌─────────────────────┐
│ Streamlit Cloud │────────▶│ Supabase (DB) │
│ (Frontend Web) │ │ PostgreSQL nube │
└─────────────────────┘ └─────────────────────┘
│
│ genera
▼
┌─────────────────────┐ ┌─────────────────────┐
│ Reporte PDF │◀────────│ Gemini 2.5 Flash │
│ tipo tesis │ │ (27 análisis IA) │
└─────────────────────┘ └─────────────────────┘


- **Frontend + lógica:** Streamlit (Python 3.12)
- **Base de datos:** Supabase (PostgreSQL en la nube, plan gratuito)
- **IA generativa:** Google Gemini 2.5 Flash (vía `google-genai`)
- **PDF:** `fpdf2` con soporte Unicode (DejaVu Sans)
- **ML:** scikit-learn, pandas, numpy, scipy, seaborn, matplotlib
- **Deploy:** Streamlit Community Cloud (conectado a GitHub)

---

## 📁 Estructura del repositorio

cafeteria-ml/
├── .streamlit/
│ └── secrets.toml.example # Plantilla de credenciales
├── assets/
│ ├── logo_tecnm_virtual.png # Logo TecNM
│ └── logo_maestria_ia.png # Logo Maestría IA
├── app.py # UI Streamlit (6 pestañas + KPIs)
├── data_manager.py # Conexión Supabase, CRUD, sintéticos
├── mod_u1_fundamentos.py # U1: Teoría + clasificación variables
├── mod_supervisado.py # U2: Regresión + Clasificación
├── mod_no_supervisado.py # U3: Distancias + Clustering
├── mod_refuerzo.py # U4: Q-Learning
├── mod_ia_analista.py # Analista IA (Gemini + caché)
├── mod_reporte.py # Reporte PDF tipo tesis
├── mod_presentacion.py # Presentación PPTX (12 diapositivas)
├── stats_utils.py # Estadísticas + outliers IQR
├── viz_utils.py # Gráficas del temario
├── PROYECTO_CONTEXTO.md # Contexto para Cline/IA
├── requirements.txt # Dependencias
└── README.md # Este archivo


---

## 📊 Dataset

**9 variables** capturadas por la app en Supabase:

| Variable | Tipo | Clasificación | Uso en ML |
|---|---|---|---|
| `ID_Cliente` | Entero | Numérica discreta | Identificador (no se usa) |
| `Hora_Llegada` | Float | Numérica continua | Feature |
| `Tiempo_Espera_Min` | Float | Numérica continua | Feature |
| `Tiempo_Servicio_Min` | Float | Numérica continua | Feature |
| `Tipo_Cliente` | Texto | Categórica nominal | Feature (encoding) |
| `Metodo_Pago` | Texto | Categórica nominal | Feature (encoding) |
| `Consumo_Total_MXN` | Float | Numérica continua | **Target (Regresión)** |
| `Satisfaccion_1_al_5` | Entero | Categórica ordinal | **Target (Clasificación)** |
| `Es_Hora_Pico` | Texto | Categórica binaria | Feature / Target |

**Fuente:** propia (captura manual + generador sintético + Supabase). No se usa Kaggle porque el problema es específico del contexto operativo de la cafetería del TecNM.

---

## 🤖 Modelos implementados

### Regresión (predice `Consumo_Total_MXN`)
- **Regresión Lineal** — MSE, R²
- **Árbol de Regresión** (`max_depth=5`) — MSE, R²
- **División:** 70% train / 30% test, `random_state=42`

### Clasificación (predice `Satisfacción Alta (4-5) vs Baja (1-3)`)
- **Regresión Logística** (`max_iter=1000`)
- **KNN** (`n_neighbors=5`)
- **SVM** (`CalibratedClassifierCV(SVC(), cv=3)`)
- **Árbol de Clasificación** (`max_depth=5`)
- **Métricas:** Accuracy, Precision, Recall, F1, AUC-ROC

### Clustering (segmentación de clientes)
- **K-Means** (`n_clusters=3`, `n_init=10`) — Silhouette + método del codo
- **Jerárquico Aglomerativo** (`linkage='ward'`) — Dendrograma
- **DBSCAN** (`eps` y `min_samples` ajustables) — Densidad
- **PCA** a 2D solo para visualización

### Refuerzo (optimización de personal)
- **Q-Learning tabular** con Ecuación de Bellman
- Estados: 3 niveles de afluencia (Baja, Media, Alta)
- Acciones: 3 niveles de staffing (1, 2, 3 baristas)
- Hiperparámetros: α=0.1, γ=0.9, ε=0.1, 500 episodios

---

## 📄 Reporte PDF tipo tesis

El botón **"📄 Reporte tesis"** del sidebar genera un documento profesional de **~510 KB y 26 páginas** con:

**Front matter (sin numerar):**
- Portada con logos institucionales
- Índice de contenido (16 entradas)
- Índice de figuras (9 entradas)
- Índice de tablas (7 entradas)
- Resumen ejecutivo con KPIs

**15 capítulos (cobertura completa de la rúbrica):**

1. Definición del Problema
2. Planteamiento de Objetivos
3. Marco Conceptual
4. Adquisición y Análisis de Datos
5. Preprocesamiento de Datos
6. División de Datos
7. Selección de Modelos
8. Entrenamiento y Evaluación Supervisada
9. Entrenamiento y Evaluación No Supervisada
10. Entrenamiento y Evaluación por Refuerzo
11. Validación y Análisis (incluye detección de overfitting)
12. Implementación Funcional
13. Entregables
14. Glosario
15. Referencias (APA)

**Cada capítulo incluye:**
- **Análisis IA doble capa:** técnico + "en palabras simples"
- **Preguntas guía** para profundizar
- **Decisiones operativas sugeridas** por IA
- **Ficha técnica** con hiperparámetros, loss y optimizador
- **Semáforo de confiabilidad** (VERDE/AMARILLO/ROJO) en métricas

**Tecnología:**
- `fpdf2` 2.9 con DejaVu Sans para Unicode (R², α, γ, →)
- Doble pasada: mide páginas → construye índices con números reales
- 27 tareas Gemini en paralelo (`ThreadPoolExecutor`, `max_workers=4`)
- Caché en memoria (TTL 1h) para evitar regeneración
- Fallbacks estáticos si Gemini falla

---

## 📊 Presentación PowerPoint

El botón **"📊 Generar Presentación PowerPoint"** del sidebar arma un `.pptx` 16:9 de **12 diapositivas** (~600 KB) con la misma identidad visual del reporte (Espresso `#3E2723`, Latte `#D4A373`, Matcha `#4CAF50`, Cream `#FDFBF7`).

| # | Diapositiva | Contenido |
|---|---|---|
| 1 | Portada | Título, subtítulo, tres hitos y logos institucionales |
| 2 | Agenda | Seis estaciones del recorrido (dataset y U1-U4) |
| 3 | El problema | Cuatro tarjetas KPI + costo de la fila + respuesta del proyecto |
| 4 | Dataset | Las 9 variables con tipo, rol y detalle |
| 5 | EDA | Histograma de consumo por tipo de cliente + hallazgos |
| 6 | U1 Fundamentos | Mitchell, pipeline de 6 etapas y semáforo de muestra |
| 7 | U2 Regresión | Real vs. predicho + MSE/R² en train y test |
| 8 | U2 Clasificación | Tabla comparativa de 4 modelos con Δ F1 |
| 9 | U2 Validación | Matriz de confusión + curva ROC + brecha F1 |
| 10 | U3 No supervisado | Codo de inercia, PCA y Silhouette |
| 11 | U4 Refuerzo | Curva de aprendizaje, matriz Q y política óptima |
| 12 | Cierre | Conclusiones por unidad y logro del proyecto |

**Cómo se genera**

1. Reutiliza `mod_reporte._construir_contexto(df)`: no reentrena nada dos veces y las figuras son **idénticas** a las del PDF.
2. Guarda los bytes en `st.session_state["pptx_presentacion"]` y habilita el botón de descarga.
3. "🔄 Recargar datos" descarta la presentación en caché.

```python
import mod_presentacion as mp
datos = mp.generate_presentation(df)   # bytes listos para st.download_button
```

**Requisito:** `python-pptx>=1.0,<2.0` (ya incluido en `requirements.txt`). Si falta, la app muestra la instrucción de instalación en lugar de romperse.

---

## 📋 Cobertura de la rúbrica

| # | Punto de la rúbrica | Dónde se cubre |
|---|---|---|
| 1 | Definición del problema | Cap. 1 + app |
| 2 | Planteamiento de objetivos | Cap. 2 |
| 3 | Marco conceptual | Cap. 3 |
| 4 | Adquisición y análisis de datos | Cap. 4 + app |
| 5 | Preprocesamiento de datos | Cap. 5 + app (⚙️ Pipeline de Preprocesamiento) |
| 6 | División de datos | Cap. 6 + app (📊 70/30 con conteos reales) |
| 7 | Selección del modelo | Cap. 7 + app (🎯 ¿Por qué estos modelos?) |
| 8 | Entrenamiento del modelo | Cap. 8, 9, 10 |
| 9 | Evaluación del modelo | Cap. 8, 9, 10 |
| 10 | Validación y análisis | Cap. 11 |
| 11 | Implementación funcional | Cap. 12 + app |
| 12 | Entregables | Cap. 13 + repo + video |

**Cobertura:** **12/12** ✅

---

## 🚀 Instalación y ejecución local

### Requisitos previos
- Python 3.12+
- Cuenta en [Supabase](https://supabase.com/) (gratuita)
- API Key de [Google AI Studio](https://aistudio.google.com/) (opcional, para IA real)

### Pasos

```bash
# 1. Clonar
git clone https://github.com/GGRAFSS/cafeteria-ml.git
cd cafeteria-ml

# 2. Crear entorno virtual
python -m venv .venv
.venv\Scripts\Activate.ps1     # Windows
# source .venv/bin/activate    # macOS/Linux

# 3. Instalar dependencias
pip install -r requirements.txt

# 4. Configurar secrets
mkdir .streamlit
cp .streamlit/secrets.toml.example .streamlit/secrets.toml
# Editar secrets.toml con tus credenciales

# 5. Ejecutar
streamlit run app.py
```

🛠️ Tecnologías utilizadas
Categoría	Tecnología
Frontend / Backend	Streamlit 1.30+
Lenguaje	Python 3.12
ML	scikit-learn 1.3, pandas 2.0, numpy 1.26, scipy 1.11
Visualización	matplotlib 3.7, seaborn 0.13
PDF	fpdf2 2.7+, DejaVu Sans (Unicode)
Presentación	python-pptx 1.0 (PPTX 16:9)
IA generativa	Google Gemini 2.5 Flash (google-genai)
Base de datos	Supabase (PostgreSQL)
Deploy	Streamlit Community Cloud
👥 Autores
Nombre	Rol
Rodríguez Avilez Selene	Desarrollo, análisis, documentación
Raygoza Flores Gabriel	Desarrollo, análisis, documentación
Dra. Claudia Ibeth González Berrelleza	Docente asesora
Institución: Instituto Tecnológico de Tijuana — TecNM
Posgrado: Maestría en Inteligencia Artificial
Materia: Aprendizaje Automático
Periodo: Agosto — Diciembre 2026

📚 Referencias
Mitchell, T. (1997). Machine Learning. McGraw-Hill.

Goodfellow, I., Bengio, Y., & Courville, A. (2016). Deep Learning. MIT Press.

Sutton, R. S., & Barto, A. G. (2018). Reinforcement Learning: An Introduction. MIT Press.

Géron, A. (2019). Hands-On Machine Learning with Scikit-Learn, Keras, and TensorFlow. O'Reilly.

Pedregosa, F. et al. (2011). Scikit-learn: Machine Learning in Python. JMLR 12.