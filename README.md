# 🏊 Récords Nacionales – Natación Argentina

Generador de base de datos de récords nacionales de natación Argentina, construido para la **Confederación Argentina de Deportes Acuáticos (CADA)**.

Subís los archivos `.pdf` exportados desde **HY-TEK TEAM MANAGER 8.0**, y la aplicación genera automáticamente un Excel profesional con todos los récords unificados, ordenados y formateados.

---

## Demo

Deploy en Vercel → `https://<tu-proyecto>.vercel.app`

---

## Funcionalidades

- ✅ Procesamiento en memoria — sin archivos temporales en disco
- ✅ Soporta múltiples archivos simultáneos (drag & drop)
- ✅ Categorías: Absolutos · Juniors · Juveniles · Cadetes · Menores · Masters
- ✅ Piletas: Larga (LC 50m) · Corta (SC 25m)
- ✅ Tiempos estandarizados en `MM:SS.cc`
- ✅ Fechas estandarizadas en `DD/MM/YYYY`
- ✅ Nombres en formato `APELLIDO Nombre`
- ✅ Ordenamiento por categoría, estilo y distancia
- ✅ Hoja separada para Masters (fuera del circuito oficial)
- ✅ Filtros automáticos y colores diferenciados por grupo de columnas

---

## Estructura del repositorio

```
natacion-records/
├── api/
│   └── index.py          # Entry point Flask (Vercel serverless)
├── lib/
│   └── records_engine.py # Motor de parseo y generación Excel
├── requirements.txt       # Dependencias Python
├── vercel.json            # Configuración de deploy
└── README.md
```

---

## Deploy en Vercel

### 1. Clonar el repositorio

```bash
git clone https://github.com/<tu-usuario>/natacion-records.git
cd natacion-records
```

### 2. Instalar Vercel CLI (opcional, para preview local)

```bash
npm i -g vercel
vercel dev
```

### 3. Deploy

```bash
vercel --prod
```

O conectar el repositorio directamente desde [vercel.com](https://vercel.com) → **Import Git Repository**.

> **Nota:** Vercel detecta automáticamente el runtime Python desde `requirements.txt` y `vercel.json`. No se necesita configuración adicional.

---

## Uso de la aplicación

1. Abrí la URL del deploy.
2. Arrastrá (o seleccioná) los archivos `.pdf` descargados desde HY-TEK.
3. Hacé clic en **Generar Excel**.
4. El archivo `records_nacionales_natacion_argentina.xlsx` se descarga automáticamente.

---

## Formato de los archivos de entrada

Los archivos `.pdf` de la CADA exportados por HY-TEK son internamente archivos **ZIP** que contienen:

```
N.jpeg        ← imagen de la página
N.txt         ← texto extraído (este es el que se procesa)
manifest.json ← metadatos del documento
```

El nombre del archivo determina la categoría y el tipo de pileta:

| Fragmento en el nombre | Categoría    |
|------------------------|--------------|
| `absolutos`, `mayores` | Absolutos    |
| `juniors`              | Juniors      |
| `juveniles`            | Juveniles    |
| `cadetes`              | Cadetes      |
| `menores`              | Menores      |
| `masters`              | Masters      |
| `corta`                | Pileta Corta (SC 25m) |
| *(sin `corta`)*        | Pileta Larga (LC 50m) |

---

## Desarrollo local

```bash
pip install -r requirements.txt
python api/index.py
# → http://localhost:5000
```

---

## Dependencias

| Paquete    | Versión | Uso                        |
|------------|---------|----------------------------|
| `flask`    | 3.1.0   | Servidor web               |
| `openpyxl` | 3.1.5   | Generación de archivos Excel |

---

## Fuente de los datos

**Confederación Argentina de Deportes Acuáticos (CADA)**  
Sistema: HY-TEK TEAM MANAGER 8.0
