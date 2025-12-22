Aquí tienes la versión actualizada de tu **README.md**. He integrado las mejoras del código (manejo de errores de la API), la documentación de las funciones y las instrucciones específicas para generar y usar el ejecutable `.exe` que necesitas.

---

# OposicionesAsturias 🚀

**OposicionesAsturias** es una herramienta en Python diseñada para automatizar la vigilancia de procesos selectivos en el **Boletín Oficial del Estado (BOE)** que afectan al Principado de Asturias.

La aplicación consulta la API de Datos Abiertos del BOE, filtra las convocatorias de la sección de "Oposiciones y concursos" y genera un informe detallado tanto en consola como en un archivo Excel profesional.

---

## ✨ Funcionalidades Principales

* **Consulta Inteligente**: Descarga sumarios oficiales de los últimos  días (configurable).
* **Filtrado Avanzado**: Localiza automáticamente plazas en Ayuntamientos y organismos de Asturias.
* **Extracción de Turnos**: Accede al **XML profundo** de cada disposición para identificar si las plazas son de **Turno Libre** o **Promoción Interna**.
* **Reporte en Consola**: Tabla scaneable con fechas, ayuntamientos y enlaces.
* **Exportación Profesional**: Genera un archivo Excel (`.xlsx`) en el Escritorio con:
* Formato de filas alternas (cebra) para lectura fácil.
* Hipervínculos clicables directos al boletín.
* Ajuste automático de columnas.



---

## 🛠️ Requisitos e Instalación

### Para Desarrolladores (Python)

1. **Clonar el repositorio**:
```bash
git clone https://github.com/tuusuario/OposicionesAsturias.git
cd OposicionesAsturias

```


2. **Instalar dependencias**:
```bash
pip install requests openpyxl

```


3. **Ejecutar**:
```bash
python OposicionesAsturias.py

```



### Para Usuarios (Ejecutable Windows)

Si prefieres no usar Python, puedes generar el ejecutable siguiendo estos pasos:

1. Instala PyInstaller: `pip install pyinstaller`.
2. Ejecuta el comando de compilación:
```bash
pyinstaller --onefile --console --icon="icono.ico" --name="OposicionesAsturias" OposicionesAsturias.py

```


3. Encontrarás el programa en la carpeta `dist/`.

---

## 📊 Estructura del Informe (Excel)

El archivo generado en el escritorio incluye las siguientes columnas:

| Columna | Descripción |
| --- | --- |
| **Fecha** | Día de publicación en el BOE. |
| **Ayuntamiento** | Nombre del ente convocante (extraído mediante Regex). |
| **Título Completo** | Descripción oficial de la plaza o escala. |
| **Nota Turno** | Detalle extraído del XML (Libre/Promoción). |
| **Enlace** | Vínculo directo para abrir la disposición oficial. |

---

## 📂 Estructura del Proyecto

* `OposicionesAsturias.py`: Código fuente documentado.
* `icono.ico`: Icono personalizado para el ejecutable.
* `readme.md`: Documentación del proyecto.
* `dist/`: Carpeta que contendrá el archivo `.exe` tras la compilación.

---

## 📄 Licencia

Este proyecto está bajo la Licencia MIT. Siéntete libre de usarlo, modificarlo y compartirlo.
