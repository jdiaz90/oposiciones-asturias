# OposicionesAsturias

Herramienta en Python que vigila el **BOE** (API de Datos Abiertos) y lista las convocatorias de la sección "B. Oposiciones y concursos" que afectan a Asturias, indicando si son de turno libre o promoción interna.

## Uso

Requiere Python 3.10+.

```bash
pip install requests openpyxl
python OposicionesAsturias.py                   # últimos 15 días, pregunta si exportar
python OposicionesAsturias.py -d 30 -f xlsx     # 30 días, exporta a Excel
python OposicionesAsturias.py -f csv json -o ./informes
```

| Opción | Descripción |
| --- | --- |
| `-d`, `--dias` | Días hacia atrás a consultar (por defecto 15) |
| `-f`, `--formato` | `xlsx`, `csv` y/o `json`; exporta sin preguntar |
| `-o`, `--salida` | Carpeta de salida (por defecto el Escritorio) |
| `-v`, `--verbose` | Muestra el detalle del proceso |

## Qué incluye el informe

| Columna | Descripción |
| --- | --- |
| Fecha | Día de publicación en el BOE |
| Ayuntamiento | Ente convocante (extraído del título) |
| Título completo | Descripción oficial de la convocatoria |
| Nota turno | Turno libre / promoción interna (del XML de la disposición) |
| Enlace | Enlace directo al BOE |

El Excel se genera como tabla nativa (filtros, filas cebra, cabecera fija e hipervínculos).

## Ejecutable de Windows

```bash
pip install pyinstaller
pyinstaller --onefile --console --name OposicionesAsturias OposicionesAsturias.py
```

El `.exe` queda en `dist/`. Añade `--icon icono.ico` si tienes un icono.

## Próximas mejoras

- [ ] Integración con el BOPA
- [ ] Notificaciones por Telegram o email
- [ ] Filtro por grupo (A1, A2, C1...)

## Licencia

MIT
