# 📊 Generador de Reportes Ejecutivos v2 — Omnifish

Segunda versión del generador de reportes de monitoreo acuícola para **Salmones Camanchaca**, **Mowi Chile** y **Cermaq Chile**.

A diferencia de la v1 (que resumía solo la última pestaña en 2 páginas), la **v2 lee automáticamente todas las pestañas históricas fechadas** de cada libro Excel (2024, 2025, 2026+) y genera un **reporte ejecutivo semanal de 4 páginas** enfocado en continuidad operacional, contexto histórico anual, evolución mensual con gráficos vectoriales SVG (escala realista + desglose estándar/mortalidad) y criterio metodológico resumido.

---

## ⚡ Uso rápido

1. Copia los archivos Excel semanales actualizados dentro de `Datos_Excel/` (el script detecta automáticamente el más reciente de cada empresa).
2. Ejecuta desde PowerShell en esta carpeta:

```powershell
# Actualizar la vista previa HTML interactiva con las 3 empresas
.\generar_reporte.ps1

# Actualizar y generar automáticamente los PDFs de las 3 empresas (vía Edge)
.\generar_reporte.ps1 -GenerarPDF

# Procesar solo una empresa específica
.\generar_reporte.ps1 -Empresa Camanchaca -GenerarPDF
.\generar_reporte.ps1 -Empresa Mowi -GenerarPDF
.\generar_reporte.ps1 -Empresa Cermaq -GenerarPDF
```

3. Abre `reporte_ejecutivo.html` en Edge o Chrome para:
   - Cambiar entre **Camanchaca**, **Mowi** y **Cermaq** desde la barra superior.
   - Activar **✏️ Editar textos** si deseas ajustar algún texto narrativo (*Lectura ejecutiva*, *Consideración operacional*, *Seguimiento recomendado*, *Concentración histórica*) antes de exportar.
   - Exportar con **🖨️ Guardar PDF / Imprimir** (o directamente vía `-GenerarPDF`).

---

## 🧩 Adaptación automática por empresa

- **Sensores (Camanchaca):** Detecta automáticamente la columna `Estado Sensores` y la integra en:
  1. Página 1 — Tarjeta *Sensores informados* (`X/N`, detalle de normales/buenos vs pendientes o con alerta).
  2. Página 2 — Columna dedicada `Sensor` con código de color + observación cuando está pendiente de actualización en dashboard.
  3. Página 2 — Cuadro *Seguimiento recomendado* listando explícitamente los centros pendientes o con alerta.
- **Domos y Mortalidad (Mowi y Cermaq):** Detecta `Estado de los Domos` y `Cámaras de mortalidad sin visual`, mostrando la tarjeta *Estado de domos* y desglosando pérdidas estándar vs mortalidad.
- **Diseño adaptativo por tamaño de flota:**
  - Flotas amplias (Camanchaca, Cermaq): resumen por región en Página 1, tabla consolidada en Página 2 y disponibilidad regional en Página 3.
  - Flotas acotadas (Mowi): resumen por centro en Página 1, tablas separadas de configuración y respaldo + tarjetas de observaciones en Página 2 y desempeño acumulado por centro en Página 3.
