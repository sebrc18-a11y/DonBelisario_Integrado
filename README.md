# Don Belisario · Control de Inventario (integración de los 4 bots)

Une las 4 automatizaciones OpenRPA (Conciliación → Reporte KPI → Caducidad FEFO → Orden de compra) en **un solo flujo**
y le agrega una **interfaz gráfica independiente** para que las tiendas lo usen sin instalar OpenRPA ni Excel.

```
 4 Excels de la tienda ─┐                     ┌─ App de escritorio (.exe)  ← tiendas (sin OpenRPA)
 ventas · receta        ├─►  engine.py  ──────┤
 stock · lotes          │   (reglas de los    └─ Workflow OpenRPA único    ← central / ejecución programada
 config.ini ────────────┘    4 bots)
                                  │
        consumo_consolidado.xlsx · alertas_caducidad.xlsx · orden_compra.xlsx · Logs\*.csv
```

## Qué contiene

| Ruta | Para qué sirve | ¿Lo creas o ya viene? |
|---|---|---|
| `engine.py` | Motor: la lógica de los 4 bots (sin OpenRPA ni Excel instalado) | Viene en el zip |
| `app.py` | Interfaz gráfica (Tkinter) por rol: Gerente y Asistente | Viene en el zip |
| `build.ps1` | Genera `DonBelisarioInventario.exe` para repartir a las tiendas | Viene en el zip |
| `config.ini.example` | Plantilla de correo y reglas | Viene; **tú creas `config.ini`** copiándola |
| `requirements.txt`, `.gitignore` | Dependencias / archivos a no subir | Vienen en el zip |
| `datos_demo\` | Tus 4 Excels de entrada del RAR, para probar | Ya existían en tu RAR; se copiaron aquí |
| `openrpa\Don Belisario Integrado.zip` | Proyecto OpenRPA con **un solo workflow** (1→2→3→4) | Viene en el zip |
| `openrpa\construir_integrada.py` | Regenera ese proyecto desde tus 4 workflows originales | Viene en el zip |
| `tests\` | Pruebas de equivalencia con los bots originales | Vienen en el zip |
| `config.ini` | Correo y clave **reales** | **Lo creas tú** (no se entrega) |

## Inicio rápido (PowerShell)

```powershell
cd "C:\ruta\donde\extrajiste\DonBelisario_Integrado"
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
py app.py --base "D:\Don Belisario"
```

La carpeta de datos debe tener `ventas.xlsx`, `receta.xlsx`, `stock.xlsx` y `lotes.xlsx` (mismas columnas que los bots
originales). Si falta alguno, el botón **Crear plantillas** genera los vacíos sin pisar los que ya existen.
Para probar rápido apunta a `datos_demo` y pon la fecha de corte `20/11/2026` (los lotes demo están armados para ese día).

**Correo:** copia `config.ini.example` como `config.ini` en esa carpeta (o usa la pestaña ⚙ Configuración) y completa la
*clave de aplicación* de Google. Mientras no marques «Enviar correos reales» la app trabaja en **modo sombra**: genera
todo y no manda nada.

## Generar el .exe para las tiendas

```powershell
.\build.ps1
```

Crea `dist\DonBelisarioTienda.zip` (exe + `config.ini.example` + datos demo). La tienda lo descomprime, deja sus 4 Excels
en una carpeta y abre el `.exe`: **no necesita Python, OpenRPA ni Excel**. (El exe no está firmado: Windows SmartScreen
puede pedir «Más información → Ejecutar de todos modos».)

## Uso por rol

- **Asistente de tienda (T2):** ve *Quiebres de stock* y *Caducidad FEFO* de su local y pulsa «Actualizar mi local» (Bots 1 y 3, sin correos).
- **Gerente de tienda (T1):** además ve *Resumen* (KPIs y gráficos), **aprueba o rechaza la orden de compra** y configura el correo.
- El filtro **Local** limita todas las vistas a una tienda. El selector de rol es una comodidad de vista, no un control de seguridad.

## Lógica original conservada (y cómo se verifica)

| Bot | Regla que se mantiene | Verificación |
|---|---|---|
| 1 Conciliación | Descarta ventas con Local/Producto vacío o Cantidad ≤ 0; consumo = Σ venta × receta; `Diferencia = Stock − Consumo`; `< 0` ⇒ «ALERTA - posible quiebre»; insumo fuera de stock ⇒ «ALERTA - Insumo no registrado»; productos sin receta = excepción sin detener | Misma salida celda por celda que `consumo_consolidado.xlsx` original |
| 2 Reporte KPI | % riesgo = alertas / evaluados; déficit = Σ Diferencia de alertas; insumo más crítico; desglose por local; 3 reintentos SMTP/TLS 1.2 | KPIs idénticos al Dashboard original (40 · 16 · 24 · −258.90) |
| 3 FEFO | VENCIDO (<0), 24h (≤1), 48h (≤2), 72h (≤3); orden por días; sin lotes críticos no hay correo | Misma salida que `alertas_caducidad.xlsx` original |
| 4 Compra | `Objetivo = Consumo × 1.15`; pide solo lo faltante; ALTA si déficit ≥ 50 % del objetivo; orden por costo; **aprobación humana** | Misma salida que `orden_compra.xlsx` original (17 ítems, S/ 4,242.93) |

## Mejoras (todas opcionales o sin cambiar los resultados)

- **Un solo flujo 1→2→3→4**; cada bot sigue siendo independiente: si uno falla, registra el error y los demás continúan.
- **Modo sombra** (ruta piloto del PPT): genera todos los archivos y no envía correos.
- **Aprobación dentro de la app** con registro de cada decisión (`Logs\decisiones_compra.csv`) y exportación de la orden aprobada ordenada por proveedor.
- **Consumo del Bot 1 para compras** (`FUENTE_CONSUMO=bot1`): el Bot 4 deja de depender de una columna estática. Por defecto sigue la lógica original (`columna`).
- **Correo único consolidado** (`MODO_CORREO=unico`) en lugar de 3 correos. Por defecto, 3 correos como el original.
- **Fecha de corte FEFO configurable** (para demos y simulaciones); el Bot 3 ya no se detiene por una fecha inválida: omite la fila y la informa.
- **Semáforo real** en caducidad (rojo / naranja / amarillo / verde) y dashboard listo para imprimir en una hoja.
- Bot 2 informa además el **insumo con mayor déficit acumulado** (definición del PDF) junto al déficit puntual (comportamiento del RAR).
- Bot 4 y Bot 3 ahora **registran también los casos sin alertas / sin déficit** en su log y no generan un Excel vacío.
- **Log unificado** `Logs\auditoria_integrada.csv` (una línea por corrida) además de los 4 logs originales con las mismas columnas.

## Workflow OpenRPA único

`openrpa\Don Belisario Integrado.zip` tiene el mismo formato que tu `Don Belisario Automatizacion.zip` (carpeta con un `.json` y un `.rpaproj`) e incluye
un solo workflow, **Flujo Integrado**, con las 4 secuencias en orden. Se conserva el código C# de los bots; solo cambió:

1. Bot 1 escribía su log de éxito en `D:\DonBelisario\Logs` (sin espacio) y el de error en `D:\Don Belisario\Logs`. Ahora todo va a `D:\Don Belisario`.
2. Los bots 2, 3 y 4 tenían el correo y la clave de aplicación **escritos dentro del workflow**. Ahora los leen de `D:\Don Belisario\config.ini`.

Requiere lo mismo que antes: Excel instalado en esa PC y los archivos en `D:\Don Belisario\`. Para regenerarlo desde tu RAR:

```powershell
pip install lxml
py openrpa\construir_integrada.py "<carpeta 'Don Belisario Automatizacion' descomprimida>" openrpa
```

## Pruebas

```powershell
py -m unittest discover -s tests -v      # 17 pruebas (4 de correo se omiten si no instalas aiosmtpd y cryptography)
```

## Lo que NO se pudo probar aquí

- El `.exe` de PyInstaller (hay que generarlo en Windows con `build.ps1`) y la interfaz en Windows real (se probó en una pantalla virtual).
- La ejecución del workflow dentro de OpenRPA (se verificó estructura XAML, sintaxis C# de los 20 bloques y que no queden credenciales escritas).
- El envío real por Gmail (se probó contra un servidor SMTP de prueba con TLS y login).
