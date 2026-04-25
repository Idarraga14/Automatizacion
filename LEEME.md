# 📋 Sistema de Recibos de Arrendamiento

## ¿Cómo funciona?

Este sistema reemplaza automáticamente los marcadores `{{FECHA_MES}}` y `{{MES_PAGO}}`
en todos los documentos Word de la carpeta `plantillas/`, genera copias actualizadas
en `recibos_mes/` y puede imprimirlas todas de un solo comando.

---

## 📁 Estructura de carpetas

```
sistema_recibos/
│
├── actualizar_recibos.py   ← Script principal
├── LEEME.md                ← Este archivo
│
├── plantillas/             ← Pon aquí tus .docx originales (uno por arrendador)
│   ├── Carlos_Martinez.docx
│   ├── Ana_Ramirez.docx
│   └── Pedro_Hernandez.docx
│
└── recibos_mes/            ← Aquí aparecen los recibos actualizados
    ├── Carlos_Martinez_abril_2025.docx
    └── ...
```

---

## ✏️ Cómo preparar tus plantillas Word

En cada documento `.docx`, escribe los marcadores exactamente así donde quieras
que aparezca la información dinámica:

| Marcador       | Se reemplaza por           | Ejemplo                     |
|----------------|----------------------------|-----------------------------|
| `{{FECHA_MES}}`| Fecha completa de hoy      | `10 de abril de 2025`       |
| `{{MES_PAGO}}` | Mes y año del pago         | `abril de 2025`             |

El resto del documento (nombre, teléfono, firma, inmueble) queda fijo tal como
lo escribiste.

---

## 🚀 Uso (doble clic o terminal)

### Opción A — Solo actualizar (sin imprimir)
```
python actualizar_recibos.py
```

### Opción B — Actualizar e imprimir todo
```
python actualizar_recibos.py --imprimir
```

### Opción C — Forzar un mes específico
```
python actualizar_recibos.py --mes 5          (mayo)
python actualizar_recibos.py --mes 12 --imprimir
```

### Opción D — Solo imprimir los recibos ya actualizados
```
python actualizar_recibos.py --solo-imprimir
```

---

## 🖱️ Acceso con doble clic (Windows)

Crea un archivo `IMPRIMIR_RECIBOS.bat` con este contenido:

```bat
@echo off
python actualizar_recibos.py --imprimir
pause
```

Doble clic → actualiza todos los recibos → los imprime → listo.

---

## 🍎 Acceso con doble clic (macOS/Linux)

Crea un archivo `IMPRIMIR_RECIBOS.sh`:

```bash
#!/bin/bash
python3 actualizar_recibos.py --imprimir
```

Hazlo ejecutable: `chmod +x IMPRIMIR_RECIBOS.sh`

---

## ⚙️ Requisitos

- Python 3.8 o superior
- Librería python-docx: `pip install python-docx`
- Microsoft Word instalado (solo para imprimir en Windows)
- LibreOffice instalado (opcional, para imprimir en Linux/macOS sin Word)

---

## 💡 Tips

- **Agrega nuevos arrendadores** simplemente copiando un .docx a la carpeta `plantillas/`
  con el nombre del arrendador — no hay que tocar el script.
- Los recibos generados incluyen el mes en el nombre del archivo para tener historial.
- Puedes cambiar los marcadores editando las variables `MARCADOR_FECHA` y `MARCADOR_MES`
  al inicio del script.
