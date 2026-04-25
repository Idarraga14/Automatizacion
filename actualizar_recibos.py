#!/usr/bin/env python3
"""
SISTEMA DE RECIBOS DE ARRENDAMIENTO
====================================
Actualiza automáticamente la fecha/mes en todos los recibos .docx
y los imprime de un solo click.

Uso:
    python actualizar_recibos.py              → Actualiza con mes actual
    python actualizar_recibos.py --mes 5      → Fuerza mes específico (mayo)
    python actualizar_recibos.py --imprimir   → Actualiza e imprime todos
    python actualizar_recibos.py --solo-imprimir → Solo imprime sin actualizar
"""

import os
import sys
import glob
import shutil
import argparse
import platform
import subprocess
from datetime import datetime
from docx import Document
from copy import deepcopy

# ──────────────────────────────────────────────
# CONFIGURACIÓN — ajusta estas rutas
# ──────────────────────────────────────────────
CARPETA_PLANTILLAS = "plantillas"   # Carpeta con los .docx originales
CARPETA_SALIDA     = "recibos_mes"  # Carpeta donde se guardan los actualizados

MESES_ES = {
    1: "enero", 2: "febrero", 3: "marzo", 4: "abril",
    5: "mayo", 6: "junio", 7: "julio", 8: "agosto",
    9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre"
}

# Marcadores en el documento Word que serán reemplazados
MARCADOR_FECHA   = "{{FECHA_MES}}"   # Ejemplo: "10 de abril de 2025"
MARCADOR_MES     = "{{MES_PAGO}}"    # Ejemplo: "abril de 2025"

# ──────────────────────────────────────────────

def obtener_fechas(mes_override=None):
    """Retorna fecha completa y mes/año según configuración."""
    hoy = datetime.now()
    mes  = mes_override if mes_override else hoy.month
    anio = hoy.year

    nombre_mes  = MESES_ES[mes]
    fecha_larga = f"{hoy.day} de {nombre_mes} de {anio}"
    mes_anio    = f"{nombre_mes} de {anio}"
    return fecha_larga, mes_anio, nombre_mes, anio


def reemplazar_en_parrafo(parrafo, reemplazos: dict):
    """
    Reemplaza marcadores dentro de un párrafo preservando el formato (bold, tamaño, etc.).
    Trabaja a nivel de texto completo del párrafo para no romper runs.
    """
    texto_completo = "".join(run.text for run in parrafo.runs)
    necesita_cambio = any(m in texto_completo for m in reemplazos)

    if not necesita_cambio:
        return False

    texto_nuevo = texto_completo
    for marcador, valor in reemplazos.items():
        texto_nuevo = texto_nuevo.replace(marcador, valor)

    # Limpiar todos los runs excepto el primero y poner el texto ahí
    if parrafo.runs:
        parrafo.runs[0].text = texto_nuevo
        for run in parrafo.runs[1:]:
            run.text = ""
    return True


def actualizar_documento(ruta_entrada: str, ruta_salida: str, reemplazos: dict):
    """Abre un .docx, reemplaza los marcadores y guarda en ruta_salida."""
    doc = Document(ruta_entrada)
    cambios = 0

    # Párrafos del cuerpo
    for parrafo in doc.paragraphs:
        if reemplazar_en_parrafo(parrafo, reemplazos):
            cambios += 1

    # Párrafos dentro de tablas (si el recibo usa tabla)
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                for parrafo in celda.paragraphs:
                    if reemplazar_en_parrafo(parrafo, reemplazos):
                        cambios += 1

    # Encabezados y pies de página
    for seccion in doc.sections:
        for header_footer in [seccion.header, seccion.footer]:
            for parrafo in header_footer.paragraphs:
                if reemplazar_en_parrafo(parrafo, reemplazos):
                    cambios += 1

    doc.save(ruta_salida)
    return cambios


def imprimir_documento(ruta_docx: str):
    """Envía el documento a la impresora predeterminada del sistema."""
    sistema = platform.system()
    try:
        if sistema == "Windows":
            # En Windows usamos el comando de impresión de Word/Shell
            os.startfile(ruta_docx, "print")
        elif sistema == "Darwin":  # macOS
            subprocess.run(["lpr", ruta_docx], check=True)
        else:  # Linux
            subprocess.run(["lpr", ruta_docx], check=True)
        return True
    except Exception as e:
        print(f"  ⚠️  Error al imprimir {os.path.basename(ruta_docx)}: {e}")
        return False


def main():
    parser = argparse.ArgumentParser(
        description="Sistema de actualización e impresión de recibos de arrendamiento"
    )
    parser.add_argument("--mes", type=int, choices=range(1, 13),
                        help="Número de mes a usar (1-12). Por defecto: mes actual.")
    parser.add_argument("--imprimir", action="store_true",
                        help="Actualiza los recibos Y los imprime.")
    parser.add_argument("--solo-imprimir", action="store_true",
                        help="Imprime los recibos ya actualizados sin modificarlos.")
    parser.add_argument("--carpeta", type=str, default=None,
                        help="Carpeta personalizada de plantillas.")
    args = parser.parse_args()

    # Rutas
    base_dir       = os.path.dirname(os.path.abspath(__file__))
    carpeta_origen = os.path.join(base_dir, args.carpeta or CARPETA_PLANTILLAS)
    carpeta_salida = os.path.join(base_dir, CARPETA_SALIDA)

    if not os.path.isdir(carpeta_origen):
        print(f"❌ No se encontró la carpeta de plantillas: {carpeta_origen}")
        print(f"   Crea la carpeta '{CARPETA_PLANTILLAS}' y coloca ahí los .docx")
        sys.exit(1)

    os.makedirs(carpeta_salida, exist_ok=True)

    # Fechas
    fecha_larga, mes_anio, nombre_mes, anio = obtener_fechas(args.mes)
    reemplazos = {
        MARCADOR_FECHA: fecha_larga,
        MARCADOR_MES:   mes_anio,
    }

    print("=" * 55)
    print("  SISTEMA DE RECIBOS DE ARRENDAMIENTO")
    print("=" * 55)
    print(f"  📅 Mes de pago : {mes_anio.upper()}")
    print(f"  📁 Plantillas  : {carpeta_origen}")
    print(f"  📂 Salida      : {carpeta_salida}")
    print("=" * 55)

    archivos = sorted(glob.glob(os.path.join(carpeta_origen, "*.docx")))

    if not archivos:
        print(f"\n⚠️  No hay archivos .docx en: {carpeta_origen}")
        sys.exit(1)

    print(f"\n📄 {len(archivos)} recibo(s) encontrado(s)\n")

    recibos_procesados = []

    # ── ACTUALIZAR ──────────────────────────────
    if not args.solo_imprimir:
        print("🔄 Actualizando recibos...")
        for ruta in archivos:
            nombre = os.path.basename(ruta)
            # Agrega el mes al nombre del archivo de salida
            nombre_salida = nombre.replace(".docx", f"_{nombre_mes}_{anio}.docx")
            ruta_salida   = os.path.join(carpeta_salida, nombre_salida)

            try:
                cambios = actualizar_documento(ruta, ruta_salida, reemplazos)
                icono   = "✅" if cambios > 0 else "➡️ "
                nota    = f"({cambios} campo(s) actualizado(s))" if cambios > 0 else "(sin marcadores — copiado)"
                print(f"  {icono} {nombre_salida} {nota}")
                recibos_procesados.append(ruta_salida)
            except Exception as e:
                print(f"  ❌ Error en {nombre}: {e}")

    # ── SOLO IMPRIMIR (usa lo que ya está en salida) ──
    else:
        recibos_procesados = sorted(glob.glob(os.path.join(carpeta_salida, "*.docx")))
        print(f"🖨️  Modo solo-imprimir: {len(recibos_procesados)} recibo(s) en {carpeta_salida}")

    # ── IMPRIMIR ────────────────────────────────
    if args.imprimir or args.solo_imprimir:
        print(f"\n🖨️  Enviando a impresora...")
        exitosos = 0
        for ruta in recibos_procesados:
            nombre = os.path.basename(ruta)
            ok = imprimir_documento(ruta)
            if ok:
                print(f"  ✅ {nombre}")
                exitosos += 1

        print(f"\n  Impresos: {exitosos}/{len(recibos_procesados)}")

    print("\n" + "=" * 55)
    print(f"  ✅ Proceso completado. Recibos en:")
    print(f"     {carpeta_salida}")
    print("=" * 55 + "\n")


if __name__ == "__main__":
    main()
