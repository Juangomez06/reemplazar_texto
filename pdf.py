#/usr/local/bin/python3 -m pip install python-docx

import os
from docx import Document
import re
import sys

# ------------------ UTIL: número -> texto (1..31) ------------------ #
def numero_a_letras(n: int) -> str:
    mapa = {
        1:"uno", 2:"dos", 3:"tres", 4:"cuatro", 5:"cinco", 6:"seis", 7:"siete", 8:"ocho", 9:"nueve",
        10:"diez", 11:"once", 12:"doce", 13:"trece", 14:"catorce", 15:"quince",
        16:"dieciséis", 17:"diecisiete", 18:"dieciocho", 19:"diecinueve",
        20:"veinte", 21:"veintiuno", 22:"veintidós", 23:"veintitrés", 24:"veinticuatro",
        25:"veinticinco", 26:"veintiséis", 27:"veintisiete", 28:"veintiocho", 29:"veintinueve",
        30:"treinta", 31:"treinta y uno"
    }
    return mapa[n]

def numero_a_mes(n: int) -> str:
    meses = {
        1:"enero", 2:"febrero", 3:"marzo", 4:"abril", 5:"mayo", 6:"junio",
        7:"julio", 8:"agosto", 9:"septiembre", 10:"octubre", 11:"noviembre", 12:"diciembre"
    }
    return meses[n]

def numero_a_ano(n: int) -> str:
    anos = {
        2023:"dos mil veintitrés", 2024:"dos mil veinticuatro", 2025:"dos mil veinticinco",
        2026:"dos mil veintiséis", 2027:"dos mil veintisiete", 2028:"dos mil veintiocho"
    }
    return anos[n]

# ------------------ Reemplazo 1: texto entre comillas ------------------ #
def reemplazar_texto_en_comillas(doc, nuevo_texto):
    patron = r'“(.*?)”'

    def procesar_parrafos(parrafos):
        for p in parrafos:
            if "“" in p.text and "”" in p.text:
                texto = p.text
                match = re.search(patron, texto)
                if match:
                    antes = texto[:match.start(1)]
                    despues = texto[match.end(1):]
                    p.clear()
                    p.add_run(antes)
                    run_reemplazo = p.add_run(nuevo_texto.upper())
                    run_reemplazo.bold = True
                    p.add_run(despues)

    procesar_parrafos(doc.paragraphs)
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                procesar_parrafos(celda.paragraphs)

# ------------------ Reemplazo 2: tramo "Huila, a ... días" ------------- #
def reemplazar_dia_en_tramo(doc, n_dia: int):
    en_letras = numero_a_letras(n_dia)
    reemplazo = f" los {en_letras} ({n_dia}) "
    patron = re.compile(r'(Huila,\s*a)(.*?)(días)', flags=re.IGNORECASE)

    def procesar_parrafos(parrafos):
        for p in parrafos:
            texto = p.text
            m = patron.search(texto)
            if m:
                nuevo = texto[:m.start(2)] + reemplazo + texto[m.end(2):]
                p.clear()
                p.add_run(nuevo)

    procesar_parrafos(doc.paragraphs)
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                procesar_parrafos(celda.paragraphs)

# ------------------ Reemplazo 3: tramo "mes de ... del" ---------------- #
def reemplazar_mes_en_tramo(doc, n_mes: int):
    mes_texto = numero_a_mes(n_mes)
    reemplazo = f" {mes_texto} "
    patron = re.compile(r'(mes de)(.*?)(del)', flags=re.IGNORECASE)

    def procesar_parrafos(parrafos):
        for p in parrafos:
            texto = p.text
            m = patron.search(texto)
            if m:
                nuevo = texto[:m.start(2)] + reemplazo + texto[m.end(2):]
                p.clear()
                p.add_run(nuevo)

    procesar_parrafos(doc.paragraphs)
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                procesar_parrafos(celda.paragraphs)

# ------------------ Reemplazo 4: tramo "año ... ." ---------------- #
def reemplazar_ano_en_tramo(doc, n_ano: int):
    ano_texto = numero_a_ano(n_ano)
    reemplazo = f" {ano_texto} ({n_ano})"
    patron = re.compile(r'(del\s+año)(.*?)(\.)', flags=re.IGNORECASE)

    def procesar_parrafos(parrafos):
        for p in parrafos:
            texto = p.text
            m = patron.search(texto)
            if m:
                nuevo = texto[:m.start(2)] + reemplazo + texto[m.end(2):]
                p.clear()
                p.add_run(nuevo)

    procesar_parrafos(doc.paragraphs)
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                procesar_parrafos(celda.paragraphs)

# ------------------ MAIN ------------------ #
def main():
    # Lista de archivos a procesar
    archivos = [
        "/Users/juangomez/Downloads/certificado_prueba.docx",
        "/Users/juangomez/Downloads/certificado_prueba 1.docx",
        "/Users/juangomez/Downloads/certificado_prueba 2.docx"
    ]

    # Carpeta de salida
    carpeta_salida = "/Users/juangomez/Downloads/certificados"
    os.makedirs(carpeta_salida, exist_ok=True)

    # Pedir datos
    nombre_proyecto = input("Escribe el nombre del proyecto (o 'q' para salir): ")
    if nombre_proyecto.lower() in ["q", "salir"]:
        print("🚪 Saliendo del programa.")
        sys.exit(0)

    # Día
    while True:
        entrada = input("Escribe el DÍA (número 1-31, o 'q' para salir): ").strip()
        if entrada.lower() in ["q", "salir"]:
            print("🚪 Saliendo del programa.")
            sys.exit(0)
        try:
            dia = int(entrada)
            if 1 <= dia <= 31:
                break
            else:
                print("❌ Día inválido. Debe estar entre 1 y 31.")
        except ValueError:
            print("❌ Entrada no válida. Escribe un número.")

    # Mes
    while True:
        entrada = input("Escribe el MES (número 1-12, o 'q' para salir): ").strip()
        if entrada.lower() in ["q", "salir"]:
            print("🚪 Saliendo del programa.")
            sys.exit(0)
        try:
            mes = int(entrada)
            if 1 <= mes <= 12:
                break
            else:
                print("❌ Mes inválido. Debe estar entre 1 y 12.")
        except ValueError:
            print("❌ Entrada no válida. Escribe un número.")

    # Año
    while True:
        entrada = input("Escribe el AÑO (2023-2028, o 'q' para salir): ").strip()
        if entrada.lower() in ["q", "salir"]:
            print("🚪 Saliendo del programa.")
            sys.exit(0)
        try:
            ano = int(entrada)
            if 2023 <= ano <= 2028:
                break
            else:
                print("❌ Año inválido. Debe estar entre 2023 y 2028.")
        except ValueError:
            print("❌ Entrada no válida. Escribe un número.")

    # Procesar cada archivo
    for ruta in archivos:
        if not os.path.exists(ruta):
            print(f"⚠️ Archivo no encontrado: {ruta}")
            continue

        doc = Document(ruta)

        reemplazar_texto_en_comillas(doc, nombre_proyecto)
        reemplazar_dia_en_tramo(doc, dia)
        reemplazar_mes_en_tramo(doc, mes)
        reemplazar_ano_en_tramo(doc, ano)

        nombre_archivo = os.path.basename(ruta).replace(".docx", ".docx")
        salida = os.path.join(carpeta_salida, nombre_archivo)
        doc.save(salida)
        print(f"✅ Documento guardado en: {salida}")

if __name__ == "__main__":
    main()
