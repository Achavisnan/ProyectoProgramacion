import pandas as pd
import numpy as np
import math
from zipfile import BadZipFile
from openpyxl import Workbook, load_workbook  # openpyxl es el motor para leer/escribir Excel.
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

# =====================================================
# CONFIGURACION DE ARCHIVOS Y HOJAS
# =====================================================

# Archivos de entrada (cada uno tiene varias hojas).
ARCHIVO_DATOS = "DatosBasicos.xlsx"
ARCHIVO_MATRICULAS = "Matriculas.xlsx"

# Archivo de salida (se escribe sobre el archivo ResultadosEstudiante.xlsx).
ARCHIVO_RESULTADOS = "ResultadosEstudiante.xlsx"
HOJA_RESULTADOS = "ResultadosBasicos"
HOJA_CREDITOS = "CreditosLista"

# Origen de cada tabla de entrada: (archivo, hoja).
FUENTES = {
    "datos": (ARCHIVO_DATOS, "Estudiante"),
    "creditos": (ARCHIVO_DATOS, "CreditosCarrera"),
    "matricula_uno": (ARCHIVO_MATRICULAS, "Uno"),
    "matricula_dos": (ARCHIVO_MATRICULAS, "Dos"),
}

COLUMNAS_DATOS = [
    "Nombre", "Edad", "Facultad", "Plan de estudio", "Creditos",
    "Sede", "Matriculas Totales", "Matricula Actual"
]
COLUMNAS_MATRICULA = [
    "Asignatura", "Tipologia", "Creditos Asignatura", "Nota 1",
    "Nota 2", "nota 3", "nota 4", "nota 5", "puntos extra"
]
COLUMNAS_CREDITOS = ["Tipologia", "Creditos"]
COLUMNAS_NOTAS = ["Nota 1", "Nota 2", "nota 3", "nota 4", "nota 5"]

# Columnas de cada hoja del archivo de salida.
COLUMNAS_RESULTADOS = [
    "Nombre", "Edad", "Plan de estudios", "Promedio MatriculaUno",
    "Promedio MatriculaDos", "Promedio PAPA", "Avance MatriculaUno",
    "Avance MatriculaDos"
]
COLUMNAS_SALIDA_CREDITOS = ["Tipologia", "Creditos", "Aprobados", "Reprobados", "Pendientes"]

# Signos de puntuacion permitidos ademas de letras y espacios.
SIGNOS_NOMBRE_PERSONA = "-'."
SIGNOS_NOMBRE_ASIGNATURA = "-'().,/&+:#"


def normalizar_texto(valor):
    return " ".join(str(valor).strip().split())


def clave_texto(valor):
    return normalizar_texto(valor).casefold()


def nombre_fuente(clave):
    archivo, hoja = FUENTES[clave]
    return archivo + " (hoja '" + hoja + "')"


# =====================================================
# 1. LECTURA DE ARCHIVOS
# =====================================================

def leer_hoja(ruta, hoja):
    with pd.ExcelFile(ruta, engine="openpyxl") as libro:
        hojas = {clave_texto(nombre): nombre for nombre in libro.sheet_names}
        if clave_texto(hoja) not in hojas:
            raise ValueError(
                "En " + ruta + " no existe la hoja '" + hoja +
                "'. Hojas encontradas: " + ", ".join(libro.sheet_names) + "."
            )
        tabla = libro.parse(hojas[clave_texto(hoja)])

    # Se ignoran las columnas sin titulo que estan vacias y las filas totalmente
    # vacias (formato sobrante de Excel). Los indices originales se conservan para
    # que el numero de fila de los mensajes de error coincida con el de Excel.
    sin_titulo = [columna for columna in tabla.columns
                  if str(columna).startswith("Unnamed") and tabla[columna].isna().all()]
    return tabla.drop(columns=sin_titulo).dropna(how="all")


def leer_archivos():
    for ruta in sorted({archivo for archivo, _ in FUENTES.values()}):
        try:
            with open(ruta, "rb"):
                pass
        except FileNotFoundError:
            raise FileNotFoundError("No se encontro el archivo de entrada: " + ruta)

    datos = leer_hoja(*FUENTES["datos"])
    matricula_uno = leer_hoja(*FUENTES["matricula_uno"])
    matricula_dos = leer_hoja(*FUENTES["matricula_dos"])
    creditos = leer_hoja(*FUENTES["creditos"])

    return datos, matricula_uno, matricula_dos, creditos


# =====================================================
# 2. VALIDACIONES GENERALES
# =====================================================

def validar_columnas(tabla, columnas_requeridas, nombre_archivo):
    # Los encabezados se comparan sin distinguir mayusculas/minusculas ni
    # espacios sobrantes, y se renombran al nombre oficial de la columna.
    oficiales = {clave_texto(columna): columna for columna in columnas_requeridas}
    nuevas = [oficiales.get(clave_texto(columna), normalizar_texto(columna))
              for columna in tabla.columns]

    repetidas = sorted({columna for columna in columnas_requeridas
                        if nuevas.count(columna) > 1})
    if repetidas:
        raise ValueError(
            "En " + nombre_archivo + " estas columnas aparecen repetidas: " +
            ", ".join(repetidas)
        )

    tabla.columns = nuevas
    faltantes = [columna for columna in columnas_requeridas
                 if columna not in tabla.columns]
    if faltantes:
        raise ValueError(
            "En " + nombre_archivo + " faltan estas columnas: " +
            ", ".join(faltantes)
        )


def validar_registros(tabla, nombre_archivo):
    if tabla.empty:
        raise ValueError(nombre_archivo + " no contiene registros.")

    for indice, fila in tabla.iterrows():
        for columna, valor in fila.items():
            if pd.isna(valor) or (isinstance(valor, str) and valor.strip() == ""):
                raise ValueError(
                    "Hay un campo vacio en " + nombre_archivo +
                    ", fila " + str(indice + 2) + ", columna '" + str(columna) + "'."
                )


def validar_numero(valor, nombre, minimo=None, maximo=None):
    try:
        numero = float(valor)
    except (TypeError, ValueError):
        raise ValueError("El dato '" + nombre + "' debe ser numerico.")

    if not math.isfinite(numero):
        raise ValueError("El dato '" + nombre + "' no puede ser NaN ni infinito.")
    if minimo is not None and numero < minimo:
        raise ValueError("El dato '" + nombre + "' debe ser como minimo " + str(minimo) + ".")
    if maximo is not None and numero > maximo:
        raise ValueError("El dato '" + nombre + "' no puede superar " + str(maximo) + ".")
    return numero


def validar_entero_positivo(valor, nombre, minimo=1):
    numero = validar_numero(valor, nombre, minimo=minimo)
    if not numero.is_integer():
        raise ValueError("El dato '" + nombre + "' debe ser un numero entero.")
    return int(numero)


def validar_texto_con_caracteres(valor, nombre_campo, signos, permitir_digitos):
    texto = normalizar_texto(valor)
    if not texto:
        raise ValueError("El campo '" + nombre_campo + "' no puede estar vacio.")

    def caracter_valido(caracter):
        return (caracter.isalpha() or caracter.isspace() or caracter in signos
                or (permitir_digitos and caracter.isdecimal()))

    if not all(caracter_valido(caracter) for caracter in texto):
        permitidos = "letras, espacios"
        if permitir_digitos:
            permitidos += ", numeros"
        permitidos += " y los signos " + " ".join(signos)
        raise ValueError(
            "El campo '" + nombre_campo + "' solo puede contener " + permitidos +
            ". Valor encontrado: '" + texto + "'."
        )
    return texto


def validar_nombre(valor, nombre_campo):
    """Nombre de persona: letras, espacios, guion, apostrofe y punto."""
    return validar_texto_con_caracteres(
        valor, nombre_campo, SIGNOS_NOMBRE_PERSONA, permitir_digitos=False
    )


def validar_nombre_asignatura(valor, nombre_campo="Asignatura"):
    """Nombre de asignatura: ademas permite numeros y signos como en 'Calculo 1'."""
    return validar_texto_con_caracteres(
        valor, nombre_campo, SIGNOS_NOMBRE_ASIGNATURA, permitir_digitos=True
    )


def validar_datos_basicos(datos):
    # Solo se procesa un estudiante: si hay mas filas se avisa en lugar de ignorarlas.
    if len(datos) != 1:
        raise ValueError(
            nombre_fuente("datos") + " debe contener exactamente un estudiante, pero tiene " +
            str(len(datos)) + " registros."
        )

    datos["Nombre"] = datos["Nombre"].apply(lambda x: validar_nombre(x, "Nombre"))
    datos["Edad"] = datos["Edad"].apply(lambda x: validar_entero_positivo(x, "Edad", 15))
    datos["Creditos"] = datos["Creditos"].apply(
        lambda x: validar_entero_positivo(x, "Creditos del plan")
    )
    datos["Matriculas Totales"] = datos["Matriculas Totales"].apply(
        lambda x: validar_entero_positivo(x, "Matriculas Totales")
    )
    datos["Matricula Actual"] = datos["Matricula Actual"].apply(
        lambda x: validar_entero_positivo(x, "Matricula Actual")
    )
    datos["Facultad"] = datos["Facultad"].apply(lambda x: normalizar_texto(x))
    datos["Plan de estudio"] = datos["Plan de estudio"].apply(lambda x: normalizar_texto(x))
    datos["Sede"] = datos["Sede"].apply(lambda x: normalizar_texto(x))

    # Coherencia entre matriculas.
    estudiante = datos.iloc[0]
    if int(estudiante["Matricula Actual"]) > int(estudiante["Matriculas Totales"]):
        raise ValueError(
            "La 'Matricula Actual' (" + str(estudiante["Matricula Actual"]) +
            ") no puede ser mayor que las 'Matriculas Totales' (" +
            str(estudiante["Matriculas Totales"]) + ")."
        )
    if int(estudiante["Matriculas Totales"]) < 2:
        # Se cargan dos matriculas (hojas Uno y Dos); no se detiene el
        # programa, pero se avisa de la posible inconsistencia.
        print("ADVERTENCIA: 'Matriculas Totales' es " + str(estudiante["Matriculas Totales"]) +
              ", pero se cargaron dos matriculas (hojas 'Uno' y 'Dos').")


def validar_archivos(datos, matricula_uno, matricula_dos, creditos):
    validar_columnas(datos, COLUMNAS_DATOS, nombre_fuente("datos"))
    validar_columnas(matricula_uno, COLUMNAS_MATRICULA, nombre_fuente("matricula_uno"))
    validar_columnas(matricula_dos, COLUMNAS_MATRICULA, nombre_fuente("matricula_dos"))
    validar_columnas(creditos, COLUMNAS_CREDITOS, nombre_fuente("creditos"))

    validar_registros(datos, nombre_fuente("datos"))
    validar_registros(matricula_uno, nombre_fuente("matricula_uno"))
    validar_registros(matricula_dos, nombre_fuente("matricula_dos"))
    validar_registros(creditos, nombre_fuente("creditos"))

    # Datos basicos del estudiante.
    validar_datos_basicos(datos)
    creditos_plan = int(datos["Creditos"].iloc[0])

    # Creditos del plan: categorias unicas y suma igual a los creditos del plan.
    creditos["Tipologia"] = creditos["Tipologia"].apply(normalizar_texto)
    creditos["Creditos"] = creditos["Creditos"].apply(
        lambda x: validar_entero_positivo(x, "Creditos de carrera")
    )
    claves_tipologias = [clave_texto(x) for x in creditos["Tipologia"]]
    if len(claves_tipologias) != len(set(claves_tipologias)):
        raise ValueError("Hay tipologias duplicadas en " + nombre_fuente("creditos") + ".")
    suma_creditos = int(creditos["Creditos"].sum())
    if suma_creditos != creditos_plan:
        raise ValueError(
            "La suma de creditos de " + nombre_fuente("creditos") + " (" + str(suma_creditos) +
            ") debe coincidir con los creditos del plan en " + nombre_fuente("datos") +
            " (" + str(creditos_plan) + ")."
        )

    tipologias_validas = set(claves_tipologias)

    # Validar las dos matriculas.
    for matricula, nombre_archivo in [
        (matricula_uno, nombre_fuente("matricula_uno")),
        (matricula_dos, nombre_fuente("matricula_dos"))
    ]:
        matricula["Asignatura"] = matricula["Asignatura"].apply(
            lambda x: validar_nombre_asignatura(x, "Asignatura")
        )
        matricula["Tipologia"] = matricula["Tipologia"].apply(normalizar_texto)

        nombres = [clave_texto(x) for x in matricula["Asignatura"]]
        if len(nombres) != len(set(nombres)):
            raise ValueError("Hay una asignatura duplicada dentro de " + nombre_archivo + ".")

        for _, fila in matricula.iterrows():
            if clave_texto(fila["Tipologia"]) not in tipologias_validas:
                raise ValueError(
                    "La tipologia '" + fila["Tipologia"] + "' de la asignatura '" +
                    fila["Asignatura"] + "' no esta registrada en " + nombre_fuente("creditos") + "."
                )

            validar_entero_positivo(
                fila["Creditos Asignatura"], "Creditos Asignatura"
            )
            for columna in COLUMNAS_NOTAS:
                validar_numero(fila[columna], columna, 0, 5)
            validar_numero(fila["puntos extra"], "puntos extra", 0)

        matricula["Creditos Asignatura"] = matricula["Creditos Asignatura"].astype(int)

    # Una asignatura puede repetirse en la segunda matricula solo si reprobo la primera.
    primera = {clave_texto(fila["Asignatura"]): fila
               for _, fila in matricula_uno.iterrows()}
    for _, fila_dos in matricula_dos.iterrows():
        clave = clave_texto(fila_dos["Asignatura"])
        if clave in primera:
            fila_uno = primera[clave]
            notas = [float(fila_uno[columna]) for columna in COLUMNAS_NOTAS]
            extra = float(fila_uno["puntos extra"])
            definitiva_uno = calcular_nota_definitiva(notas, extra)
            if definitiva_uno >= 3.0:
                raise ValueError(
                    "La asignatura '" + fila_dos["Asignatura"] +
                    "' aparece en ambas matriculas, pero fue aprobada en la matricula Uno."
                )

    return datos, matricula_uno, matricula_dos, creditos


# =====================================================
# 3. FUNCIONES RECURSIVAS
# =====================================================

def contar_creditos_aprobados(notas, creditos, posicion):
    if posicion == len(notas):
        return 0
    if notas[posicion] >= 3.0:
        return int(creditos[posicion]) + contar_creditos_aprobados(
            notas, creditos, posicion + 1
        )
    return contar_creditos_aprobados(notas, creditos, posicion + 1)


def contar_creditos_reprobados(notas, creditos, posicion):
    if posicion == len(notas):
        return 0
    if notas[posicion] < 3.0:
        return int(creditos[posicion]) + contar_creditos_reprobados(
            notas, creditos, posicion + 1
        )
    return contar_creditos_reprobados(notas, creditos, posicion + 1)


# =====================================================
# 4. CALCULO DE NOTAS Y PROMEDIOS
# =====================================================

def encontrar_posicion_nota_menor(notas):
    menor = notas[0]
    posicion = 0
    for indice in range(1, len(notas)):
        if notas[indice] < menor:
            menor = notas[indice]
            posicion = indice
    return posicion


def aplicar_puntos_extras(notas, puntos_extra):
    notas_ajustadas = notas.copy()
    posicion = encontrar_posicion_nota_menor(notas_ajustadas)
    notas_ajustadas[posicion] = min(5.0, notas_ajustadas[posicion] + puntos_extra)
    return notas_ajustadas


def promedio_notas(notas):
    # Se redondea a 10 decimales para eliminar el ruido de los numeros decimales del
    # computador: sin esto, un promedio exacto de 3.0 podria quedar en
    # 2.9999999999999996 y la asignatura se marcaria como reprobada por error.
    return round(float(np.mean(notas)), 10)


def calcular_nota_definitiva(notas, puntos_extra):
    notas_ajustadas = aplicar_puntos_extras(notas, puntos_extra)
    return promedio_notas(notas_ajustadas)


def calcular_promedio_matricula(promedios, creditos):
    if len(promedios) == 0 or len(promedios) != len(creditos):
        return 0.0
    total_creditos = np.sum(creditos)
    if total_creditos == 0:
        return 0.0
    suma_ponderada = np.sum(np.array(promedios) * np.array(creditos))
    return float(suma_ponderada / total_creditos)


def calcular_avance(creditos_inscritos, creditos_plan):
    return (creditos_inscritos / creditos_plan) * 100


def procesar_matricula(matricula):
    procesada = matricula.copy()
    notas_definitivas = []
    notas_ajustadas_lista = []

    for _, fila in matricula.iterrows():
        notas = [float(fila[columna]) for columna in COLUMNAS_NOTAS]
        ajustadas = aplicar_puntos_extras(notas, float(fila["puntos extra"]))
        definitiva = promedio_notas(ajustadas)
        notas_ajustadas_lista.append(ajustadas)
        notas_definitivas.append(definitiva)

    for indice, columna in enumerate(COLUMNAS_NOTAS):
        procesada[columna] = [notas[indice] for notas in notas_ajustadas_lista]

    procesada["Nota definitiva"] = notas_definitivas
    procesada["Estado"] = procesada["Nota definitiva"].apply(
        lambda nota: "Aprobada" if nota >= 3.0 else "Reprobada"
    )
    return procesada


# =====================================================
# 5. CALCULO DE CREDITOS Y ARCHIVO DE SALIDA
# =====================================================

def obtener_ultimos_intentos(procesada_uno, procesada_dos):
    todas = pd.concat([procesada_uno, procesada_dos], ignore_index=True)
    todas["Clave asignatura"] = todas["Asignatura"].apply(clave_texto)
    # Si una asignatura se repitio, se conserva el intento mas reciente (matricula Dos).
    return todas.drop_duplicates(subset=["Clave asignatura"], keep="last").copy()


def calcular_resultados_estudiante(datos, procesada_uno, procesada_dos,
                                   promedio_uno, promedio_dos, avance_uno, avance_dos):
    """Devuelve los valores de la fila de la hoja ResultadosBasicos (sin escribir nada)."""
    estudiante = datos.iloc[0]
    todas_notas = procesada_uno["Nota definitiva"].tolist() + procesada_dos["Nota definitiva"].tolist()
    todos_creditos = procesada_uno["Creditos Asignatura"].tolist() + procesada_dos["Creditos Asignatura"].tolist()
    promedio_papa = calcular_promedio_matricula(todas_notas, todos_creditos)

    return [
        str(estudiante["Nombre"]),
        int(estudiante["Edad"]),
        str(estudiante["Plan de estudio"]),
        float(promedio_uno),
        float(promedio_dos),
        float(promedio_papa),
        float(avance_uno),
        float(avance_dos),
    ]


def generar_tabla_creditos(ultimos_intentos, plan_creditos):
    tabla = plan_creditos[["Tipologia", "Creditos"]].copy()
    tabla["Aprobados"] = 0
    tabla["Reprobados"] = 0
    tabla["Pendientes"] = 0

    for indice, fila in tabla.iterrows():
        asignaturas = ultimos_intentos[
            ultimos_intentos["Tipologia"].apply(clave_texto) == clave_texto(fila["Tipologia"])
        ]
        notas = asignaturas["Nota definitiva"].tolist()
        creditos = asignaturas["Creditos Asignatura"].tolist()
        aprobados = contar_creditos_aprobados(notas, creditos, 0)
        reprobados = contar_creditos_reprobados(notas, creditos, 0)

        if aprobados > int(fila["Creditos"]):
            raise ValueError(
                "Los creditos aprobados en '" + fila["Tipologia"] +
                "' superan los creditos establecidos en el plan."
            )

        tabla.at[indice, "Aprobados"] = aprobados
        tabla.at[indice, "Reprobados"] = reprobados
        # Pendientes incluye tanto creditos reprobados como no cursados.
        tabla.at[indice, "Pendientes"] = int(fila["Creditos"]) - aprobados

    total = pd.DataFrame([{
        "Tipologia": "Total",
        "Creditos": int(tabla["Creditos"].sum()),
        "Aprobados": int(tabla["Aprobados"].sum()),
        "Reprobados": int(tabla["Reprobados"].sum()),
        "Pendientes": int(tabla["Creditos"].sum() - tabla["Aprobados"].sum())
    }])
    tabla = pd.concat([tabla, total], ignore_index=True)
    return tabla


def escribir_celda(hoja, fila, columna, valor, formato="General", negrita=False):
    celda = hoja.cell(row=fila, column=columna)
    celda.value = valor
    celda.font = Font(name="Arial", bold=negrita)
    celda.alignment = Alignment(horizontal="center")
    celda.number_format = formato


def preparar_hoja(libro, nombre, encabezados):
    hoja = libro[nombre] if nombre in libro.sheetnames else libro.create_sheet(nombre)
    for columna, encabezado in enumerate(encabezados, start=1):
        escribir_celda(hoja, 1, columna, encabezado, negrita=True)
    return hoja


def ajustar_ancho(hoja, columna, textos):
    # Solo ensancha la columna cuando el contenido no cabe; nunca la reduce.
    letra = get_column_letter(columna)
    actual = hoja.column_dimensions[letra].width if letra in hoja.column_dimensions else 8.43
    necesario = max(len(str(texto)) for texto in textos) + 3
    if necesario > actual:
        hoja.column_dimensions[letra].width = necesario


def guardar_resultados(valores_resultados, tabla_creditos):
    """Escribe las dos hojas de ResultadosEstudiante.xlsx.

    Si el archivo ya existe se conserva su estructura y solo se rellenan los datos;
    si no existe, se crea con las mismas hojas y encabezados.
    """
    try:
        libro = load_workbook(ARCHIVO_RESULTADOS)
        es_nuevo = False
    except FileNotFoundError:
        libro = Workbook()
        es_nuevo = True
    except BadZipFile:
        raise ValueError("El archivo " + ARCHIVO_RESULTADOS + " no es un archivo de Excel valido.")

    hoja_resultados = preparar_hoja(libro, HOJA_RESULTADOS, COLUMNAS_RESULTADOS)
    hoja_creditos = preparar_hoja(libro, HOJA_CREDITOS, COLUMNAS_SALIDA_CREDITOS)
    if es_nuevo:
        libro.remove(libro["Sheet"])  # Hoja vacia que openpyxl crea por defecto.

    # Hoja ResultadosBasicos: una sola fila de datos.
    if hoja_resultados.max_row > 2:
        hoja_resultados.delete_rows(3, hoja_resultados.max_row - 2)
    formatos = ["General", "General", "General", "0.00", "0.00", "0.00", '0.00"%"', '0.00"%"']
    for columna, (valor, formato) in enumerate(zip(valores_resultados, formatos), start=1):
        escribir_celda(hoja_resultados, 2, columna, valor, formato)
        ajustar_ancho(hoja_resultados, columna, [COLUMNAS_RESULTADOS[columna - 1], valor])

    # Hoja CreditosLista: una fila por tipologia. Se usa formato General porque
    # la plantilla trae formato de fecha (d.m) en las columnas numericas.
    filas = len(tabla_creditos)
    if hoja_creditos.max_row > filas + 1:
        hoja_creditos.delete_rows(filas + 2, hoja_creditos.max_row - (filas + 1))
    for numero_fila, (_, fila) in enumerate(tabla_creditos.iterrows(), start=2):
        escribir_celda(hoja_creditos, numero_fila, 1, str(fila["Tipologia"]), negrita=True)
        for columna, nombre in enumerate(COLUMNAS_SALIDA_CREDITOS[1:], start=2):
            escribir_celda(hoja_creditos, numero_fila, columna, int(fila[nombre]))
    for columna, nombre in enumerate(COLUMNAS_SALIDA_CREDITOS, start=1):
        ajustar_ancho(hoja_creditos, columna,
                      [nombre] + [fila[nombre] for _, fila in tabla_creditos.iterrows()])

    libro.save(ARCHIVO_RESULTADOS)


# =====================================================
# 6. PRESENTACION POR CONSOLA
# =====================================================

def mostrar_tabla_matricula(matricula, titulo):
    print("\n" + titulo)
    print("Las notas mostradas ya incluyen los puntos extra aplicados.")
    encabezados = ["Asignatura", "Nota 1", "Nota 2", "Nota 3", "Nota 4", "Nota 5", "Definitiva", "Estado"]
    anchos = [25, 8, 8, 8, 8, 8, 11, 12]
    linea = "-" * sum(anchos)
    print(linea)
    print("".join(str(encabezado)[:ancho].ljust(ancho) for encabezado, ancho in zip(encabezados, anchos)))
    print(linea)

    for _, fila in matricula.iterrows():
        valores = [
            str(fila["Asignatura"]),
            *[f"{float(fila[columna]):.2f}" for columna in COLUMNAS_NOTAS],
            f"{float(fila['Nota definitiva']):.2f}",
            str(fila["Estado"])
        ]
        print("".join(str(valor)[:ancho].ljust(ancho) for valor, ancho in zip(valores, anchos)))
    print(linea)


def mostrar_informacion_basica(datos):
    estudiante = datos.iloc[0]
    print("\nINFORMACION BASICA DEL ESTUDIANTE")
    print("Nombre:             ", estudiante["Nombre"])
    print("Edad:               ", estudiante["Edad"])
    print("Facultad:           ", estudiante["Facultad"])
    print("Plan de estudio:    ", estudiante["Plan de estudio"])
    print("Creditos del plan:  ", estudiante["Creditos"])
    print("Sede:               ", estudiante["Sede"])
    print("Matriculas totales: ", estudiante["Matriculas Totales"])
    print("Matricula actual:   ", estudiante["Matricula Actual"])


def mostrar_resultados_academicos(procesada_uno, procesada_dos, promedio_uno, promedio_dos):
    while True:
        print("\nRESULTADOS ACADEMICOS")
        print("1. Matricula Uno")
        print("2. Matricula Dos")
        print("3. Volver al menu principal")
        opcion = input("Seleccione una opcion: ").strip()

        if opcion == "1":
            matricula = procesada_uno
            promedio = promedio_uno
            nombre = "MATRICULA UNO"
        elif opcion == "2":
            matricula = procesada_dos
            promedio = promedio_dos
            nombre = "MATRICULA DOS"
        elif opcion == "3":
            return
        else:
            print("Opcion no valida. Intente nuevamente.")
            continue

        while True:
            print("\n" + nombre)
            print("1. Ver promedio acumulado")
            print("2. Asignaturas y notas")
            print("3. Volver al menu anterior")
            subopcion = input("Seleccione una opcion: ").strip()

            if subopcion == "1":
                print("Promedio acumulado: {:.2f}".format(promedio))
            elif subopcion == "2":
                mostrar_tabla_matricula(matricula, nombre + " - ASIGNATURAS Y NOTAS")
            elif subopcion == "3":
                break
            else:
                print("Opcion no valida. Intente nuevamente.")


def mostrar_resumen_creditos(tabla_creditos):
    print("\nRESUMEN DE CREDITOS")
    encabezados = ["Tipologia", "Creditos", "Aprobados", "Reprobados", "Pendientes"]
    anchos = [30, 12, 12, 12, 12]
    linea = "-" * sum(anchos)
    print(linea)
    print("".join(str(encabezado).ljust(ancho) for encabezado, ancho in zip(encabezados, anchos)))
    print(linea)
    for _, fila in tabla_creditos.iterrows():
        valores = [fila["Tipologia"], fila["Creditos"], fila["Aprobados"], fila["Reprobados"], fila["Pendientes"]]
        print("".join(str(valor)[:ancho].ljust(ancho) for valor, ancho in zip(valores, anchos)))
    print(linea)
    print("Nota: los creditos pendientes incluyen los reprobados y los que aun no se han cursado.")


# =====================================================
# 7. PROGRAMA PRINCIPAL Y MENU INTERACTIVO
# =====================================================

def ejecutar_programa():
    try:
        datos, matricula_uno, matricula_dos, plan_creditos = leer_archivos()
        datos, matricula_uno, matricula_dos, plan_creditos = validar_archivos(
            datos, matricula_uno, matricula_dos, plan_creditos
        )
        # Total de creditos del plan, tomado de DatosBasicos (ya validado).
        creditos_plan = int(datos["Creditos"].iloc[0])

        procesada_uno = procesar_matricula(matricula_uno)
        procesada_dos = procesar_matricula(matricula_dos)

        promedio_uno = calcular_promedio_matricula(
            procesada_uno["Nota definitiva"].tolist(),
            procesada_uno["Creditos Asignatura"].tolist()
        )
        promedio_dos = calcular_promedio_matricula(
            procesada_dos["Nota definitiva"].tolist(),
            procesada_dos["Creditos Asignatura"].tolist()
        )

        ultimos_intentos = obtener_ultimos_intentos(procesada_uno, procesada_dos)

        avance_uno = calcular_avance(int(procesada_uno["Creditos Asignatura"].sum()), creditos_plan)
        avance_dos = calcular_avance(int(procesada_dos["Creditos Asignatura"].sum()), creditos_plan)

        # Calcular y comprobar todo antes de escribir el archivo de salida.
        tabla_creditos = generar_tabla_creditos(ultimos_intentos, plan_creditos)
        valores_resultados = calcular_resultados_estudiante(
            datos, procesada_uno, procesada_dos, promedio_uno, promedio_dos,
            avance_uno, avance_dos
        )
        # La ultima fila de la tabla es el Total, que solo se muestra en consola.
        guardar_resultados(valores_resultados, tabla_creditos.iloc[:-1])

        while True:
            print("\nSISTEMA DE GESTION DE NOTAS")
            print("1. Informacion basica del estudiante")
            print("2. Resultados academicos")
            print("3. Resumen de creditos")
            print("4. Salir del programa")
            opcion = input("Seleccione una opcion: ").strip()

            if opcion == "1":
                mostrar_informacion_basica(datos)
            elif opcion == "2":
                mostrar_resultados_academicos(
                    procesada_uno, procesada_dos, promedio_uno, promedio_dos
                )
            elif opcion == "3":
                mostrar_resumen_creditos(tabla_creditos)
            elif opcion == "4":
                break
            else:
                print("Opcion no valida. Intente nuevamente.")

    except FileNotFoundError as error:
        print("ERROR:", error)
        print("El programa se ha detenido.")
    except PermissionError as error:
        print("ERROR: no se pudo acceder a un archivo:", error)
        print("Cierre el archivo si esta abierto en Excel y vuelva a ejecutar el programa.")
    except (ValueError, KeyError, BadZipFile,
            pd.errors.EmptyDataError, pd.errors.ParserError) as error:
        print("ERROR:", error)
        print("El programa se ha detenido.")
    except ImportError as error:
        print("ERROR: falta una biblioteca necesaria.", error)
        print("Instale las bibliotecas indicadas en las instrucciones.")


if __name__ == "__main__":
    ejecutar_programa()
