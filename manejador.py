#Importa las herramientas del flask
from flask import Flask, render_template, jsonify, request, session
#permite crear y leer archivos de excel
from openpyxl import Workbook,load_workbook
#permite obtener la fecha y hora actuales
from datetime import datetime
#organiza y guarda los datos
import pandas as pd
#comprueba si el archivo  existe
import os


#Aqui se crea la aplicacion de flasK
app = Flask(__name__)
#configura la clave de sesion
app.secret_key = "clave_secreta_estudi_vance_2026"#cifrar es la contraseña secret key

#nombre del archivo que guarda las visitas
ARCHIVO_EXCEL = "visitas.xlsx"
#registra una visita en exel
def registrar_visita():
    #crea el archivo si no existe
    if not os.path.exists(ARCHIVO_EXCEL):
        libro = Workbook()
        hoja = libro.active
        hoja.title = "Visitas"
        #encabezados del excel
        hoja.append([
            "Número de visita",
            "Fecha",
            "Hora"
        ])
        libro.save(ARCHIVO_EXCEL)
    #se abre el archivo excel y se selecciona una hoja
    libro = load_workbook(ARCHIVO_EXCEL)
    hoja = libro["Visitas"]
    numero_visita = hoja.max_row
     #se obtiene la fecha y la hora
    ahora = datetime.now()
    fecha = ahora.strftime("%d/%m/%Y")
    hora = ahora.strftime("%H:%M:%S")
     #se guardan los datos de la visita
    hoja.append([numero_visita, fecha, hora])
    libro.save(ARCHIVO_EXCEL)
    #dice el numero de visitas
    return numero_visita


# ==================== INICIO DE SESIÓN ===================
#muestra  la pagina principla
@app.route("/")
def index():
    #muestra el formulario si es que el usuario ya esta registrado
    if "numero_control" not in session:
        return render_template("sesion.html")
    #muestra el usuario y registra la  visita
    total_visitas = registrar_visita()
    return render_template(
        "Index.html",
        total_visitas=total_visitas,
        nombre_usuario=session.get("nombre", "")
    )
# ===========================================================

#dice el numero de visitas
@app.route("/contador")
def contador():
    #si no hay no marca nada se queda en 0
    if not os.path.exists(ARCHIVO_EXCEL):
        total = 0
        #cuenta las visitas mostrandolas 
    else:
        libro = load_workbook(ARCHIVO_EXCEL)
        hoja = libro["Visitas"]
        total = hoja.max_row - 1
        #devuelve el total en json que guarda los datos
    return jsonify({"visitas": total})

#nombre del archivo que guarda los registros de los alumnos
ARCHIVO_ALUMNOS = "alumnos.xlsx"


# ==================== VERIFICAR USUARIO YA REGISTRADO ====================
#se comprueba si algun alumno ya esta registrado
@app.route("/verificar_usuario", methods=["GET", "POST"])#get  para pedir datos,post para enviar datos
def verificar_usuario():
    #verfica si se envariaron datos
    if request.method == "POST":
        #pide el numero de control  para ver si ya esta registrado
        numero = request.form.get("numero", "").strip()
        #busca a el alumno si existe en el archivo
        if os.path.exists(ARCHIVO_ALUMNOS):
            datos = pd.read_excel(ARCHIVO_ALUMNOS)
            #revisa los alumnos registrados
            for i in range(len(datos)):#len cuenta cuantos elementos existen
                #compara los numeros de control
                if str(datos.loc[i, "Numero de control"]) == numero:
                    #se ve si los datos estan guardados
                    nombre_guardado = datos.loc[i, "Nombre"]
                    session["numero_control"] = numero
                    session["nombre"] = str(nombre_guardado)
                    #si el alumno esta registrado te manda mensaje de bienvenida
                    return render_template("sesion.html", mensaje=" Bienvenid@ de nuevo, " + str(nombre_guardado) + "!")
                #manda un mensaje si es que el alumno no existe o no esta registrado
            return render_template("sesion.html", mensaje=" Este número no está registrado, llena el formulario para ingresar.")
        #verifica el usuario
    return render_template("verificar.html")


# ==================== REGISTRAR NUEVO USUARIO ====================
#si el alumno es nuevo se debe registra
@app.route("/registrar", methods=["POST"])
def registrar():
    numero = request.form["numero"] #requiere numero de control
    nombre = request.form["nombre"] #requiere nombre
    edad = request.form["edad"] #requiere edad
    correo = request.form["correo"] #requiere correo
    grupo = request.form["grupo"] #requiere grupo

    errores = []
    #comprueba que el numero de control solo tenga numeros
    for n in numero:
        if n < "0" or n > "9":
            errores.append("El número de control solo lleva números")
            break
    #compruba que el nombre solo tenga letras y espacios
    for letra in nombre:
        if not (("a" <= letra <= "z") or ("A" <= letra <= "Z") or letra == " "):
            errores.append("El nombre solo lleva letras y espacios")
            break
    #comprueba que el grupo solo tenga numeros
    for g in grupo:
        if g < "0" or g > "9":
            errores.append("El grupo solo lleva números")
            break
    #comprueba que el correo tenga el @
    tiene_arroba = False
    for c in correo:
        if c == "@":
            tiene_arroba = True
            break
    if not tiene_arroba:
        errores.append("El correo debe tener el @")

    # =============================================
    #  VERIFICAR SI EL NÚMERO YA EXISTE
    # =============================================
    if os.path.exists(ARCHIVO_ALUMNOS):
        datos = pd.read_excel(ARCHIVO_ALUMNOS)
        for i in range(len(datos)):
            if str(datos.loc[i, "Numero de control"]) == numero:
                # Si ya existe, mostramos mensaje de error
                return render_template(
                    "sesion.html",
                    mensaje=f"El número de control {numero} ya está registrado. Intenta con otro o solo ve a al boton de ya estoy registrad@."
                )
    # FIN DE LA VERIFICACIÓN
    # =============================================

    #muestra los error encontrados
    if len(errores) > 0:
        mensaje = ""
        for e in errores:
            mensaje = mensaje + e + "<br>"
        return render_template("sesion.html", mensaje=mensaje)

    # Registrar y organiza los datos del alumno 
    nuevo_alumno = {
        "Numero de control": numero,
        "Nombre": nombre,
        "Edad": edad,
        "Correo": correo,
        "Grupo": grupo
    }
    #agrega al archivo a el alumno nuevo
    if os.path.exists(ARCHIVO_ALUMNOS):
        datos = pd.read_excel(ARCHIVO_ALUMNOS)
        df_nuevo = pd.DataFrame([nuevo_alumno])
        datos = pd.concat([datos, df_nuevo], ignore_index=True)
    else:
        datos = pd.DataFrame([nuevo_alumno])
    #guarda los datos en exel
    datos.to_excel(ARCHIVO_ALUMNOS, index=False)

    #se inicia la secion de alumno nuevo para que se quede guardado 
    session["numero_control"] = numero
    session["nombre"] = nombre
    #muestra que el registro fue exitoso y te da acceso a la pagina web 
    return render_template(
        "sesion.html",
        mensaje="✅ Alumno registrado correctamente. ¡Bienvenido, " + nombre + "!"
    )


#muestra la ruta de matematicas que te lleva de la pagina principla a ella
@app.route("/matematicas")
def matematicas():
    return render_template("matematicas.html")


# ==================== Actividades de matemáticas ====================

# Actividad: Ecuaciones de Primer Grado
@app.route("/actividad_primer_grado", methods=["GET", "POST"])
def actividad_primer_grado():

    #aqui se compruevueva si se enviaron las respuestas  y los aciertos
    if request.method == "POST":
        aciertos = 0
        total = 2

#se obtiene las respuestas
        p1 = request.form.get("p1", "").strip()
        p2 = request.form.get("p2", "").strip()

#comprueba si son las correctas
        r1 = "5"
        r2 = "10"

#se comparan las respuestas y da la respuesta correcta si esque fue incorrecta
        respuestas = {}#diccionario para guardar datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

#cuenta los aciertos obtenidos
        if p1 == r1:
            aciertos += 1
        if p2 == r2:
            aciertos += 1

#calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

#muestra un mensaje segun la calificacion
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."              
        else:
            mensaje = " No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra respuestas y calificacion
        return render_template(
            "matematicas.html",
            act1=respuestas,
            nota1=nota,
            mensaje=mensaje,
            mostrar_resultado="resultado-primer-grado"
        )

    return render_template("matematicas.html")


# Actividad: Ecuaciones de Segundo Grado
@app.route("/actividad_segundo_grado", methods=["GET", "POST"])
def actividad_segundo_grado():

    #aqui se compruevueva si se enviaron las respuestas  y los aciertos
    if request.method == "POST":
        aciertos = 0
        total = 2

#se obtiene las respuestas
        p1 = request.form.get("p1", "").strip()
        p2 = request.form.get("p2", "").strip()

#comprueba si son las correctas
        r1 = "-2"
        r2 = "5"

#se comparan las respuestas y da la respuesta correcta si esque fue incorrecta
        respuestas = {}#diccionario para guardar datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

#cuenta los aciertos obtenidos
        if p1 == r1:
            aciertos += 1
        if p2 == r2:
            aciertos += 1

#calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

#muestra un mensaje segun la calificacion
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."              
        else:
            mensaje = " No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra respuestas y calificacion
        return render_template(
            "matematicas.html",
            act2=respuestas,
            nota2=nota,
            mensaje=mensaje,
            mostrar_resultado="resultado-segundo-grado"
        )

    return render_template("matematicas.html")


# Actividad: Ecuaciones de Tercer Grado
@app.route("/actividad_tercer_grado", methods=["GET", "POST"])
def actividad_tercer_grado():

    #aqui se compruevueva si se enviaron las respuestas  y los aciertos
    if request.method == "POST":
        aciertos = 0
        total = 2

#se obtiene las respuestas
        p1 = request.form.get("p1", "").strip()
        p2 = request.form.get("p2", "").strip()

#comprueba si son las correctas
        r1 = "1"
        r2 = "4"

#se comparan las respuestas y da la respuesta correcta si esque fue incorrecta
        respuestas = {}#diccionario para guardar datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

#cuenta los aciertos obtenidos
        if p1 == r1:
            aciertos += 1
        if p2 == r2:
            aciertos += 1

#calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

#muestra un mensaje segun la calificacion
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."               
        else:
            mensaje = " No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra respuestas y calificacion
        return render_template(
            "matematicas.html",
            act3=respuestas,
            nota3=nota,
            mensaje=mensaje,
            mostrar_resultado="resultado-tercer-grado"
        )

    return render_template("matematicas.html")


#muestra la pagina  de lengua y comunicacion 
@app.route("/lenguaycomunicacion")
def lenguaycomunicacion():
    return render_template("lenguaycomunicacion.html")

# ====== Actividades de lengua y comunicscion ======

# Actividad 1: Tipos de textos
@app.route("/actividad_tipos_textos", methods=["GET", "POST"])
def actividad_tipos_textos():

    #comprueba si se enviaron respuestas
    if request.method == "POST":
        aciertos = 0
        total = 2

#se obtiene las respuestas
        p1 = request.form.get("p1", "")
        p2 = request.form.get("p2", "")

#define las respuestas correctas
        r1 = "c"
        r2 = "b"

#compara respuestas
        respuestas = {}#diccionario para almacenar los datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

#cuenta los aciertos
        if p1 == r1:
            aciertos += 1
        if p2 == r2:
            aciertos += 1

#calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

# da un mensaje segun el resultado
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."
        else:
            mensaje = "No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra las respuestas y la calificacion
        return render_template(
            "lenguaycomunicacion.html",
            act1=respuestas,
            nota1=nota,
            mensaje=mensaje,
            mostrar_resultado="resultado-tipos-textos"
        )

    return render_template("lenguaycomunicacion.html", act1=None)

# Actividad 2: Lenguaje y Gramática
@app.route("/actividad_lenguaje_gramatica", methods=["GET", "POST"])
def actividad_lenguaje_gramatica():

    #comprueba si se enviaron respuestas
    if request.method == "POST":
        aciertos = 0
        total = 2

#se obtiene las respuestas
        p1 = request.form.get("p1", "")
        p2 = request.form.get("p2", "")

#define las respuestas correctas
        r1 = "b"
        r2 = "a"

        #compara respuestas
        respuestas = {}#diccionario para almacenar los datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

#cuenta los aciertos
        if p1 == r1:
            aciertos += 1

        if p2 == r2:
            aciertos += 1
#calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

# da un mensaje segun el resultado
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."
        else:
            mensaje = "No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra las respuestas y la calificacion
        return render_template(
            "lenguaycomunicacion.html",
            act2=respuestas,
            nota2=nota,
            mensaje=mensaje,
            mostrar_resultado="resultado-lenguaje-gramatica"
        )

    return render_template("lenguaycomunicacion.html", act2=None)

# Actividad 3: Argumentación
@app.route("/actividad_argumentacion", methods=["GET", "POST"])
def actividad_argumentacion():

    #comprueba si se enviaron respuestas
    if request.method == "POST":
        aciertos = 0
        total = 2

#se obtiene las respuestas
        p1 = request.form.get("p1", "")
        p2 = request.form.get("p2", "")

#define las respuestas correctas
        r1 = "c"
        r2 = "b"

#compara respuestas
        respuestas = {}#diccionario para almacenar los datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

#cuenta los aciertos
        if p1 == r1:
            aciertos += 1
        if p2 == r2:
            aciertos += 1

#calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

# da un mensaje segun el resultado
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."
        else:
            mensaje = "No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra las respuestas y la calificacion
        return render_template(
            "lenguaycomunicacion.html",
            act3=respuestas,
            nota3=nota,
            mensaje=mensaje,
            mostrar_resultado="resultado-argumentacion"
        )

    return render_template("lenguaycomunicacion.html", act3=None)



#muestra la pagina oh la ruta de filosofia
@app.route("/filosofia")
def filosofia():
    return render_template("filosofia.html")

# ====== Actividades de filosofia ======
# Actividad 1: ¿Qué es la filosofía?
@app.route("/actividad_quees_filosofia", methods=["GET", "POST"])
def actividad_quees_filosofia():

    #comprueba si se enviaron respuestas
    if request.method == "POST":
        aciertos = 0
        total = 2

        #se obtienen las resouestas 
        p1 = request.form.get("p1", "")
        p2 = request.form.get("p2", "")

        #define las respuestas correctas
        r1 = "b"  # Amor a la sabiduría
        r2 = "a"  # Tales de Mileto

        #compara las respuetas si es correto o incorrecto
        respuestas = {}#diccionario para almacenar los datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

        #cuenta los aciertos
        if p1 == r1: aciertos += 1
        if p2 == r2: aciertos += 1

        #calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

#da un mensaje segun el resultado
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."
                            
        else:
            mensaje = " No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra los resultados
        return render_template(
    "filosofia.html",
    act1=respuestas,
    nota1=nota,
    mensaje=mensaje,
    mostrar_resultado="resultado-filosofia-1"
)
    return render_template("filosofia.html", act1=None)


# Actividad 2: Ramas de la filosofía
@app.route("/actividad_ramas_filosofia", methods=["GET", "POST"])
def actividad_ramas_filosofia():

    #comprueba si se enviaron respuestas
    if request.method == "POST":
        aciertos = 0
        total = 2

     #se obtienen las respuestas 
        p1 = request.form.get("p1", "")
        p2 = request.form.get("p2", "")

     #define las respuestas correctas
        r1 = "c"  # Ética
        r2 = "b"  # Lógica

#compara las respuetas si es correto o incorrecto
        respuestas = {}#diccionario para almacenar los datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

         #cuenta los aciertos
        if p1 == r1: aciertos += 1
        if p2 == r2: aciertos += 1
        #calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

#da un mensaje segun el resultado
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."                 
        else:
            mensaje = " No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra los resultados
        return render_template(
    "filosofia.html",
    act2=respuestas,
    nota2=nota,
    mensaje=mensaje,
    mostrar_resultado="resultado-filosofia-2"
)
    return render_template("filosofia.html", act2=None)


# Actividad 3: Los filósofos
@app.route("/actividad_filosofos", methods=["GET", "POST"])
def actividad_filosofos():

    #comprueba si se enviaron respuestas
    if request.method == "POST":
        aciertos = 0
        total = 2

     #se obtienen las respuestas 
        p1 = request.form.get("p1", "")
        p2 = request.form.get("p2", "")

     #define las respuestas correctas
        r1 = "a"  # Sócrates
        r2 = "c"  # Platón

#compara las respuetas si es correto o incorrecto
        respuestas = {}#diccionario para almacenar los datos
        respuestas["p1"] = (p1, " Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

     #cuenta los aciertos
        if p1 == r1: aciertos += 1
        if p2 == r2: aciertos += 1
        #calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)


#da un mensaje segun el resultado
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."              
        else:
            mensaje = " No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra los resultados
        return render_template(
    "filosofia.html",
    act3=respuestas,
    nota3=nota,
    mensaje=mensaje,
    mostrar_resultado="resultado-filosofia-3"
)
    return render_template("filosofia.html", act3=None)

#muestra la ruta de ciencias naturales
@app.route("/cienciasnaturales")
def cienciasnaturales():
    return render_template("cienciasnaturales.html")

# ====== Actividades de ciencias naturales======
# Actividad 1: ¿Qué son las Ciencias Naturales?
@app.route("/actividad_quees_ciencias", methods=["GET", "POST"])
def actividad_quees_ciencias():

#comprueba si se enviaron las respuestas
    if request.method == "POST":
        aciertos = 0
        total = 2

#se obtienen las respuestas
        p1 = request.form.get("p1", "")
        p2 = request.form.get("p2", "")

#define las respuestas correctas
        r1 = "b"  # La naturaleza
        r2 = "c"  # Observación y experimentación

#compara las respuestas
        respuestas = {}#diccionario para almacenar los datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

#cuenta los aciertos
        if p1 == r1: aciertos += 1
        if p2 == r2: aciertos += 1
        
        #calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

    #da un mensaje segun el resultado
        if aciertos == 2:
             mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."
        else:
              mensaje = " No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra los resultados 
        return render_template(
    "cienciasnaturales.html",
    act1=respuestas,
    nota1=nota,
    mensaje=mensaje,
    mostrar_resultado="resultado-ciencias-1"
    
)
    return render_template("cienciasnaturales.html", act1=None)


# Actividad 2: Ciclo del Agua
@app.route("/actividad_ciclo_agua", methods=["GET", "POST"])
def actividad_ciclo_agua():

#comprueba si se enviaron las respuestas
    if request.method == "POST":
        aciertos = 0
        total = 2
        p1 = request.form.get("p1", "")
        p2 = request.form.get("p2", "")

#define las respuestas correctas
        r1 = "a"  # Evaporación
        r2 = "b"  # Precipitación

#compara las respuestas
        respuestas = {}#diccionario para almacenar los datos
        respuestas["p1"] = (p1, " Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

    #cuenta los aciertos
        if p1 == r1: aciertos += 1
        if p2 == r2: aciertos += 1

        #calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

  #da un mensaje segun el resultado
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."     
        else:
            mensaje = " No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra los resultados 
        return render_template(
    "cienciasnaturales.html",
    act2=respuestas,
    nota2=nota,
    mensaje=mensaje,
    mostrar_resultado="resultado-ciencias-2"
)
    return render_template("cienciasnaturales.html", act2=None)


# Actividad 3: Ciclo del Fósforo
@app.route("/actividad_ciclo_fosforo", methods=["GET", "POST"])
def actividad_ciclo_fosforo():

#comprueba si se enviaron las respuestas
    if request.method == "POST":
        aciertos = 0
        total = 2
        p1 = request.form.get("p1", "")
        p2 = request.form.get("p2", "")

#define las respuestas correctas
        r1 = "c" 
        r2 = "a"  

#compara las respuestas
        respuestas = {}#diccionario para almacenar los datos
        respuestas["p1"] = (p1, "Correcto" if p1 == r1 else f"Incorrecto. Respuesta: {r1}")
        respuestas["p2"] = (p2, "Correcto" if p2 == r2 else f"Incorrecto. Respuesta: {r2}")

#cuenta los aciertos
        if p1 == r1: aciertos += 1
        if p2 == r2: aciertos += 1

        #calcula la calificacion con int = numeros enteros
        nota = int((aciertos / total) * 100)

  #da un mensaje segun el resultado
        if aciertos == 2:
            mensaje = "¡Felicidades, vaya que has aprendido! Sigue así, no te rindas."          
        else:
            mensaje = " No te preocupes, tú puedes mejorar, solo no dejes de practicar."

#muestra los resultados 
        return render_template(
    "cienciasnaturales.html",
    act3=respuestas,
    nota3=nota,
    mensaje=mensaje,
    mostrar_resultado="resultado-ciencias-3"
)
    return render_template("cienciasnaturales.html", act3=None)

#muestra la pagina de sesion
@app.route("/sesion")
def sesion():
    return render_template("sesion.html")

#terminacion para ejecutar el archivo
if __name__ == "__main__":
    app.run(debug=True)
