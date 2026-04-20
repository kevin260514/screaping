# Importamos todas las librerias necesarias
# instaloader  -> para conectarnos a Instagram y extraer datos
# pandas       -> para guardar datos en Excel
# matplotlib   -> para crear graficas
# time         -> para hacer pausas y no ser bloqueados
# os           -> para crear carpetas en el computador
import instaloader, pandas as pd, matplotlib.pyplot as plt, time, os

# ================================================
#  SCRAPING INSTAGRAM - koala60467
# ================================================


# ------------------------------------------------
# FUNCION 1: AUTENTICACION
# Se conecta a Instagram usando cookies del navegador
# Las cookies son mas seguras que usar usuario/contraseña
# Como obtenerlas: F12 -> Application -> Cookies -> instagram.com
# ------------------------------------------------
def autenticar():
    # Creamos el objeto principal de instaloader con quiet=True
    # quiet=True significa que no muestra mensajes internos de la libreria
    loader = instaloader.Instaloader(quiet=True)

    # Cargamos la sesion usando las 3 cookies que pedimos al usuario
    # input() pausa el programa y espera que el usuario escriba algo
    # .strip() elimina espacios en blanco al inicio y al final
    loader.load_session("koala60467", {
        "sessionid":  input("🔑 sessionid:  ").strip(),
        "csrftoken":  input("🔑 csrftoken:  ").strip(),
        "ds_user_id": input("🔑 ds_user_id: ").strip()
    })

    # Verificamos si las cookies son validas con test_login()
    # Si retorna True -> sesion valida, retornamos el loader
    # Si retorna False -> cookies incorrectas, retornamos None
    if loader.test_login():
        print("✅ Autenticado como: @koala60467")
        return loader  # Retornamos el loader para usarlo en otras funciones

    print("❌ Cookies inválidas")
    return None  # Retornamos None para indicar que fallo la autenticacion


# ------------------------------------------------
# FUNCION 2: SCRAPING DEL PERFIL Y POSTS
# Obtiene informacion del perfil y sus ultimas publicaciones
# loader   -> objeto de conexion de instaloader
# objetivo -> nombre del usuario a scrapear
# cantidad -> cuantos posts queremos obtener (default 5)
# ------------------------------------------------
def scrapear(loader, objetivo, cantidad=5):
    # Obtenemos el perfil completo del usuario objetivo
    # from_username busca el perfil por su nombre de usuario
    perfil = instaloader.Profile.from_username(loader.context, objetivo)

    # Mostramos un resumen del perfil en una sola linea
    # :, formatea los numeros con comas (ej: 1,000,000)
    print(f"\n👤 @{perfil.username} | 👥 {perfil.followers:,} seguidores | 📸 {perfil.mediacount:,} posts")

    # Lista vacia donde guardaremos los datos de cada post
    posts = []

    # Recorremos los posts del perfil con enumerate para tener el indice
    # enumerate() nos da (indice, elemento) en cada iteracion
    for i, post in enumerate(perfil.get_posts()):
        if i >= cantidad: break  # Paramos cuando llegamos a la cantidad deseada

        # Guardamos los datos de cada post en un diccionario
        posts.append({
            "Fecha": post.date_utc.strftime('%d/%m/%Y'),  # Formateamos la fecha
            "Likes": post.likes,
            "Comentarios": post.comments,
            "Tipo":  "Video" if post.is_video else "Foto",  # Operador ternario
            "URL":   f"instagram.com/p/{post.shortcode}/"   # URL del post
        })
        print(f"   📌 Post {i+1}: {post.likes:,} likes")

    # Retornamos el perfil y la lista de posts para usarlos en otras funciones
    return perfil, posts


# ------------------------------------------------
# FUNCION 3: GUARDAR EN EXCEL
# Crea un archivo .xlsx con 2 hojas:
# Hoja 1 "Perfil" -> datos generales del usuario
# Hoja 2 "Posts"  -> datos de cada publicacion
# ------------------------------------------------
def guardar_excel(perfil, posts):
    # ExcelWriter nos permite crear un Excel con multiples hojas
    # engine="openpyxl" es la libreria que escribe el archivo
    # with -> cierra automaticamente el archivo al terminar
    with pd.ExcelWriter(f"{perfil.username}.xlsx", engine="openpyxl") as w:

        # Hoja 1: creamos un DataFrame con los datos del perfil
        # DataFrame es como una tabla de datos en pandas
        # Lo convertimos a lista con [] para que tenga formato de fila
        pd.DataFrame([{
            "Usuario":    perfil.username,
            "Seguidores": perfil.followers,
            "Siguiendo":  perfil.followees,
            "Posts":      perfil.mediacount
        }]).to_excel(w, sheet_name="Perfil", index=False)  # index=False no muestra el numero de fila

        # Hoja 2: convertimos la lista de posts a DataFrame y la guardamos
        pd.DataFrame(posts).to_excel(w, sheet_name="Posts", index=False)

    print(f"✅ Excel guardado: {perfil.username}.xlsx")


# ------------------------------------------------
# FUNCION 4: DESCARGAR IMAGENES
# Descarga fotos de los posts en una carpeta local
# Solo descarga fotos, los videos los omite
# ------------------------------------------------
def descargar_imagenes(loader, perfil, cantidad=3):
    # Creamos una carpeta con el nombre del usuario
    # exist_ok=True evita error si la carpeta ya existe
    carpeta = f"fotos_{perfil.username}"
    os.makedirs(carpeta, exist_ok=True)

    contador = 0  # Contamos cuantas imagenes hemos descargado

    for post in perfil.get_posts():
        if contador >= cantidad: break  # Paramos al llegar a la cantidad

        # Solo descargamos si el post es una foto, no un video
        if not post.is_video:
            try:
                # download_post descarga la imagen en la carpeta indicada
                loader.download_post(post, target=carpeta)
                contador += 1
                print(f"   ✅ Imagen {contador} descargada")
            except Exception as e:
                # Si hay error continuamos con el siguiente post
                print(f"   ⚠️ Error: {e}")

    print(f"📁 Imágenes en: {carpeta}/")


# ------------------------------------------------
# FUNCION 5: SEGUIDORES Y SEGUIDOS
# Extrae y guarda en Excel por bloques de 500
# Guarda cada 500 para no perder datos si Instagram bloquea
# Pausa 1 segundo entre cada usuario para evitar bloqueos
# ------------------------------------------------
def obtener_seguidores(perfil):
    # Iteramos sobre una lista de tuplas con (nombre, funcion)
    # Esto evita repetir codigo para seguidores y seguidos
    for tipo, lista_fn in [("Seguidores", perfil.get_followers),
                            ("Seguidos",   perfil.get_followees)]:

        datos, contador = [], 0  # Lista vacia y contador en 0
        print(f"\n{'👥' if tipo == 'Seguidores' else '➡️ '} Obteniendo {tipo}...")

        try:
            for u in lista_fn():  # Recorremos cada usuario
                datos.append({"Usuario": u.username})  # Guardamos el username
                contador += 1

                # Mostramos progreso cada 100 usuarios
                if contador % 100 == 0:
                    print(f"   ✅ {contador} {tipo}...")

                # Guardado parcial cada 500 para no perder datos
                # si Instagram nos bloquea a mitad del proceso
                if contador % 500 == 0:
                    pd.DataFrame(datos).to_excel(f"{perfil.username}_{tipo}.xlsx", index=False)
                    print(f"   💾 Guardado parcial: {contador}")

                # Pausa de 1 segundo para simular comportamiento humano
                # y evitar que Instagram detecte el scraping
                time.sleep(1)

        except Exception as e:
            # Si Instagram bloquea, guardamos lo que tenemos hasta ahora
            print(f"   ⚠️ Instagram interrumpió: {e}")

        # Guardado final con todos los datos obtenidos
        pd.DataFrame(datos).to_excel(f"{perfil.username}_{tipo}.xlsx", index=False)
        print(f"✅ {tipo} guardados: {contador} -> {perfil.username}_{tipo}.xlsx")


# ------------------------------------------------
# FUNCION 6: GRAFICAS
# Crea 2 graficas de barras lado a lado:
# Grafica 1 -> Likes por publicacion
# Grafica 2 -> Comentarios por publicacion
# ------------------------------------------------
def graficas(perfil, posts):
    # Extraemos las fechas de cada post usando list comprehension
    # List comprehension es una forma corta de crear listas con un for
    fechas = [p["Fecha"] for p in posts]

    # Creamos 2 graficas lado a lado con subplots
    # 1, 2 significa 1 fila y 2 columnas de graficas
    # figsize=(12, 5) es el tamaño en pulgadas
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5))
    fig.suptitle(f"@{perfil.username}", fontsize=14, fontweight="bold")

    # Grafica 1: barras rojas con los likes
    ax1.bar(fechas, [p["Likes"] for p in posts], color="#E1306C")
    ax1.set_title("❤️ Likes")
    ax1.tick_params(axis="x", rotation=45)  # Rotamos fechas para que se lean bien

    # Grafica 2: barras azules con los comentarios
    ax2.bar(fechas, [p["Comentarios"] for p in posts], color="#405DE6")
    ax2.set_title("💬 Comentarios")
    ax2.tick_params(axis="x", rotation=45)

    plt.tight_layout()  # Ajusta el espacio entre graficas automaticamente
    plt.savefig(f"{perfil.username}_grafica.png", dpi=150)  # Guarda como imagen
    plt.show()  # Muestra la grafica en pantalla
    print(f"✅ Gráfica guardada: {perfil.username}_grafica.png")


# ================================================
#  PROGRAMA PRINCIPAL
#  Aqui se ejecuta todo el programa en orden
# ================================================
def main():
    print("=" * 40)
    print("  SCRAPING INSTAGRAM - koala60467")
    print("=" * 40)

    # Paso 1: Autenticamos y verificamos que funciono
    loader = autenticar()
    if not loader: return  # Si fallo la autenticacion terminamos el programa

    # Paso 2: Pedimos el usuario a scrapear
    # replace("@", "") elimina el @ si el usuario lo escribe
    objetivo = input("\n🔍 Usuario a scrapear: ").strip().replace("@", "")

    # Paso 3: Obtenemos el perfil y los posts
    perfil, posts = scrapear(loader, objetivo)

    # Paso 4: Mostramos el menu de opciones
    print("\n1. Excel  2. Imágenes  3. Seguidores  4. Gráficas  5. Todo")
    opcion = input("Elige opción: ").strip()

    # Ejecutamos la funcion segun la opcion elegida
    # opcion in ["1", "5"] significa que ejecuta si eligio 1 o 5 (todo)
    if opcion in ["1", "5"]: guardar_excel(perfil, posts)
    if opcion in ["2", "5"]: descargar_imagenes(loader, perfil, int(input("¿Cuántas imágenes? (1-5): ") or 3))
    if opcion in ["3", "5"]: obtener_seguidores(perfil)
    if opcion in ["4", "5"]: graficas(perfil, posts)

    print(f"\n✅ ¡Listo! Usuario scrapeado: @{perfil.username}")


# Este bloque asegura que main() solo se ejecute
# cuando corremos el archivo directamente
# y no cuando lo importamos desde otro archivo
if __name__ == "__main__":
    main()