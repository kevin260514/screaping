import asyncio, os, time
import pandas as pd
import matplotlib.pyplot as plt
from TikTokApi import TikTokApi

# ================================================
#  SCRAPING TIKTOK - koala60467
#  Librerias: TikTokApi, pandas, matplotlib
# ================================================


# ------------------------------------------------
# PASO 1: AUTENTICACION
# Usamos la cookie ms_token del navegador
# Como obtenerla: F12 -> Application -> Cookies -> tiktok.com
# Busca la cookie llamada "msToken"
# ------------------------------------------------
async def autenticar():
    ms_token = input("🔑 msToken: ").strip()

    # Creamos el objeto principal de TikTokApi
    # ms_tokens es una lista con tu token de sesion
    api = TikTokApi()
    await api.create_sessions(
        ms_tokens=[ms_token],
        num_sessions=1,        # Solo necesitamos 1 sesion
        sleep_after=3,         # Espera 3 segundos antes de continuar
        headless=False         # False = muestra el navegador (util para ver que pasa)
    )
    print("✅ Sesion iniciada en TikTok")
    return api


# ------------------------------------------------
# PASO 2: SCRAPING DEL PERFIL Y VIDEOS
# Obtiene informacion del perfil y sus ultimos videos
# ------------------------------------------------
async def scrapear(api, objetivo, cantidad=5):
    # Obtenemos el objeto del usuario por su username
    usuario = api.user(username=objetivo)

    # info() retorna toda la informacion del perfil
    info = await usuario.info()
    datos = info["userInfo"]

    # Extraemos los datos del perfil
    perfil = {
        "username":    datos["user"]["uniqueId"],
        "nombre":      datos["user"]["nickname"],
        "bio":         datos["user"]["signature"],
        "seguidores":  datos["stats"]["followerCount"],
        "siguiendo":   datos["stats"]["followingCount"],
        "likes":       datos["stats"]["heartCount"],
        "videos":      datos["stats"]["videoCount"],
    }

    # Mostramos resumen del perfil
    print(f"\n👤 @{perfil['username']} | 👥 {perfil['seguidores']:,} seguidores | 🎵 {perfil['videos']:,} videos")

    # Obtenemos los ultimos videos del perfil
    videos = []
    async for video in usuario.videos(count=cantidad):
        videos.append({
            "Fecha":       video.as_dict["createTime"],
            "Descripcion": video.as_dict.get("desc", "")[:80],
            "Likes":       video.as_dict["stats"]["diggCount"],
            "Comentarios": video.as_dict["stats"]["commentCount"],
            "Vistas":      video.as_dict["stats"]["playCount"],
            "Compartidos": video.as_dict["stats"]["shareCount"],
            "URL":         f"tiktok.com/@{objetivo}/video/{video.as_dict['id']}"
        })
        print(f"   🎵 Video {len(videos)}: {video.as_dict['stats']['playCount']:,} vistas")

    return perfil, videos


# ------------------------------------------------
# PASO 3: GUARDAR EN EXCEL
# Crea un Excel con 2 hojas: Perfil y Videos
# ------------------------------------------------
def guardar_excel(perfil, videos):
    archivo = f"{perfil['username']}_tiktok.xlsx"
    with pd.ExcelWriter(archivo, engine="openpyxl") as w:
        # Hoja 1: datos generales del perfil
        pd.DataFrame([perfil]).to_excel(w, sheet_name="Perfil", index=False)
        # Hoja 2: datos de cada video
        pd.DataFrame(videos).to_excel(w, sheet_name="Videos", index=False)
    print(f"✅ Excel guardado: {archivo}")


# ------------------------------------------------
# PASO 4: DESCARGAR VIDEOS
# Descarga los videos en una carpeta local
# ------------------------------------------------
async def descargar_videos(api, objetivo, cantidad=3):
    # Creamos carpeta con el nombre del usuario
    carpeta = f"videos_{objetivo}"
    os.makedirs(carpeta, exist_ok=True)

    usuario  = api.user(username=objetivo)
    contador = 0

    async for video in usuario.videos(count=cantidad):
        if contador >= cantidad: break
        try:
            # video_data retorna los bytes del video
            video_data = await video.bytes()
            ruta = f"{carpeta}/video_{contador+1}.mp4"

            # Escribimos los bytes en un archivo .mp4
            with open(ruta, "wb") as f:
                f.write(video_data)
            contador += 1
            print(f"   ✅ Video {contador} descargado")
        except Exception as e:
            print(f"   ⚠️ Error: {e}")

    print(f"📁 Videos guardados en: {carpeta}/")


# ------------------------------------------------
# PASO 5: GRAFICAS
# Crea graficas de vistas, likes y comentarios
# ------------------------------------------------
def graficas(perfil, videos):
    # Etiquetas cortas para el eje X
    etiquetas = [f"Video {i+1}" for i in range(len(videos))]

    # Creamos 3 graficas lado a lado
    fig, (ax1, ax2, ax3) = plt.subplots(1, 3, figsize=(15, 5))
    fig.suptitle(f"@{perfil['username']}", fontsize=14, fontweight="bold")

    # Grafica 1: Vistas (rojo)
    ax1.bar(etiquetas, [v["Vistas"] for v in videos], color="#FF0050")
    ax1.set_title("👀 Vistas"); ax1.tick_params(axis="x", rotation=45)

    # Grafica 2: Likes (rosado)
    ax2.bar(etiquetas, [v["Likes"] for v in videos], color="#FF4D6D")
    ax2.set_title("❤️ Likes"); ax2.tick_params(axis="x", rotation=45)

    # Grafica 3: Comentarios (negro estilo TikTok)
    ax3.bar(etiquetas, [v["Comentarios"] for v in videos], color="#161823")
    ax3.set_title("💬 Comentarios"); ax3.tick_params(axis="x", rotation=45)

    plt.tight_layout()
    plt.savefig(f"{perfil['username']}_tiktok_grafica.png", dpi=150)
    plt.show()
    print(f"✅ Gráfica guardada: {perfil['username']}_tiktok_grafica.png")


# ================================================
#  PROGRAMA PRINCIPAL
#  async def porque TikTokApi usa programacion asincrona
# ================================================
async def main():
    print("=" * 40)
    print("  SCRAPING TIKTOK - koala60467")
    print("=" * 40)
    print("\n📋 Como obtener msToken:")
    print("   1. Abre TikTok en Chrome")
    print("   2. F12 -> Application -> Cookies -> tiktok.com")
    print("   3. Busca y copia el valor de: msToken")
    print("-" * 40)

    # Paso 1: Autenticamos
    api = await autenticar()

    # Paso 2: Usuario objetivo
    objetivo = input("\n🔍 Usuario a scrapear: ").strip().replace("@", "")

    # Paso 3: Scrapeamos perfil y videos
    perfil, videos = await scrapear(api, objetivo)

    # Paso 4: Menu de opciones
    print("\n1. Excel  2. Videos  3. Gráficas  4. Todo")
    opcion = input("Elige opción: ").strip()

    if opcion in ["1", "4"]: guardar_excel(perfil, videos)
    if opcion in ["2", "4"]: await descargar_videos(api, objetivo, int(input("¿Cuántos videos? (1-5): ") or 3))
    if opcion in ["3", "4"]: graficas(perfil, videos)

    # Cerramos las sesiones al terminar
    await api.close_sessions()
    print(f"\n✅ ¡Listo! Usuario scrapeado: @{perfil['username']}")


# Ejecutamos el programa con asyncio.run()
# TikTokApi usa async/await por eso necesitamos asyncio
if __name__ == "__main__":
    asyncio.run(main())