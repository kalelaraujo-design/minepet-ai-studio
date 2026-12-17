
import streamlit as st
from PIL import Image, ImageDraw, ImageFont, ImageFilter
import imageio_ffmpeg
import tempfile
import os
import math

st.set_page_config(
    page_title="Minepet AI Studio 3.0",
    page_icon="🎬",
    layout="centered"
)

W, H = 480, 854
FPS = 15
DURATION = 12
TOTAL = FPS * DURATION


def get_font(size):
    try:
        return ImageFont.truetype("DejaVuSans-Bold.ttf", size)
    except:
        return ImageFont.load_default()


# DESENHO DE BLOCOS COM VOLUME
def cube(draw, x, y, w, h, depth, front, side, top):
    draw.polygon([
        (x, y),
        (x + depth, y - depth),
        (x + w + depth, y - depth),
        (x + w, y)
    ], fill=top)

    draw.polygon([
        (x + w, y),
        (x + w + depth, y - depth),
        (x + w + depth, y + h - depth),
        (x + w, y + h)
    ], fill=side)

    draw.rectangle(
        (x, y, x + w, y + h),
        fill=front
    )


# CENÁRIO 1: FLORESTA
def forest(draw, t):
    draw.rectangle((0, 0, W, H), fill=(35, 85, 105))

    # Céu
    for y in range(450):
        c = int(45 + y * 0.10)
        draw.line((0, y, W, y), fill=(25, c, 105))

    # Sol
    draw.ellipse((320, 100, 410, 190), fill=(255, 215, 140))

    # Montanhas
    draw.polygon(
        [(0, 480), (100, 260), (220, 480)],
        fill=(55, 80, 95)
    )
    draw.polygon(
        [(180, 480), (350, 220), (500, 480)],
        fill=(65, 90, 100)
    )

    # Chão
    draw.rectangle((0, 470, W, H), fill=(45, 105, 65))

    # Árvores
    for x, height in [(20, 240), (115, 300), (390, 270), (455, 220)]:
        cube(
            draw, x + 22, 470 - height // 2,
            25, height // 2, 10,
            (100, 65, 40), (65, 45, 35), (130, 90, 55)
        )
        draw.polygon(
            [
                (x - 15, 470 - height),
                (x + 35, 470 - height - 90),
                (x + 85, 470 - height)
            ],
            fill=(35, 115, 65)
        )
        draw.polygon(
            [
                (x + 35, 470 - height - 90),
                (x + 85, 470 - height),
                (x + 35, 470 - height)
            ],
            fill=(25, 85, 50)
        )

    # Caminho
    draw.polygon(
        [(160, 470), (310, 470), (420, 854), (40, 854)],
        fill=(125, 100, 70)
    )


# CENÁRIO 2: RUÍNAS
def ruins(draw, t):
    draw.rectangle((0, 0, W, H), fill=(30, 35, 75))

    # Lua
    draw.ellipse((330, 95, 410, 175), fill=(230, 225, 190))

    # Estrelas
    for n in range(35):
        x = (n * 73 + 17) % W
        y = (n * 97 + 20) % 400
        draw.ellipse((x, y, x + 3, y + 3), fill="white")

    # Chão
    draw.rectangle((0, 490, W, H), fill=(55, 55, 75))

    # Paredes antigas
    cube(draw, 20, 350, 95, 180, 25,
         (105, 105, 130), (65, 65, 90), (145, 145, 160))

    cube(draw, 350, 390, 100, 150, 25,
         (100, 95, 125), (60, 55, 85), (140, 130, 160))

    # Portal
    draw.rectangle((175, 300, 305, 550), fill=(15, 25, 60))
    draw.rectangle((190, 315, 290, 550), fill=(60, 90, 170))
    draw.rectangle((205, 330, 275, 550), fill=(25, 35, 85))

    for y in range(320, 550, 35):
        draw.line((205, y, 275, y), fill=(95, 160, 255), width=2)


# CENÁRIO 3: CAVERNA MÁGICA
def cave(draw, t):
    draw.rectangle((0, 0, W, H), fill=(20, 15, 55))

    # Paredes
    draw.polygon(
        [(0, 0), (150, 100), (190, 350), (0, 500)],
        fill=(55, 35, 100)
    )
    draw.polygon(
        [(480, 0), (330, 100), (290, 350), (480, 500)],
        fill=(45, 30, 90)
    )

    # Cristais
    for x, y, color in [
        (65, 400, (80, 150, 255)),
        (400, 350, (155, 100, 255)),
        (110, 590, (100, 210, 255)),
        (380, 610, (120, 130, 255))
    ]:
        draw.polygon(
            [(x, y + 65), (x - 18, y), (x, y - 55), (x + 20, y)],
            fill=color
        )
        draw.line(
            (x, y - 55, x, y + 65),
            fill=(220, 240, 255),
            width=3
        )

    draw.rectangle((0, 680, W, H), fill=(30, 25, 65))


# CENÁRIO 4: MONTANHA
def mountain(draw, t):
    draw.rectangle((0, 0, W, H), fill=(35, 50, 105))

    # Céu do amanhecer
    for y in range(500):
        c = int(70 + y * 0.12)
        draw.line((0, y, W, y), fill=(c, 65, 120))

    draw.ellipse((300, 180, 400, 280), fill=(255, 205, 145))

    # Montanhas
    draw.polygon(
        [(0, 600), (130, 230), (260, 600)],
        fill=(75, 80, 120)
    )
    draw.polygon(
        [(160, 600), (350, 180), (540, 600)],
        fill=(100, 105, 145)
    )
    draw.polygon(
        [(350, 180), (310, 270), (390, 260)],
        fill=(220, 225, 235)
    )

    # Plataforma
    draw.polygon(
        [(0, 600), (480, 600), (480, 854), (0, 854)],
        fill=(65, 85, 85)
    )


# PERSONAGEM COM VOLUME
def character(draw, x, y, frame, action):
    walk = math.sin(frame * 0.35) * 15

    if action == "walk":
        leg_a = int(walk)
        leg_b = int(-walk)
    else:
        leg_a = 0
        leg_b = 0

    bob = int(math.sin(frame * 0.22) * 4)

    # Sombra
    draw.ellipse(
        (x - 48, y + 155, x + 65, y + 175),
        fill=(20, 25, 40)
    )

    # Pernas
    cube(draw, x - 26, y + 75 + bob,
         23, 70 + leg_a, 9,
         (35, 65, 160), (20, 40, 110), (80, 110, 200))

    cube(draw, x + 5, y + 75 + bob,
         23, 70 + leg_b, 9,
         (35, 65, 160), (20, 40, 110), (80, 110, 200))

    # Botas
    cube(draw, x - 31, y + 140 + bob + leg_a,
         29, 18, 8,
         (40, 35, 40), (20, 20, 25), (90, 80, 85))

    cube(draw, x + 1, y + 140 + bob + leg_b,
         29, 18, 8,
         (40, 35, 40), (20, 20, 25), (90, 80, 85))

    # Braços
    arm = int(math.sin(frame * 0.35) * 12)

    cube(draw, x - 47, y + 15 + bob + arm,
         19, 72, 7,
         (210, 150, 110), (150, 100, 75), (240, 190, 145))

    cube(draw, x + 32, y + 15 + bob - arm,
         19, 72, 7,
         (210, 150, 110), (150, 100, 75), (240, 190, 145))

    # Tronco
    cube(draw, x - 31, y + bob,
         65, 88, 13,
         (35, 115, 220), (20, 75, 160), (90, 170, 255))

    # Cabeça
    cube(draw, x - 29, y - 65 + bob,
         60, 65, 12,
         (225, 170, 125), (170, 115, 85), (255, 210, 165))

    # Cabelo
    draw.rectangle(
        (x - 29, y - 65 + bob, x + 31, y - 48 + bob),
        fill=(45, 30, 25)
    )

    # Olhos
    draw.rectangle(
        (x - 17, y - 35 + bob, x - 8, y - 25 + bob),
        fill=(15, 15, 25)
    )
    draw.rectangle(
        (x + 10, y - 35 + bob, x + 19, y - 25 + bob),
        fill=(15, 15, 25)
    )


# CRISTAL E EFEITOS
def magic_effect(draw, frame):
    center_x, center_y = 325, 555

    # Aura
    for size in [75, 55, 35]:
        draw.ellipse(
            (center_x-size, center_y-size,
             center_x+size, center_y+size),
            outline=(75, 170, 255),
            width=3
        )

    # Cristal
    draw.polygon(
        [(center_x, 470), (center_x+35, 540),
         (center_x, 615), (center_x-35, 540)],
        fill=(100, 210, 255)
    )

    draw.polygon(
        [(center_x, 470), (center_x, 615),
         (center_x+35, 540)],
        fill=(210, 250, 255)
    )

    # Partículas
    for n in range(30):
        angle = n * 2.4 + frame * 0.08
        radius = 85 + 15 * math.sin(frame * 0.1 + n)
        x = int(center_x + math.cos(angle) * radius)
        y = int(center_y + math.sin(angle) * radius)

        draw.ellipse((x-3, y-3, x+3, y+3),
                     fill=(160, 225, 255))


# CÂMERA
def camera(image, frame, scene):
    zoom = 1.0 + 0.12 * (frame / (FPS * 3))

    crop_w = int(W / zoom)
    crop_h = int(H / zoom)

    move_x = int(math.sin(frame * 0.035) * 9)
    left = max(0, min(W - crop_w, (W-crop_w)//2 + move_x))
    top = (H-crop_h)//2

    image = image.crop(
        (left, top, left+crop_w, top+crop_h)
    )

    return image.resize((W, H), Image.Resampling.LANCZOS)


# MONTAGEM DA CENA
def make_frame(frame, hero):
    scene = min(frame // (FPS * 3), 3)
    local = frame % (FPS * 3)

    image = Image.new("RGB", (W, H))
    draw = ImageDraw.Draw(image)

    backgrounds = [forest, ruins, cave, mountain]
    backgrounds[scene](draw, frame)

    if scene == 0:
        x = 100 + int(local * 2.0)
        character(draw, x, 545, frame, "walk")
        caption = f"{hero} explora uma floresta misteriosa."

    elif scene == 1:
        character(draw, 145, 545, frame, "walk")
        caption = f"{hero} encontra um portal antigo."

    elif scene == 2:
        character(draw, 130, 545, frame, "stand")
        magic_effect(draw, frame)
        caption = f"{hero} descobre uma energia misteriosa."

    else:
        character(draw, 205, 545, frame, "stand")
        magic_effect(draw, frame)
        caption = f"{hero} está pronto para sua aventura!"

    image = camera(image, local, scene)

    # Legenda
    draw = ImageDraw.Draw(image)
    draw.rectangle((10, 745, 470, 835), fill=(10, 13, 28))

    f = get_font(21)
    box = draw.textbbox((0, 0), caption, font=f)

    if box[2] > 440:
        caption = caption[:38] + "..."

    box = draw.textbbox((0, 0), caption, font=f)
    x = (W - (box[2]-box[0])) // 2

    draw.text(
        (x, 775), caption,
        font=f, fill="white",
        stroke_width=2, stroke_fill=(0, 0, 0)
    )

    return image


# INTERFACE
st.title("🎬 Minepet AI Studio 3.0")
st.subheader("Estúdio de animações cinematográficas")

st.write("Crie uma aventura em estilo blocado.")

idea = st.text_area(
    "Ideia da história",
    placeholder="Exemplo: Kael encontra um poder misterioso..."
)

hero = st.text_input("Protagonista", value="Kael")


if st.button("🚀 Gerar vídeo", type="primary"):
    if not idea.strip():
        st.warning("Digite uma ideia primeiro.")

    else:
        progress = st.progress(0)
        status = st.empty()

        with tempfile.NamedTemporaryFile(
            suffix=".mp4", delete=False
        ) as temp:
            video_path = temp.name

        writer = None

        try:
            writer = imageio_ffmpeg.write_frames(
                video_path,
                (W, H),
                pix_fmt_in="rgb24",
                pix_fmt_out="yuv420p",
                fps=FPS,
                codec="libx264",
                output_params=["-movflags", "+faststart"]
            )

            writer.send(None)

            for i in range(TOTAL):
                frame = make_frame(i, hero)
                writer.send(frame.tobytes())

                progress.progress((i+1)/TOTAL)
                status.write(
                    f"Renderizando cena {i//(FPS*3)+1} de 4..."
                )

            writer.close()
            writer = None

            with open(video_path, "rb") as f:
                video = f.read()

            st.success("Vídeo renderizado!")
            st.video(video)

            st.download_button(
                "⬇️ Baixar MP4",
                data=video,
                file_name="minepet_3.mp4",
                mime="video/mp4"
            )

        except Exception as e:
            st.error(f"Erro na renderização: {e}")

        finally:
            if writer is not None:
                writer.close()

            if os.path.exists(video_path):
                os.remove(video_path)
