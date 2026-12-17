
import streamlit as st
from PIL import Image, ImageDraw, ImageFont
import imageio_ffmpeg
import tempfile
import os
import math

# CONFIGURAÇÕES
st.set_page_config(
    page_title="Minepet AI Studio 2.0",
    page_icon="🎬",
    layout="centered"
)

W, H = 480, 854
FPS = 15
DURATION = 12
TOTAL_FRAMES = FPS * DURATION


# FONTES
def get_font(size):
    try:
        return ImageFont.truetype("DejaVuSans-Bold.ttf", size)
    except:
        return ImageFont.load_default()


# TEXTO COM CONTORNO
def draw_centered_text(draw, text, y, size=24):
    f = get_font(size)
    words = text.split()
    lines = []
    current = ""

    for word in words:
        test = (current + " " + word).strip()
        if draw.textbbox((0, 0), test, font=f)[2] < 430:
            current = test
        else:
            if current:
                lines.append(current)
            current = word

    if current:
        lines.append(current)

    for line in lines[:2]:
        box = draw.textbbox((0, 0), line, font=f)
        x = (W - (box[2] - box[0])) // 2
        draw.text(
            (x, y), line, font=f,
            fill="white",
            stroke_width=3,
            stroke_fill=(10, 12, 25)
        )
        y += 34


# FUNDO CINEMATOGRÁFICO
def draw_background(draw, scene, frame):
    colors = [
        ((15, 25, 65), (100, 100, 170)),
        ((25, 35, 80), (180, 115, 100)),
        ((30, 15, 75), (100, 65, 170)),
        ((15, 20, 55), (45, 90, 125))
    ]

    top, bottom = colors[scene]

    for y in range(H):
        p = y / H
        color = tuple(
            int(top[c] * (1 - p) + bottom[c] * p)
            for c in range(3)
        )
        draw.line((0, y, W, y), fill=color)

    # Estrelas
    for n in range(55):
        x = (n * 79 + 23) % W
        y = (n * 131 + 17) % 500
        glow = int(150 + 100 * abs(math.sin(frame * 0.04 + n)))
        draw.ellipse(
            (x, y, x + 3, y + 3),
            fill=(glow, glow, 255)
        )

    # Lua
    draw.ellipse((345, 90, 415, 160), fill=(255, 225, 175))
    draw.ellipse((365, 90, 425, 150), fill=top)


# ILHA E CASTELO
def draw_island(draw, frame):
    shift = int(math.sin(frame * 0.04) * 5)

    # Montanhas distantes
    draw.polygon(
        [(0, 570), (90, 420), (180, 570)],
        fill=(45, 55, 100)
    )
    draw.polygon(
        [(260, 570), (370, 390), (480, 570)],
        fill=(55, 55, 115)
    )

    # Ilha
    draw.ellipse(
        (25, 585 + shift, 455, 730 + shift),
        fill=(65, 150, 85)
    )
    draw.polygon(
        [
            (40, 655 + shift),
            (440, 655 + shift),
            (330, 800 + shift),
            (150, 800 + shift)
        ],
        fill=(95, 65, 55)
    )

    # Grama
    draw.rectangle(
        (35, 625 + shift, 445, 665 + shift),
        fill=(90, 185, 95)
    )

    # Castelo
    draw.rectangle((55, 480, 145, 640), fill=(110, 115, 155))
    draw.rectangle((85, 440, 120, 640), fill=(140, 140, 180))
    draw.polygon(
        [(45, 480), (100, 410), (155, 480)],
        fill=(180, 75, 75)
    )

    draw.rectangle((335, 500, 415, 640), fill=(120, 105, 155))
    draw.polygon(
        [(325, 500), (375, 435), (425, 500)],
        fill=(220, 155, 75)
    )

    # Janelas
    for x in [75, 115, 355, 390]:
        draw.rectangle(
            (x, 535, x + 13, 565),
            fill=(255, 220, 125)
        )


# PERSONAGEM BLOCADO
def draw_character(draw, x, y, frame, pose="walk"):
    bob = int(math.sin(frame * 0.22) * 5)

    # Sombra
    draw.ellipse(
        (x - 48, y + 155, x + 48, y + 175),
        fill=(35, 40, 55)
    )

    # Movimento das pernas
    movement = int(math.sin(frame * 0.35) * 13)

    if pose == "walk":
        leg1 = movement
        leg2 = -movement
    else:
        leg1 = 0
        leg2 = 0

    # Pernas
    draw.rectangle(
        (x - 25, y + 80 + bob, x - 4, y + 145 + bob + leg1),
        fill=(35, 55, 140)
    )
    draw.rectangle(
        (x + 4, y + 80 + bob, x + 25, y + 145 + bob + leg2),
        fill=(35, 55, 140)
    )

    # Botas
    draw.rectangle(
        (x - 30, y + 137 + bob + leg1, x - 2, y + 153 + bob + leg1),
        fill=(35, 30, 35)
    )
    draw.rectangle(
        (x + 2, y + 137 + bob + leg2, x + 30, y + 153 + bob + leg2),
        fill=(35, 30, 35)
    )

    # Braços
    arm = int(math.sin(frame * 0.3) * 12)

    draw.rectangle(
        (x - 43, y + 20 + bob + arm, x - 27, y + 90 + bob + arm),
        fill=(205, 145, 105)
    )
    draw.rectangle(
        (x + 27, y + 20 + bob - arm, x + 43, y + 90 + bob - arm),
        fill=(205, 145, 105)
    )

    # Corpo
    draw.rectangle(
        (x - 30, y + 5 + bob, x + 30, y + 95 + bob),
        fill=(35, 105, 205)
    )
    draw.rectangle(
        (x - 30, y + 5 + bob, x + 30, y + 18 + bob),
        fill=(80, 175, 255)
    )

    # Cabeça
    draw.rectangle(
        (x - 29, y - 58 + bob, x + 29, y + 8 + bob),
        fill=(225, 170, 125)
    )

    # Cabelo
    draw.rectangle(
        (x - 29, y - 58 + bob, x + 29, y - 43 + bob),
        fill=(45, 30, 25)
    )
    draw.rectangle(
        (x - 29, y - 43 + bob, x - 17, y - 30 + bob),
        fill=(45, 30, 25)
    )

    # Olhos
    draw.rectangle(
        (x - 17, y - 22 + bob, x - 9, y - 12 + bob),
        fill=(20, 20, 30)
    )
    draw.rectangle(
        (x + 9, y - 22 + bob, x + 17, y - 12 + bob),
        fill=(20, 20, 30)
    )


# CRISTAL MÁGICO
def draw_crystal(draw, frame):
    pulse = int(10 + 5 * math.sin(frame * 0.3))

    # Brilho
    for size in [55, 42, 30]:
        draw.ellipse(
            (
                300 - size - pulse // 2,
                570 - size - pulse // 2,
                300 + size + pulse // 2,
                570 + size + pulse // 2
            ),
            fill=(55, 55, 140)
        )

    # Cristal
    draw.polygon(
        [(300, 510), (330, 565), (300, 625), (270, 565)],
        fill=(100, 225, 255)
    )
    draw.polygon(
        [(300, 510), (300, 625), (330, 565)],
        fill=(210, 255, 255)
    )


# PARTÍCULAS MÁGICAS
def draw_particles(draw, frame):
    for n in range(28):
        angle = n * 2.4 + frame * 0.09
        radius = 35 + (n % 5) * 13
        x = int(300 + math.cos(angle) * radius)
        y = int(570 + math.sin(angle) * radius)

        size = 2 + n % 3

        draw.ellipse(
            (x - size, y - size, x + size, y + size),
            fill=(120, 230, 255)
        )


# EFEITO DE CÂMERA
def camera_effect(image, zoom):
    new_w = int(W / zoom)
    new_h = int(H / zoom)

    left = (W - new_w) // 2
    top = (H - new_h) // 2

    cropped = image.crop(
        (left, top, left + new_w, top + new_h)
    )

    return cropped.resize(
        (W, H),
        Image.Resampling.LANCZOS
    )


# CRIAÇÃO DAS CENAS
def make_frame(i, idea, hero):
    scene = min(i // (FPS * 3), 3)
    local_frame = i % (FPS * 3)

    image = Image.new("RGB", (W, H))
    draw = ImageDraw.Draw(image)

    draw_background(draw, scene, i)
    draw_island(draw, i)

    if scene == 0:
        x = 100 + int(local_frame * 2.2)
        draw_character(draw, x, 535, i, "walk")
        caption = f"{hero} chegou a uma ilha misteriosa."

    elif scene == 1:
        draw_character(draw, 205, 535, i, "walk")
        draw_crystal(draw, i)
        caption = f"{hero} encontrou algo brilhando."

    elif scene == 2:
        draw_character(draw, 205, 535, i, "stand")
        draw_crystal(draw, i)
        draw_particles(draw, i)
        caption = "Uma energia misteriosa despertou!"

    else:
        draw_character(draw, 205, 535, i, "stand")
        draw_crystal(draw, i)
        draw_particles(draw, i)
        caption = f"{hero} descobriu seu poder!"

    # Zoom progressivo
    zoom = 1.0 + 0.07 * (local_frame / (FPS * 3))
    image = camera_effect(image, zoom)

    # Legenda
    draw = ImageDraw.Draw(image)
    draw.rectangle((10, 745, 470, 835), fill=(10, 13, 30))
    draw_centered_text(draw, caption, 770, 22)

    return image


# INTERFACE
st.title("🎬 Minepet AI Studio 2.0")
st.subheader("Seu estúdio de animações blocadas")

st.write(
    "Transforme sua ideia em uma pequena aventura cinematográfica."
)

idea = st.text_area(
    "Ideia da história",
    placeholder="Exemplo: Kael encontra um poder misterioso..."
)

hero = st.text_input(
    "Nome do protagonista",
    value="Kael"
)


# RENDERIZAÇÃO
if st.button("🚀 Gerar meu vídeo", type="primary"):

    if not idea.strip():
        st.warning("Escreva uma ideia para começar.")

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

            for i in range(TOTAL_FRAMES):
                frame = make_frame(i, idea, hero)
                writer.send(frame.tobytes())

                progress.progress((i + 1) / TOTAL_FRAMES)
                status.write(
                    f"Renderizando cena {i // (FPS * 3) + 1} de 4..."
                )

            writer.close()
            writer = None

            with open(video_path, "rb") as f:
                video_bytes = f.read()

            st.success("Seu vídeo está pronto!")

            st.video(video_bytes)

            st.download_button(
                "⬇️ Baixar vídeo MP4",
                data=video_bytes,
                file_name="minepet_ai_studio_2.mp4",
                mime="video/mp4"
            )

        except Exception as e:
            st.error(f"Erro ao renderizar: {e}")

        finally:
            if writer is not None:
                writer.close()

            if os.path.exists(video_path):
                os.remove(video_path)
