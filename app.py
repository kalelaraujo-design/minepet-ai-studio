
import streamlit as st
from PIL import Image, ImageDraw, ImageFont
import imageio_ffmpeg
import tempfile
import os
import math

st.set_page_config(
    page_title="Minepet AI Studio",
    page_icon="🎬",
    layout="centered"
)

W, H = 480, 854
FPS = 15
DURATION = 8


def font(size):
    try:
        return ImageFont.truetype("DejaVuSans-Bold.ttf", size)
    except:
        return ImageFont.load_default()


def draw_text(draw, text, y, f, fill, max_width=420):
    words = text.split()
    lines = []
    line = ""

    for word in words:
        test = (line + " " + word).strip()

        if draw.textbbox((0, 0), test, font=f)[2] <= max_width:
            line = test
        else:
            lines.append(line)
            line = word

    if line:
        lines.append(line)

    for item in lines[:3]:
        box = draw.textbbox((0, 0), item, font=f)
        x = (W - (box[2] - box[0])) // 2

        draw.text(
            (x, y),
            item,
            font=f,
            fill=fill,
            stroke_width=2,
            stroke_fill=(20, 20, 35)
        )

        y += 35


def make_frame(i, idea, hero):
    im = Image.new("RGB", (W, H), (35, 43, 90))
    d = ImageDraw.Draw(im)

    # Céu
    for y in range(H):
        color = (
            int(30 + y * 0.035),
            int(40 + y * 0.025),
            int(95 + y * 0.045)
        )
        d.line((0, y, W, y), fill=color)

    # Estrelas
    for n in range(24):
        x = (n * 83 + 37) % W
        y = (n * 137 + 45) % 480
        d.ellipse((x, y, x + 3, y + 3), fill=(255, 255, 220))

    # Lua
    d.ellipse((350, 105, 420, 175), fill=(255, 230, 160))

    # Ilha flutuante
    d.ellipse((45, 590, 435, 735), fill=(60, 155, 90))
    d.polygon(
        [(55, 650), (425, 650), (335, 770), (145, 770)],
        fill=(105, 70, 55)
    )
    d.rectangle((45, 625, 435, 670), fill=(75, 175, 95))

    # Construções
    d.rectangle((65, 500, 145, 635), fill=(100, 115, 180))
    d.polygon(
        [(55, 500), (105, 445), (155, 500)],
        fill=(220, 95, 85)
    )

    d.rectangle((330, 520, 400, 635), fill=(130, 95, 175))
    d.polygon(
        [(320, 520), (365, 465), (410, 520)],
        fill=(230, 165, 80)
    )

    # Personagem
    bob = int(math.sin(i * 0.22) * 8)
    x = 240
    y = 510 + bob

    # Sombra
    d.ellipse(
        (x - 65, 675, x + 65, 700),
        fill=(35, 45, 55)
    )

    # Pernas
    d.rectangle(
        (x - 35, y + 95, x - 5, y + 175),
        fill=(40, 65, 145)
    )
    d.rectangle(
        (x + 5, y + 95, x + 35, y + 175),
        fill=(40, 65, 145)
    )

    # Sapatos
    d.rectangle(
        (x - 42, y + 160, x - 2, y + 180),
        fill=(35, 30, 40)
    )
    d.rectangle(
        (x + 2, y + 160, x + 42, y + 180),
        fill=(35, 30, 40)
    )

    # Corpo
    d.rectangle(
        (x - 48, y + 15, x + 48, y + 110),
        fill=(35, 125, 220)
    )
    d.rectangle(
        (x - 48, y + 15, x + 48, y + 30),
        fill=(80, 180, 255)
    )

    # Braços animados
    swing = int(math.sin(i * 0.35) * 12)

    d.rectangle(
        (x - 75, y + 25 + swing, x - 48, y + 100 + swing),
        fill=(220, 165, 115)
    )
    d.rectangle(
        (x + 48, y + 25 - swing, x + 75, y + 100 - swing),
        fill=(220, 165, 115)
    )

    # Cabeça
    d.rectangle(
        (x - 43, y - 65, x + 43, y + 20),
        fill=(225, 175, 125)
    )
    d.rectangle(
        (x - 43, y - 65, x + 43, y - 50),
        fill=(70, 45, 35)
    )

    # Olhos
    d.rectangle(
        (x - 23, y - 25, x - 12, y - 12),
        fill=(20, 20, 30)
    )
    d.rectangle(
        (x + 12, y - 25, x + 23, y - 12),
        fill=(20, 20, 30)
    )

    # Legenda
    d.rectangle(
        (15, 755, 465, 835),
        fill=(15, 18, 35)
    )

    caption = f"{hero} começa sua aventura!"

    draw_text(
        d,
        caption,
        780,
        font(21),
        (255, 255, 255),
        420
    )

    return im


st.title("🎬 Minepet AI Studio")
st.subheader("Seu estúdio de animações blocadas")

st.write("Crie um pequeno vídeo animado a partir da sua ideia.")

idea = st.text_area(
    "Ideia da história",
    placeholder="Exemplo: Um garoto descobre um poder secreto..."
)

hero = st.text_input(
    "Nome do protagonista",
    value="Kael"
)


if st.button("🚀 Gerar meu vídeo", type="primary"):

    if not idea.strip():
        st.warning("Escreva uma ideia para começar.")

    else:
        progress = st.progress(0)
        status = st.empty()

        with tempfile.NamedTemporaryFile(
            suffix=".mp4",
            delete=False
        ) as temp:
            video_path = temp.name

        writer = None

        try:
            # CONFIGURAÇÃO CORRIGIDA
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

            total = FPS * DURATION

            for i in range(total):

                frame = make_frame(i, idea, hero)

                writer.send(frame.tobytes())

                progress.progress((i + 1) / total)

                status.write(
                    f"Renderizando quadro {i + 1} de {total}..."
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
                file_name="minepet_video.mp4",
                mime="video/mp4"
            )

        except Exception as e:
            st.error(f"Não foi possível renderizar: {e}")

        finally:
            if writer is not None:
                writer.close()

            if os.path.exists(video_path):
                os.remove(video_path)
