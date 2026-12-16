import streamlit as st

st.set_page_config(
    page_title="Minepet AI Studio",
    page_icon="🎬",
    layout="wide"
)

st.title("🎬 Minepet AI Studio")
st.subheader("Seu universo de histórias começa aqui!")

st.write("Crie histórias de fantasia, aventura, ação e muito mais.")

st.divider()

ideia = st.text_area(
    "💡 Qual é a ideia da sua história?",
    placeholder="Conte aqui o que você imaginou..."
)

protagonista = st.text_input(
    "🦸 Nome do protagonista",
    placeholder="Exemplo: Kael"
)

genero = st.selectbox(
    "📚 Gênero da história",
    ["Fantasia", "Aventura", "Ação", "Mistério", "Ficção científica"]
)

duracao = st.selectbox(
    "⏱️ Tamanho da história",
    ["Curta", "Média", "Longa"]
)

if st.button("✨ GERAR MINHA HISTÓRIA"):

    if not ideia.strip() or not protagonista.strip():
        st.warning("Preencha a ideia e o nome do protagonista!")
    else:
        st.success("Sua história foi criada!")

        st.title("📖 Sua história")

        st.write(f"**Protagonista:** {protagonista}")
        st.write(f"**Gênero:** {genero}")

        cenas = [
            ("Cena 1 — O começo",
             f"{protagonista} vivia em um mundo extraordinário. {ideia}"),

            ("Cena 2 — O desafio",
             f"Um grande acontecimento mudou a vida de {protagonista}."),

            ("Cena 3 — A descoberta",
             f"{protagonista} descobriu que sua jornada seria muito maior do que imaginava."),

            ("Cena 4 — A aventura",
             f"Agora, {protagonista} precisava enfrentar desafios e descobrir seu verdadeiro potencial."),

            ("Cena 5 — O destino",
             f"O futuro estava em suas mãos. E aquela era apenas a primeira aventura de {protagonista}.")
        ]

        for titulo, texto in cenas:
            st.subheader(titulo)
            st.write(texto)

        roteiro = "\n\n".join(
            f"{titulo}\n{texto}" for titulo, texto in cenas
        )

        st.download_button(
            "📥 Baixar história",
            roteiro,
            file_name="minha_historia.txt"
        )

st.divider()

st.caption(
    "Minepet AI Studio © 2026 | Primeira versão experimental"
)
