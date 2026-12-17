"""Editor de roteiros e ferramentas de duração do Minepet."""
from pathlib import Path
import io, re, zipfile, html, math
from functools import lru_cache

LIMIT=12000
LOOKS=["Original","Fim de tarde","Noite azul","Névoa"]
WEATHER=["Sem efeito extra","Chuva","Neve","Faíscas"]
TOWNS=["Praça flutuante","Jardim das lanternas","Fortaleza de gelo","Metrópole neon"]
BOOK={
    "A chave de vidro":"""A praça inteira ficou em silêncio.
Lia: A chave está brilhando!
Orion: Abra a porta antes do amanhecer.
Kael tocou o cristal.
O céu se abriu sobre a cidade.
Kael: Eu encontrei o caminho de casa!""",
    "O relógio das nuvens":"""O relógio da praça parou.
Lia: As nuvens estão voltando!
Orion: Alguém roubou o último minuto.
Kael tocou o cristal.
O tempo voltou a correr.
Kael: Ainda dá tempo!""",
    "O bilhete misterioso":"""Um bilhete apareceu na minha carteira.
Lia: A letra é sua!
Eu ainda não tinha escrito nada.
Corremos até a porta treze.
Uma voz chamou meu nome.
Você abriria a porta?""",
    "Um farol no céu":"""Lia encontrou um desenho na areia.
Bento: É um mapa do oceano!
Uma estrela caiu atrás da montanha.
Lia: O farol está aceso!
Um barco apareceu na praia.
Bento: Eles acharam o caminho!""",
    "A última semente":"""A floresta perdeu todas as cores.
Uma menina encontrou uma semente.
Ela atravessou a montanha gelada.
Na caverna, ouviu um pedido de ajuda.
Uma gota de água caiu sobre a semente.
O vale inteiro floresceu."""
}
def clock(seconds):
    return f"{seconds//60:02d}:{seconds%60:02d}"


def checked(value):
    value=re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '',value).strip()
    if not value: raise ValueError("Nenhum texto encontrado. Para documentos digitalizados, use reconhecimento de texto antes de importar.")
    if len(value)>LIMIT: raise ValueError(f"O documento passou de {LIMIT} caracteres. Importe um capítulo por vez.")
    return value


def read_story(name,data):
    ext=Path(name).suffix.lower()
    if not data or len(data)>8*1024**2: raise ValueError("Envie um arquivo de até 8 MB com conteúdo.")
    if ext in (".txt",".md"):
        try: text=data.decode("utf-8-sig")
        except UnicodeError: text=data.decode("cp1252")
    elif ext==".docx":
        from docx import Document
        from docx.table import Table
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            if sum(i.file_size for i in z.infolist())>40*1024**2:
                raise ValueError("Este Word é muito grande. Tente salvar uma cópia sem imagens.")
        doc=Document(io.BytesIO(data))
        parts=[]
        for item in doc.iter_inner_content():
            if isinstance(item,Table):
                parts.extend(' '.join(c.text.strip() for c in row.cells) for row in item.rows)
            elif item.style.name not in ("Title","Subtitle","Heading 1","Heading 2") or doc.core_properties.keywords!='minepet-script-v13':
                parts.append(item.text)
        text="\n".join(parts)
    elif ext==".pdf":
        from pypdf import PdfReader
        reader=PdfReader(io.BytesIO(data))
        if reader.is_encrypted:raise ValueError("Envie uma cópia sem senha.")
        if len(reader.pages)>35:raise ValueError("Importe até 35 páginas por vez.")
        parts=[]
        for page in reader.pages:
            parts.append(page.extract_text() or "")
            if sum(map(len,parts))>LIMIT:break
        text="\n".join(parts)
    else: raise ValueError("Escolha um DOCX, PDF, TXT ou MD.")
    return checked(text)


@lru_cache(maxsize=4)
def word(title,story,model,seconds):
    from docx import Document
    from docx.shared import Pt,Inches,RGBColor
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    doc=Document()
    doc.core_properties.title=title
    doc.core_properties.keywords="minepet-script-v13"
    section=doc.sections[0]
    section.page_width,section.page_height=Inches(8.5),Inches(11)
    section.left_margin=section.right_margin=section.top_margin=section.bottom_margin=Inches(1)
    for key,sz,color in [('Normal',12,'22263D'),('Title',26,'142046'),('Subtitle',12,'67519C'),('Heading 2',12,'175D67')]:
        style=doc.styles[key]
        style.font.name="Times New Roman"
        font_xml=style.element.get_or_add_rPr().rFonts
        for tag in ("asciiTheme","hAnsiTheme","eastAsiaTheme","cstheme"):
            font_xml.attrib.pop(qn("w:"+tag),None)
        style.font.size=Pt(sz)
        style.font.color.rgb=RGBColor.from_string(color)
        style.paragraph_format.space_after=Pt(8)
        style.paragraph_format.line_spacing=1.2
    section.header.paragraphs[0].add_run("MINEPET     /     ROTEIRO").bold=True
    footer=section.footer.paragraphs[0]
    footer.alignment=2
    footer.add_run("Página ")
    field=OxmlElement("w:fldSimple")
    field.set(qn("w:instr"),"PAGE")
    footer._p.append(field)
    doc.add_paragraph(title or "Meu roteiro","Title")
    doc.add_paragraph(f"{model}    •    {clock(seconds)}    •    {len(story.split())} palavras","Subtitle")
    for i,line in enumerate(filter(str.strip,story.splitlines()),1):
        if not line.strip():continue
        doc.add_paragraph(f"TRECHO {i:02}","Heading 2")
        p=doc.add_paragraph()
        speaker,colon,body=line.partition(":")
        if colon and len(speaker)<=24:
            p.add_run(speaker+colon).bold=True
            p.add_run(body)
        else:p.add_run(line)
    file=io.BytesIO()
    doc.save(file)
    return file.getvalue()


def draft(hero,friend,place,goal,problem,ending,genre):
    lead={"Mistério":"Uma luz piscou três vezes.","Aventura":"O chão começou a tremer.",
          "Amizade":"Um envelope chegou sem remetente.","Fantasia":"Uma estrela pousou bem perto."}[genre]
    def sentence(s):
        s=' '.join(s.split())
        return s if s[-1:] in (".","!","?") else s+"."
    return "\n".join([f"Em {place}, {hero} queria {sentence(goal)}",lead,
        f"{friend}: {sentence(problem)}",f"{hero}: Temos uma chance!",
        f"{hero} e {friend} decidiram agir juntos.",sentence(ending)])


def expand_story(story,seconds,magic):
    """Oferece uma sequência de ficção para revisão, sem alterar as falas originais."""
    rows=story.strip().splitlines()
    if not rows:return story
    steps=[
        "Uma luz azul piscou três vezes.",
        "Uma sombra atravessou o caminho.",
        "Alguém correu atrás dela.",
        "A luz parou bem perto do chão.",
        "Uma pequena silhueta saltou para o lado.",
        "Era uma pista! Mas quem a deixara ali?",
        "Um sinal surgiu e sumiu num piscar.",
        "Uma voz pediu ajuda bem baixinho.",
        "A sombra se aproximou outra vez.",
        "Desta vez, ela apontou para o alto.",
        "Um brilho dourado cortou a escuridão.",
        "Por um segundo, tudo ficou imóvel.",
        "Então, o chão começou a tremer.",
        "Uma fresta se abriu sob a luz.",
        "Do outro lado, havia um aviso.",
        "Restavam apenas alguns segundos.",
        "Uma contagem começou no escuro.",
        "A sombra se abaixou e esperou.",
        "No último instante, uma mão surgiu.",
        "A mão tocou o ponto de luz.",
        "O chão parou de tremer.",
        "Uma risada quebrou o silêncio.",
        "A sombra dançou de alegria.",
        "A luz azul se apagou devagar."
    ]
    if magic:
        steps[3]="Um cristal flutuava sobre a praça."
        steps[6]="O guardião invocou sete gemas."
        steps[8]="A multidão acompanhou cada gesto."
        steps[10]="Uma onda de energia varreu a praça."
        steps[14]="O cristal começou a rachar."
    budget=round(seconds*1.70)-len(story.split())
    extra=[]
    for line in steps:
        if line in story:continue
        if budget<len(line.split()):break
        extra.append(line)
        budget-=len(line.split())
    at=max(1,len(rows)//2)
    while at<len(rows) and rows[at-1].strip().endswith("]"):at+=1
    return "\n".join(rows[:at]+extra+rows[at:])


def schedule(samples,rows,seconds,fps,rate=22050):
    # Reserva toda a fala antes de repartir o tempo restante por peso do texto.
    if not 15<=seconds<=180: raise ValueError("Escolha de 15 a 180 segundos.")
    total=round(seconds*fps)
    needs=[max(math.ceil((n/rate+.19)*fps),math.ceil(.72*fps)) for n in samples]
    extra=total-sum(needs)
    if extra<0:
        least=math.ceil(sum(needs)/fps)
        tip=f"Escolha pelo menos {least} segundos ou encurte as falas." if least<=180 else "Divida o roteiro em dois episódios."
        raise ValueError(f"O áudio e as pausas precisam de {least} segundos. {tip}")
    weights=[max(5,len(line)) for _,_,line in rows]
    cuts=[0]
    prefix=required=0
    for weight,need in zip(weights,needs):
        prefix+=weight
        required+=need
        cuts.append(required+round(extra*prefix/sum(weights)))
    return cuts


def ambience(img,light,weather,t):
    from PIL import Image,ImageDraw
    import math
    if light!="Original":
        color,alpha={"Fim de tarde":('#ff8738',.16),"Noite azul":('#101653',.42),"Névoa":('#d9ecff',.29)}[light]
        img=Image.blend(img,Image.new('RGB',img.size,color),alpha)
    if weather=="Sem efeito extra":return img
    d=ImageDraw.Draw(img,"RGBA")
    w,h=img.size
    for i in range(118):
        speed=.55+(i*37%17)/22
        a=i*173.737
        if weather=="Chuva":
            x=w*((a-.14*t*speed)%1)
            y=h*((i*.619+.96*t*speed)%1)
            d.line((x,y,x-.003*w,y+.016*h),(187,218,255,105),max(1,w//540))
        else:
            x=w*((a+.037*math.sin(i+1.4*t))%1)
            y=h*((i*.619+.131*t*speed*(1 if weather=="Neve" else -1))%1)
            r=w*(.001+.003*(i%7)/7)
            d.ellipse((x-r,y-r,x+r,y+r),(244,252,255,176) if weather=="Neve" else (255,188,82,196))
    return img

DESTINATIONS = {
    "tiktok": ("Vídeos do TikTok", "Vertical · 9:16"),
    "facts": ("História e curiosidades", "Vertical ou horizontal"),
    "youtube": ("YouTube · Vídeos IA", "Horizontal · 16:9"),
}

@lru_cache(1)
def cover_url(stamp):
    import base64
    path=Path(__file__).with_name("capas.jpg")
    if not stamp:return "none"
    return "url(data:image/jpeg;base64,"+base64.b64encode(path.read_bytes()).decode()+")"

def home(st):
    state=st.session_state
    def navigate(destination):
        state["destination15"]=destination
        if destination:
            state["format14"]="YouTube · 16:9" if destination=="youtube" else "Vertical · 9:16"
    route=state.get("destination15")
    # Evita a limpeza dos rascunhos pelo Streamlit ao ocultar o editor.
    for name in ("story12","title13","historico14","curioso14","length13","factsec","model12","facttype15"):
        if name in state and (not route or ((name in ("factsec","facttype15","curioso14","historico14")) != (route=="facts"))):
            state[name]=state[name]
    if route:
        st.button("←  Voltar ao início",on_click=navigate,args=(None,),key="back15")
        return True
    file=Path(__file__).with_name("capas.jpg")
    url=cover_url(file.stat().st_mtime_ns if file.exists() else 0)
    st.html("""<style>
    .block-container{max-width:1170px!important;padding:5rem 3.4rem 3rem!important}
    .mp15{--ink:#211b3b;color:var(--ink);font-family:inherit;padding-bottom:18px}
    .mp15 .brand{display:flex;gap:10px;align-items:center;font-size:21px;font-weight:800;letter-spacing:-.85px}
    .mp15 .brand span{color:#6b41df}
    .mp15 .mark{display:grid;place-items:center;background:linear-gradient(135deg,#9566f6,#4a20c6);width:37px;height:37px;border-radius:12px;box-shadow:0 5px 14px #6334cc30}
    .mp15 h1{color:var(--ink);letter-spacing:-.05em;font-size:clamp(33px,4.6vw,54px);line-height:1.12;margin:55px 0 12px;padding:0}
    .mp15 p{color:#665e7b;font-size:17px;margin:0}
    [class*="st-key-pick15"] button{background:#281b50!important;padding:0!important;width:100%;aspect-ratio:1;height:auto!important;position:relative;overflow:hidden;display:flex!important;justify-content:flex-start!important;align-items:end!important;border-radius:24px!important;border:0!important;box-shadow:0 12px 26px -14px #2711557a;transition:transform .22s}
    [class*="st-key-pick15"] button:before{position:absolute;inset:0;content:"";background-image:linear-gradient(0deg,#0c0821f5 0%,#100627aa 23%,transparent 62%),COVER;background-size:100% 100%,100% 300%;background-position:center,var(--pos);background-repeat:no-repeat}
    .st-key-pick15tiktok{--pos:center top;--tone:#87ffe5}
    .st-key-pick15facts{--pos:center center;--tone:#ffdf9a}
    .st-key-pick15youtube{--pos:center bottom;--tone:#ffc1cc}
    [class*="st-key-pick15"] button:hover{transform:translateY(-4px)}
    [class*="st-key-pick15"] button:focus-visible{outline:3px solid #8050ff;outline-offset:4px}
    [class*="st-key-pick15"] button:after{content:"↗";position:absolute;top:17px;right:17px;background:#161027ae;color:white;width:37px;height:37px;line-height:34px;border:1px solid #ffffff80;border-radius:50%;font-size:22px}
    [class*="st-key-pick15"] button p{position:relative;color:var(--tone)!important;font-size:14px!important;text-align:left;margin:0!important;line-height:1.35;padding:0 16px 23px 21px;font-weight:500}
    [class*="st-key-pick15"] button strong{display:block;font-size:clamp(17px,1.95vw,23px);font-weight:750;color:white;letter-spacing:-.6px;margin:0 0 5px;line-height:1.16}
    .mp-foot{display:flex;gap:10px;align-items:center;margin-top:21px;padding:19px 0;color:#736989;font-size:14px;border-top:1px solid #e4dfed}
    @media(max-width:920px){.block-container{padding:4rem 1.25rem!important}}
    @media(max-width:740px){
      .mp15 h1{margin:27px 0 8px}.mp15 p{font-size:15px}.mp15{padding:0}
      [data-testid="stHorizontalBlock"]:has([class*="st-key-pick15"]){flex-direction:column;gap:13px}
      [data-testid="stColumn"]:has([class*="st-key-pick15"]){width:100%!important;flex:1 1 auto!important}
      [class*="st-key-pick15"] button{height:122px!important;aspect-ratio:auto;border-radius:18px!important;align-items:center!important}
      [class*="st-key-pick15"] button:before{background-size:100% 100%,122px 366px;background-position:center,left var(--mob);background-image:linear-gradient(90deg,transparent 55px,#201435 123px),COVER}
      .st-key-pick15tiktok{--mob:top}.st-key-pick15facts{--mob:center}.st-key-pick15youtube{--mob:bottom}
      [class*="st-key-pick15"] button p{padding:0 22px 0 117px;font-size:12px!important}
      [class*="st-key-pick15"] button:after{top:5px;right:5px;border:none;background:none;font-size:17px;width:25px;line-height:25px}
    }
    .mp15 .mark:before{content:"";border-left:15px solid white;border-top:9px solid transparent;border-bottom:9px solid transparent;margin-left:4px}
    [class*="st-key-pick15"] button{padding:0 8px 22px!important}
    [class*="st-key-pick15"] button p{padding:0!important;text-align:center!important}
    @media(max-width:740px){
      [class*="st-key-pick15"] button{padding:0 21px 0 114px!important}
      [class*="st-key-pick15"] button strong{font-size:16px}
      .mp-foot{font-size:12px;line-height:1.6;margin-top:7px}
    }
    .mp15,.mp15 h1{color:var(--text-color,#241d3e)}
    .mp15 p,.mp-foot{color:var(--text-color,#61577a);opacity:.77}
    </style>
    <div class="mp15">
    <div class="brand"><div class="mark"></div><div>Minepet <span>AI Studio</span></div></div>
    <h1>O que vamos criar hoje?</h1>
    <p>Escolha um formato para começar seu vídeo.</p></div>""".replace("COVER",url))
    for col,(key,(label,desc)) in zip(st.columns(3,gap="small"),DESTINATIONS.items()):
        col.button(f"**{label}** {desc}",key="pick15"+key,width="stretch",on_click=navigate,args=(key,))
    st.html('<div class="mp-foot">15 segundos a 3 minutos &nbsp; · &nbsp; Até Full HD &nbsp; · &nbsp; Exportação em MP4</div>')
    return False


def editor(st,models,examples,tips):
    route=st.session_state["destination15"]
    label,desc=DESTINATIONS[route]
    st.html("""<style>
    .block-container{max-width:1060px;padding-top:3.8rem;padding-bottom:5rem}
    .mp-head{background:radial-gradient(ellipse at 90% -30%,#8461dc,transparent 55%),linear-gradient(115deg,#18182f,#352060);color:white;border-radius:23px;padding:26px 30px;position:relative;overflow:hidden}
    .mp-head b{font-size:12px;letter-spacing:2.1px;color:#ccfff1}
    .mp-head h1{font-size:clamp(26px,4vw,40px);letter-spacing:-1.5px;color:white;margin:7px 0;padding:0}
    .mp-head p{font-size:15px;margin:4px 0;color:#ede7ff}
    .mp-film{position:absolute;right:8%;top:23%;width:126px;height:94px;transform:rotate(-10deg);background:linear-gradient(120deg,#d7c4ff,#9471ed);border-radius:11px;box-shadow:8px 9px 0 #180e3f55}
    .mp-film:before{content:"";display:block;height:21px;background:repeating-linear-gradient(50deg,#231742 0 14px,#f2eaff 14px 26px);border-radius:9px 9px 0 0}
    .mp-film:after{content:"✦";color:#95f4dc;position:absolute;left:-37px;top:-33px;font-size:38px}
    .mp-film div{font-size:32px;text-align:center;line-height:70px;color:#402471}
    @media(max-width:850px){.mp-film{display:none}.mp-head{padding:18px}}
    div[data-testid="stVerticalBlockBorderWrapper"]{border-radius:18px}
    button[kind="primary"]{background-color:#6741c8;border-color:#6741c8;color:white;border-radius:12px}
    div[data-testid="stTextArea"] textarea{line-height:1.65}
    </style>
    <div class="mp-head"><b>◈ &nbsp; MINEPET &nbsp; / &nbsp; AI STUDIO &nbsp; 15</b>
    <h1>LABEL</h1><p>DESC</p>
    <div class="mp-film"><div>▶</div></div></div>""".replace("LABEL",label).replace("DESC",desc))
    if route=="facts":
        st.selectbox("Formato",["Vertical · 9:16","YouTube · 16:9"],key="format14")
        return "documentary",0,""
    st.subheader("01   Modelo e duração")
    st.caption("A montagem cria movimentos e novos planos a cada 4 segundos ou menos, mantendo a duração das falas.")
    gallery=Path(__file__).with_name("Modelos.jpg")
    if gallery.exists():st.image(str(gallery),width="stretch")
    mode=st.radio("Modelo de vídeo",models,horizontal=True,key="model12")
    index=models.index(mode)
    st.caption(tips[index])
    a,b=st.columns([3,1])
    st.session_state.setdefault("length13",30)
    seconds=a.slider("Duração em segundos",15,180,step=1,key="length13")
    b.metric("Tempo final",clock(seconds))
    if seconds>=90: st.caption("Para testar vídeos longos em servidores pequenos, use 540p e desative a suavização.")
    st.subheader("02   Roteiro")
    source=st.segmented_control("Como começar",["Escrever","Importar arquivo","Escolher história","Criar com ajuda"],
        default="Escrever",label_visibility="collapsed",key="source13")
    def load_story(value,title):
        st.session_state["backup13"]=(st.session_state.get("story12",""),st.session_state.get("title13",""))
        st.session_state["story12"]=value
        st.session_state["title13"]=title
    def restore():
        text,title=st.session_state.pop("backup13")
        st.session_state["story12"]=text
        st.session_state["title13"]=title
    if source=="Importar arquivo":
        upload=st.file_uploader("Roteiro pronto",type=["docx","pdf","txt","md"],help="Até 8 MB. PDFs precisam ter texto selecionável.")
        if upload:
            try:
                content=read_story(upload.name,upload.getvalue())
                st.caption(f"{len(content.split())} palavras encontradas. Confira quebras de linha e cabeçalhos após importar.")
                st.button("Usar texto do arquivo",on_click=load_story,args=(content,Path(upload.name).stem))
            except ValueError as exc:st.warning(str(exc))
            except Exception: st.warning("Não consegui ler o arquivo. Salve uma cópia em DOCX ou TXT e tente novamente.")
    elif source=="Escolher história":
        entry=st.selectbox("Histórias prontas",list(BOOK))
        st.text(BOOK[entry])
        st.button("Usar esta história",on_click=load_story,args=(BOOK[entry],entry))
    elif source=="Criar com ajuda":
        st.caption("O assistente usa modelos de texto locais para criar seis trechos. Você pode reescrever tudo depois.")
        a,b=st.columns(2)
        genre=a.selectbox("Gênero",["Mistério","Fantasia","Aventura","Amizade"])
        place=b.text_input("Lugar","Vila Azul",max_chars=35)
        hero=a.text_input("Protagonista","Lia",max_chars=20)
        friend=b.text_input("Companhia","Kael",max_chars=20)
        goal=st.text_input("O que o protagonista quer fazer?","encontrar a chave do farol",max_chars=100)
        trouble=st.text_input("Qual é o obstáculo?","A ponte desapareceu",max_chars=100)
        last=st.text_input("Como termina?","Os dois seguiram as estrelas e chegaram ao farol",max_chars=150)
        if all(v.strip() for v in [place,hero,friend,goal,trouble,last]):
            proposal=draft(hero,friend,place,goal,trouble,last,genre)
            if index==3: proposal='\n'.join(proposal.splitlines()[:5]+['O que você faria?'])
            st.text(proposal)
            st.button("Usar rascunho",on_click=load_story,args=(proposal,f"{hero} em {place}"))
        else: st.caption("Preencha todos os campos para montar o rascunho.")
    else:
        st.button("Usar história de exemplo",on_click=load_story,args=(examples[index],"Minha aventura"))
    if "backup13" in st.session_state:
        st.button("Recuperar texto anterior",on_click=restore)
    title=st.text_input("Título",value="Meu filme",key="title13",max_chars=96)
    story=st.text_area("Sua história",height=225,key="story12",max_chars=LIMIT,
          placeholder="A praça estava vazia.\nLia: Você ouviu isso?\nKael: Veio do castelo!")
    if index<3: st.caption("Escreva uma fala por linha, como “Lia: Você viu?”. Trechos sem nome viram narração.")
    if not story.strip():return mode,seconds,story
    count=len(story.split())
    estimate=math.ceil(count/2.45)
    st.caption(f"{count} palavras   ·   Leitura estimada em {clock(estimate)}   ·   Vídeo de {clock(seconds)}")
    if index<3 and estimate>seconds:
        st.warning("A narração pode ultrapassar o tempo. Aumente a duração ou encurte o texto antes de exportar.")
    if index<3 and estimate<seconds*.43:
        st.info("O texto é curto para esse tempo. Haverá novos movimentos, mas podem sobrar pausas na narração. Acrescente falas para preencher o tempo.")
    if index<3 and estimate<seconds*.75:
        expanded=expand_story(story,seconds,index==0)
        if expanded!=story.strip() and len(expanded)<=LIMIT:
            with st.expander("Ampliar a história com uma sequência de mistério"):
                st.caption("Sugestão de ficção pronta para editar. Revise a sequência antes de usar.")
                st.text(expanded)
                st.button("Usar versão ampliada",on_click=load_story,args=(expanded,title))
    a,b=st.columns(2)
    a.download_button("Baixar roteiro em Word",word(title,story,mode,seconds),"roteiro.docx",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",width="stretch")
    b.download_button("Salvar história em TXT",story,"minha_historia.txt","text/plain",width="stretch")
    st.divider()
    st.subheader("03   Cenários e produção")
    return mode,seconds,story


def scene_controls(st,n,group):
    a,b=st.columns(2)
    return (a.selectbox("Iluminação",LOOKS,key=f"{group}_l_{n}"),
            b.selectbox("Clima",WEATHER,key=f"{group}_w_{n}"))
