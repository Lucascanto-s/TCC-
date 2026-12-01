"""EduIA Analytics
Sistema de análise dos impactos da Inteligência Artificial no desempenho escolar.

Para executar:
    streamlit run app.py

Os dados vêm de Total_master.xlsx (respostas do Google Forms). As perguntas são
identificadas pelo número ("1.", "2.", ...). Sem a planilha na pasta, o app
avisa e não exibe resultados.
"""

from __future__ import annotations

import io
import re
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from streamlit_option_menu import option_menu

from theme import COLORS, FONT_FAMILY, PLOTLY_CONFIG, apply_layout


# -----------------------------------------------------------------------------
# Informações do trabalho (edite aqui; campos vazios não aparecem na tela)
# -----------------------------------------------------------------------------
TITULO_TCC = "Impactos do Uso de Inteligência Artificial no Desempenho Escolar"
SUBTITULO_TCC = "Estudo de caso em escolas estaduais de Curitiba – PR com IDEB acima da média estadual"
AUTORES = "Vinicius Gabriel Paulicz Drewnowski · Lucas Augusto Canto Silva"
ORIENTADOR = "Prof. Cláudio Bilyk"
PALAVRAS_CHAVE = ["Inteligência Artificial", "IA Generativa", "Educação", "Desempenho Escolar", "IDEB"]
# Texto do agradecimento exibido na tela "Sobre a pesquisa" (edite à vontade).
AGRADECIMENTO = ("Agradecemos ao Prof. Cláudio Bilyk pela orientação, pela confiança e pelas contribuições "
                 "ao longo de todo o desenvolvimento deste trabalho, e às escolas e aos estudantes que aceitaram participar da pesquisa.")
CURSO = "Engenharia de Software"
INSTITUICAO = "Centro Universitário UniOpet"
PERIODO_COLETA = ""

# Interpretação escrita pelos autores para cada pergunta. Quando preenchida,
# aparece na aba Perguntas e Respostas ao lado da leitura automática dos dados.
INTERPRETACOES: dict[str, str] = {
    "pergunta_1": "",
    "pergunta_2": "",
    "pergunta_3": "",
    "pergunta_4": "",
    "pergunta_5": "",
    "pergunta_6": "",
    "pergunta_7": "",
    "pergunta_8": "",
}


# -----------------------------------------------------------------------------
# Configuração visual
# -----------------------------------------------------------------------------
st.set_page_config(page_title="EduIA Analytics", page_icon="📘", layout="wide", initial_sidebar_state="auto")

st.markdown(
    f"""
    <style>
    html, body, [class*="css"], .stMarkdown, button, input, select {{ font-family: {FONT_FAMILY}; }}
    .block-container {{ padding-top: 3.6rem; padding-bottom: 2rem; max-width: 1280px; }}
    h1 {{ font-size: 2rem !important; color: #0F172A; letter-spacing: -.01em; }}
    h2, h3 {{ color: #0F172A; }}
    [data-testid="stSidebar"] {{ background: #0F172A; min-width: 250px !important; max-width: 250px !important; }}
    [data-testid="stSidebar"] p, [data-testid="stSidebar"] label, [data-testid="stSidebar"] span {{ color: #E2E8F0 !important; }}
    .brand {{ display: flex; align-items: center; gap: .6rem; padding: .2rem 0 .3rem; }}
    .brand-mark {{ width: 38px; height: 38px; border-radius: 10px; display: inline-flex; align-items: center; justify-content: center;
                  background: linear-gradient(135deg, #3B82F6, #1D4ED8); color: #fff; font-weight: 800; font-size: 1.05rem; }}
    .brand-title {{ color: #FFFFFF; font-weight: 700; font-size: 1.15rem; }}
    .brand-sub {{ color: #94A3B8 !important; font-size: .85rem; margin: 0 0 .4rem; }}
    .eyebrow {{ color: #1D4ED8; font-size: .8rem; font-weight: 700; letter-spacing: .1em; text-transform: uppercase; margin-bottom: .2rem; }}
    .aba-lead {{ color: #334155; font-size: 1rem; margin: .4rem 0 .8rem; }}
    .aba-lead b {{ color: #0F172A; }}
    .aba-cab {{ margin: .6rem 0 1.1rem; padding-bottom: .9rem; border-bottom: 1px solid #E2E8F0; }}
    .aba-num {{ color: #1D4ED8; font-size: .8rem; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; }}
    .aba-tit {{ color: #0F172A; font-size: 1.35rem; font-weight: 700; line-height: 1.3; margin: .15rem 0 .3rem; }}
    .cruz {{ display: flex; flex-wrap: wrap; align-items: stretch; gap: .6rem; margin: 0 0 1.2rem; }}
    .cruz-item {{ flex: 1 1 320px; background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 10px; padding: .65rem .9rem; }}
    .cruz-q {{ color: #1D4ED8; font-size: .78rem; font-weight: 700; letter-spacing: .06em; text-transform: uppercase; }}
    .cruz-t {{ color: #1E293B; font-size: .97rem; line-height: 1.4; margin-top: .15rem; }}
    .cruz-x {{ align-self: center; color: #94A3B8; font-size: 1.3rem; font-weight: 700; }}
    .aba-frase {{ color: #94A3B8; font-size: .88rem; }}
    .sobre-capa {{ background: #0F172A; color: #E2E8F0; border-radius: 14px; padding: 1.6rem 1.8rem; margin: .4rem 0 1.4rem; }}
    .sobre-capa h2 {{ color: #FFFFFF; font-size: 1.6rem; line-height: 1.25; margin: 0 0 .35rem; }}
    .sobre-capa .sub {{ color: #CBD5E1; font-size: 1.05rem; margin-bottom: 1rem; }}
    .sobre-capa .meta {{ color: #93C5FD; font-size: .95rem; font-weight: 600; }}
    .info {{ background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px; padding: 1rem 1.1rem; height: 100%; }}
    .info .rot {{ color: #1D4ED8; font-size: .78rem; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; }}
    .info .val {{ color: #0F172A; font-size: 1.15rem; font-weight: 700; margin: .25rem 0 .2rem; line-height: 1.3; }}
    .info .det {{ color: #475569; font-size: .92rem; line-height: 1.4; }}
    .passo {{ background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 12px; padding: 1rem 1.1rem; height: 100%; }}
    .passo .num {{ display: block; color: #1D4ED8; font-size: 1.6rem; font-weight: 800; line-height: 1; margin-bottom: .55rem; letter-spacing: -.02em; }}
    .passo .tit {{ color: #0F172A; font-weight: 700; font-size: 1.02rem; }}
    .passo .det {{ color: #475569; font-size: .92rem; line-height: 1.4; margin-top: .2rem; }}
    .chips {{ display: flex; flex-wrap: wrap; gap: .45rem; margin-top: 1rem; }}
    .chip {{ border: 1px solid #334155; color: #E2E8F0; border-radius: 999px; padding: .2rem .75rem; font-size: .85rem; }}
    .agradecimento {{ background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 12px; padding: 1.2rem 1.4rem; margin-top: .4rem; }}
    .agradecimento .rot {{ color: #1D4ED8; font-size: .78rem; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; }}
    .agradecimento p {{ color: #1E293B; font-size: 1.05rem; line-height: 1.55; margin: .4rem 0 0; font-style: italic; }}
    .agradecimento .ass {{ color: #475569; font-size: .92rem; margin-top: .6rem; font-style: normal; }}
    .bloco-desc {{ color: #64748B; font-size: .95rem; margin: -.5rem 0 .9rem; }}
    .bloco-titulo {{ color: #0F172A; font-size: 1.15rem; font-weight: 700; margin: 1.6rem 0 .7rem; }}
    .page-lead {{ color: #334155; font-size: 1.05rem; margin: -.4rem 0 1.2rem; max-width: 900px; }}
    .capa {{ background: linear-gradient(120deg, #0F172A 0%, #1E3A8A 100%); border-radius: 14px; padding: 2.2rem 2.4rem; color: #fff; margin-bottom: 1.4rem; }}
    .capa .eyebrow {{ color: #93C5FD; }}
    .capa h1 {{ color: #FFFFFF !important; font-size: 2.1rem !important; margin: .2rem 0 .4rem; line-height: 1.2; }}
    .capa .sub {{ color: #CBD5E1; font-size: 1.1rem; margin: 0 0 1.1rem; }}
    .capa .meta {{ color: #E2E8F0; font-size: .98rem; margin: .15rem 0; }}
    .capa .meta b {{ color: #FFFFFF; }}
    .kpi {{ background: #FFFFFF; border: 1px solid #E2E8F0; border-top: 4px solid #1D4ED8; border-radius: 10px; padding: .9rem 1.1rem 1rem;
           min-height: 128px; box-shadow: 0 1px 2px rgba(15,23,42,.06); margin-bottom: 1.1rem; }}
    .kpi-label {{ color: #475569; font-size: .92rem; font-weight: 600; line-height: 1.3; }}
    .kpi-value {{ color: #0F172A; font-size: 2.3rem; font-weight: 800; line-height: 1.1; margin-top: .35rem; }}
    .kpi-text {{ color: #0F172A; font-size: 1.2rem; font-weight: 700; line-height: 1.25; margin-top: .45rem; }}
    .achados {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: .9rem; margin: .4rem 0 1rem; }}
    .achado {{ background: #F8FAFC; border: 1px solid #E2E8F0; border-left: 5px solid #1D4ED8; border-radius: 10px; padding: 1rem 1.1rem; }}
    .achado .num {{ font-size: 2rem; font-weight: 800; color: #1D4ED8; line-height: 1; }}
    .achado .txt {{ color: #0F172A; font-size: 1.02rem; margin-top: .4rem; line-height: 1.35; }}
    .achado .ref {{ color: #64748B; font-size: .82rem; margin-top: .45rem; }}
    .pergunta {{ background: #F8FAFC; border: 1px solid #E2E8F0; border-left: 6px solid #1D4ED8; border-radius: 10px; padding: 1rem 1.2rem; margin: .6rem 0 1rem; }}
    .pergunta h2 {{ font-size: 1.35rem !important; margin: .15rem 0 .35rem; line-height: 1.3; }}
    .pergunta p {{ margin: 0; color: #475569; font-size: .98rem; }}
    .caixa {{ background: #F8FAFC; border: 1px solid #E2E8F0; border-left: 5px solid #059669; border-radius: 10px; padding: .9rem 1.1rem; color: #0F172A; font-size: 1.02rem; line-height: 1.45; margin: .3rem 0 .8rem; }}
    .caixa.autores {{ border-left-color: #1D4ED8; }}
    .caixa b.titulo {{ display: block; font-size: .8rem; letter-spacing: .08em; text-transform: uppercase; color: #475569; margin-bottom: .3rem; }}
    .legenda-respostas {{ color: #334155; font-size: .95rem; line-height: 1.5; }}
    .grafico-titulo {{ margin: .6rem 0 -.2rem; line-height: 1.35; }}
    .hero {{ display: flex; flex-wrap: wrap; gap: 2rem; align-items: center; justify-content: space-between;
             background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%); border-radius: 18px; padding: 1.8rem 2rem; margin: .4rem 0 1.6rem;
             box-shadow: 0 10px 30px rgba(15, 23, 42, .18); }}
    .hero-main {{ flex: 1 1 280px; }}
    .hero-eyebrow {{ color: #93C5FD; font-size: .82rem; font-weight: 700; letter-spacing: .1em; text-transform: uppercase; }}
    .hero-num {{ color: #FFFFFF; font-size: 4.2rem; font-weight: 800; line-height: 1; margin: .5rem 0 .3rem; letter-spacing: -.03em; }}
    .hero-txt {{ color: #E2E8F0; font-size: 1.15rem; }}
    .hero-side {{ flex: 1 1 340px; display: flex; flex-direction: column; gap: 1.05rem; }}
    .meter-top {{ display: flex; justify-content: space-between; align-items: baseline; color: #CBD5E1; font-size: .95rem; margin-bottom: .35rem; }}
    .meter-top b {{ color: #FFFFFF; font-size: 1.35rem; font-weight: 800; }}
    .meter-bar {{ height: 10px; background: rgba(255, 255, 255, .14); border-radius: 999px; overflow: hidden; }}
    .meter-bar i {{ display: block; height: 100%; border-radius: 999px; animation: encher 1s ease-out both; }}
    @keyframes encher {{ from {{ width: 0 !important; }} }}
    @media (max-width: 640px) {{ .hero {{ padding: 1.3rem 1.2rem; }} .hero-num {{ font-size: 3.2rem; }} }}
    .grafico-titulo b {{ font-size: 1.2rem; color: #0F172A; }}
    .grafico-titulo span {{ font-size: .92rem !important; }}
    .rodape {{ color: #64748B; font-size: .85rem; border-top: 1px solid #E2E8F0; margin-top: 1.6rem; padding-top: .7rem; }}
    [data-testid="stRadio"] [role="radiogroup"] {{ gap: .4rem; flex-wrap: wrap; }}
    [data-testid="stRadio"] [role="radiogroup"] label {{ padding: .45rem .9rem !important; border: 1px solid #CBD5E1; border-radius: 999px; background: #FFFFFF; }}
    [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) {{ background: #1D4ED8 !important; border-color: #1D4ED8 !important; }}
    [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) p {{ color: #FFFFFF !important; }}
    [data-testid="stRadio"] [role="radiogroup"] label > div:first-child {{ display: none; }}
    </style>
    """,
    unsafe_allow_html=True,
)


# -----------------------------------------------------------------------------
# Questionário e rótulos
# -----------------------------------------------------------------------------
PERGUNTAS = {
    "pergunta_1": "1. Você utiliza ferramentas de Inteligência Artificial para estudar ou realizar tarefas escolares?",
    "pergunta_2": "2. Quais ferramentas de IA você mais utiliza na sua rotina de estudos? (Marque todas que se aplicam)",
    "pergunta_3": "3. Com qual finalidade principal você costuma usar a IA nos estudos?",
    "pergunta_4": "4. Com qual frequência você utiliza as plataformas com IA do estado (ex: Redação Paraná, Fluência Paraná)?",
    "pergunta_5": "5. Como os seus professores costumam reagir ao saber que os alunos usam IA nos trabalhos?",
    "pergunta_6": "6. Algum professor já passou uma atividade ou trabalho que EXIGIA o uso de ferramentas de IA?",
    "pergunta_7": "7. Você sente que o uso da IA diminui sua capacidade de pensar por conta própria?",
    "pergunta_8": "8. Na sua opinião, uma ferramenta de IA pode explicar a matéria melhor que um professor?",
}

# Somente a pergunta 2 permite marcar várias opções. As demais podem ter
# vírgulas no texto da resposta, mas são de escolha única.
PERGUNTAS_MULTIPLAS = {"pergunta_2"}

# Cada tema analisado pelas páginas corresponde a uma pergunta numerada.
CAMPOS_PERGUNTA = {
    "frequencia": "pergunta_1",
    "ferramentas": "pergunta_2",
    "finalidade": "pergunta_3",
    "plataformas": "pergunta_4",
    "reacao_professor": "pergunta_5",
    "atividade_ia": "pergunta_6",
    "pensamento": "pergunta_7",
    "professor": "pergunta_8",
}

# Rótulos curtos para os gráficos; o texto completo continua no tooltip e na legenda.
ROTULOS_CURTOS = {
    "Inteligências Artificiais generativas (ChatGPT, Gemini, Copilot)": "IA generativa (ChatGPT, Gemini…)",
    "Plataformas estaduais/educacionais (Redação Paraná, Fluência Paraná, etc.)": "Plataformas do Estado",
    "Editores e geradores visuais/áudio (Canva, NotebookLM, geradores de áudio/slides)": "Editores e geradores (Canva…)",
    "Frequentemente (3 a 4 vezes por semana)": "Frequentemente (3–4x/sem.)",
    "Às vezes (1 a 2 vezes por semana)": "Às vezes (1–2x/sem.)",
    "Raramente (1 a 2 vezes por mês)": "Raramente (1–2x/mês)",
    "Resolver exercícios, conferir respostas e praticar para avaliações": "Resolver exercícios e praticar",
    "Economizar meu tempo e livrar as tarefas logo": "Economizar tempo",
    "Obter ideias, temas e estruturar rascunhos de trabalhos ou redações": "Obter ideias e rascunhos",
    "Tirar dúvidas e resumir e revisar matérias": "Tirar dúvidas e revisar",
    "Apenas quando há necessidade pelos professores": "Só quando o professor pede",
    "Toda semana nas aulas ou tarefas": "Toda semana",
    "Raramente utilizo": "Raramente",
    "Proíbem totalmente e penalizam quem usa": "Proíbem e penalizam",
    "Incentivam o uso correto e ensinam a pesquisar melhor": "Incentivam o uso correto",
    "Aceitam, desde que o aluno não faça apenas": "Aceitam, sem copia e cola",
    "A maioria não comenta sobre o assunto": "Não comentam",
    "Sim, raramente (1 vez)": "Raro (1 vez)",
    "Sim, pontualmente (2 ou mais vezes)": "Pontual (2+ vezes)",
    "Não, ela serve apenas como um apoio aos meus estudos": "Não, é só um apoio",
    "Um pouco, mas tento não depender 100% dela": "Um pouco",
    "Sim, percebo que fico mais preguiçoso para raciocinar": "Sim, fico mais preguiçoso",
    "Não, o professor explica de forma mais clara": "Não, o professor explica melhor",
    "Parcialmente": "Parcialmente",
    "Sim, para aprender a matéria e tirar dúvidas": "Sim, a IA explica melhor",
    "Não sei opinar": "Não sei opinar",
    "Apenas IA's Generativas": "Só IA generativa",
    "Apenas Plataformas Estaduais": "Só plataformas do Estado",
    "Apenas IA's de Ferramentas de Edição": "Só editores",
    "Uso de IA's Generativas, Plataformas e Editores": "IA generativa + plataformas + editores",
    "Uso de IA's Generativas e Plataformas do Estado": "IA generativa + plataformas",
    "Uso de IA's Generativas e em Editores": "IA generativa + editores",
    "Uso de Plataformas e Editores": "Plataformas + editores",
    "Ensino Fundamental Inicial": "6º e 7º ano",
    "Ensino Fundamental Final": "8º e 9º ano",
    "Ensino Médio Inicial": "1ª e 2ª série EM",
    "Ensino Médio Final": "3ª série EM",
}

# Perguntas com escala ordenada: o gráfico segue a escala, não o ranking.
ORDEM_RESPOSTAS = {
    "pergunta_1": ["Não utilizo", "Raramente (1–2x/mês)", "Às vezes (1–2x/sem.)", "Frequentemente (3–4x/sem.)", "Sim, com frequência", "Sempre"],
    "pergunta_4": ["Toda semana", "Só quando o professor pede", "Raramente", "Não utilizo"],
    "pergunta_6": ["Sim, com frequência", "Pontual (2+ vezes)", "Raro (1 vez)", "Nunca"],
    "pergunta_7": ["Não, é só um apoio", "Um pouco", "Sim, fico mais preguiçoso", "Não utilizo"],
    "pergunta_8": ["Sim, a IA explica melhor", "Parcialmente", "Não, o professor explica melhor", "Não sei opinar"],
}

ORDEM_SERIES = ["fundamental_inicial", "fundamental_final", "medio_inicial", "medio_final"]

COR_DESTAQUE = COLORS["blue"]
COR_BASE = "#A9BCE3"
CORES_PENSAMENTO = {"Não, é só um apoio": "#059669", "Um pouco": "#F59E0B", "Sim, fico mais preguiçoso": "#DC2626"}


# -----------------------------------------------------------------------------
# Dados: leitura e limpeza da planilha
# -----------------------------------------------------------------------------
def normalizar_nome(nome: object) -> str:
    """Converte um texto para um identificador comparável (sem acentos e símbolos)."""
    nome = unicodedata.normalize("NFKD", str(nome).strip().lower())
    nome = "".join(caractere for caractere in nome if not unicodedata.combining(caractere))
    nome = re.sub(r"[^a-z0-9 ]", "", nome)
    return re.sub(r"\s+", "_", nome)


_ROTULOS_NORMALIZADOS = [(normalizar_nome(original), curto) for original, curto in ROTULOS_CURTOS.items()]


def rotulo_curto(valor: object) -> str:
    """Rótulo curto e legível para gráficos e cards."""
    texto = re.sub(r"\s+", " ", str(valor)).strip()
    normalizado = normalizar_nome(texto)
    for original, curto in _ROTULOS_NORMALIZADOS:
        if normalizado.startswith(original):
            return curto
    return texto.rstrip(".")


def nome_escola(valor: object) -> str:
    """Abrevia "Colégio Estadual" e "Escola Estadual" para caber nos gráficos."""
    texto = re.sub(r"\s+", " ", str(valor)).strip()
    texto = re.sub(r"^Col[eé]gio Estadual\b", "C. E.", texto, flags=re.IGNORECASE)
    return re.sub(r"^Escola Estadual\b", "E. E.", texto, flags=re.IGNORECASE)


FAIXAS_ETARIAS = ["11 a 12 anos", "13 a 14 anos", "15 a 16 anos", "17 anos ou mais"]


def faixa_etaria(serie: object) -> str:
    """Faixa etária esperada para a série (classificação criada na tratativa dos dados)."""
    posicao = ordem_serie(serie)
    return FAIXAS_ETARIAS[posicao] if posicao < len(FAIXAS_ETARIAS) else "Não informado"


def ordem_serie(valor: object) -> int:
    """Posição da etapa escolar, do 6º ano do Fundamental ao 3º do Médio."""
    nome = normalizar_nome(valor)
    return next((posicao for posicao, chave in enumerate(ORDEM_SERIES) if chave in nome), len(ORDEM_SERIES))


def limpar_resposta(valor: object) -> str:
    """Remove espaços extras e unifica as variações de "Não utilizo"."""
    if pd.isna(valor) or not str(valor).strip():
        return "Não informado"
    texto = re.sub(r"\s+", " ", str(valor)).strip()
    return "Não utilizo" if normalizar_nome(texto).startswith("nao_utilizo") else texto


def unificar_nomes(valores: pd.Series) -> pd.Series:
    """Junta grafias da mesma escola que diferem só em maiúsculas ou acentos.

    Ex.: "Colégio estadual Leôncio Correia" e "Colégio Estadual Leôncio Correia"
    viram uma única instituição, usando a grafia mais frequente.
    """
    chaves = valores.map(normalizar_nome)
    canonico = valores.groupby(chaves).agg(lambda grupo: grupo.value_counts().index[0])

    def capitalizar(nome: str) -> str:
        nome = re.sub(r"^col[eé]gio estadual\b", "Colégio Estadual", nome, flags=re.IGNORECASE)
        nome = re.sub(r"^escola estadual\b", "Escola Estadual", nome, flags=re.IGNORECASE)
        return " ".join(palavra[:1].upper() + palavra[1:] if len(palavra) > 3 and palavra.islower() else palavra for palavra in nome.split())

    return chaves.map(canonico).map(capitalizar)


def categoria_ferramentas(valor: object) -> str:
    """Classifica a combinação de ferramentas marcadas na pergunta 2 (7 categorias)."""
    marcadas = {rotulo_curto(opcao) for opcao in opcoes_multiplas(valor)}
    generativa = any(item.startswith("IA generativa") for item in marcadas)
    plataformas = "Plataformas do Estado" in marcadas
    editores = any(item.startswith("Editores") for item in marcadas)
    combinacoes = {
        (True, False, False): "Só IA generativa", (False, True, False): "Só plataformas do Estado", (False, False, True): "Só editores",
        (True, True, False): "IA generativa + plataformas", (True, False, True): "IA generativa + editores",
        (False, True, True): "Plataformas + editores", (True, True, True): "IA generativa + plataformas + editores",
    }
    return combinacoes.get((generativa, plataformas, editores), "Não informado")


def localizar_coluna(dataframe: pd.DataFrame, criterio) -> object | None:
    """Primeira coluna cujo nome normalizado atende ao critério."""
    return next((coluna for coluna in dataframe.columns if criterio(normalizar_nome(coluna))), None)


def padronizar_dataframe(dataframe: pd.DataFrame) -> pd.DataFrame:
    """Converte a planilha do Forms para o modelo interno usado pelas páginas.

    Escola e série são as colunas não numeradas do formulário; as perguntas
    são localizadas pelo número inicial ("1.", "2.", ...).
    """
    sem_numero = lambda nome: not nome[:1].isdigit()
    col_escola = localizar_coluna(dataframe, lambda nome: sem_numero(nome) and any(termo in nome for termo in ("instituicao", "escola", "colegio")))
    col_serie = localizar_coluna(dataframe, lambda nome: sem_numero(nome) and ("serie" in nome or "turma" in nome or "ano" in nome.split("_")))
    resultado = pd.DataFrame(index=dataframe.index)
    ausentes: list[str] = []
    for destino, coluna in (("escola", col_escola), ("serie", col_serie)):
        if coluna is None:
            ausentes.append(destino)
            resultado[destino] = "Não informado"
        else:
            resultado[destino] = unificar_nomes(dataframe[coluna].map(limpar_resposta))
    for numero in range(1, 9):
        chave = f"pergunta_{numero}"
        coluna = localizar_coluna(dataframe, lambda nome: nome.startswith(f"{numero}_"))
        if coluna is None:
            ausentes.append(chave)
            resultado[chave] = "Não informado"
        else:
            resultado[chave] = dataframe[coluna].map(limpar_resposta)
    for campo, chave in CAMPOS_PERGUNTA.items():
        resultado[campo] = resultado[chave]
    resultado["faixa_etaria"] = resultado["serie"].map(faixa_etaria)
    resultado["etapa"] = resultado["serie"].map(lambda valor: "Ensino Médio" if "medio" in normalizar_nome(valor) else "Ensino Fundamental")
    # Categoria de combinação de ferramentas (pergunta 2): usa a coluna criada na
    # aba de tratativas quando existe; senão, deriva das opções marcadas.
    col_categoria = localizar_coluna(dataframe, lambda nome: sem_numero(nome) and "categoria" in nome)
    if col_categoria is not None:
        resultado["categoria_uso"] = dataframe[col_categoria].map(limpar_resposta).map(rotulo_curto)
    else:
        resultado["categoria_uso"] = resultado["pergunta_2"].map(categoria_ferramentas)
    resultado = resultado.reset_index(drop=True)
    resultado.attrs["colunas_ausentes"] = ausentes
    return resultado


# Aumente quando mudar a limpeza dos dados, para descartar o cache antigo.
VERSAO_DADOS = 3


@st.cache_data(show_spinner=False)
def ler_planilha(caminho: str, modificado_em: float, versao: int = VERSAO_DADOS) -> pd.DataFrame:
    """Lê a aba de respostas; o horário de modificação e a versão invalidam o cache."""
    abas = pd.read_excel(caminho, sheet_name=None, engine="openpyxl")
    # Usa uma única aba com todas as respostas: "Tratativas" (base tratada pelos
    # autores) ou, na falta dela, "Principal". Somar abas repetiria respostas.
    preferidas = {normalizar_nome(nome): tabela for nome, tabela in abas.items()}
    escolhida = preferidas.get("tratativas", preferidas.get("principal"))
    tabelas = [escolhida] if escolhida is not None else list(abas.values())
    tabelas = [tabela.dropna(how="all") for tabela in tabelas if not tabela.dropna(how="all").empty]
    if not tabelas:
        raise ValueError("Nenhuma aba com respostas foi encontrada")
    return padronizar_dataframe(pd.concat(tabelas, ignore_index=True))


def carregar_dados() -> pd.DataFrame:
    """Carrega a base Total_master.xlsx. Sem ela, nenhum resultado é exibido."""
    arquivo_master = Path(__file__).with_name("Total_master.xlsx")
    if not arquivo_master.exists():
        st.error(f"A planilha **Total_master.xlsx** não foi encontrada. Coloque o arquivo na pasta `{arquivo_master.parent}` e recarregue a página.")
        st.stop()
    try:
        dados = ler_planilha(str(arquivo_master), arquivo_master.stat().st_mtime, VERSAO_DADOS)
    except Exception as erro:  # Erro amigável na interface, sem derrubar o app.
        st.error(f"Não foi possível ler a planilha Total_master.xlsx: {erro}")
        st.stop()
    if dados.empty:
        st.warning("A planilha Total_master.xlsx não contém respostas.")
        st.stop()
    return dados


def opcoes(dataframe: pd.DataFrame, coluna: str) -> list[str]:
    """Valores distintos de uma coluna, para filtros."""
    return sorted(dataframe[coluna].dropna().astype(str).unique().tolist())


# -----------------------------------------------------------------------------
# Cálculos
# -----------------------------------------------------------------------------
def opcoes_multiplas(valor: object) -> list[str]:
    """Separa as opções marcadas numa resposta de múltipla escolha.

    As opções conhecidas são procuradas pelo texto, porque elas mesmas contêm
    vírgulas dentro dos parênteses (ex.: "Redação Paraná, Fluência Paraná").
    """
    texto = re.sub(r"\s+", " ", str(valor)).strip()
    encontradas = [original for original in ROTULOS_CURTOS if original.lower() in texto.lower()]
    if encontradas:
        return encontradas
    return [parte.strip() for parte in texto.split(";" if ";" in texto else ",") if parte.strip()]


def resumir_pergunta(dataframe: pd.DataFrame, chave: str) -> tuple[pd.DataFrame, bool]:
    """Contagem e percentual de cada resposta de uma pergunta.

    Retorna colunas resposta (rótulo curto), completo, quantidade e percentual.
    O percentual usa sempre o número de respondentes como denominador; na
    pergunta de múltipla escolha a soma, portanto, passa de 100%.
    """
    multipla = chave in PERGUNTAS_MULTIPLAS
    total = max(len(dataframe), 1)
    respostas = dataframe[chave].fillna("Não informado")
    if multipla:
        respostas = respostas.map(opcoes_multiplas).explode()
    contagem = respostas.astype(str).value_counts()
    resumo = pd.DataFrame({"completo": contagem.index, "quantidade": contagem.values})
    resumo["resposta"] = resumo["completo"].map(rotulo_curto)
    resumo = resumo.groupby("resposta", as_index=False).agg(completo=("completo", "first"), quantidade=("quantidade", "sum"))
    resumo["percentual"] = (resumo["quantidade"] / total * 100).round(2)
    ordem = ORDEM_RESPOSTAS.get(chave)
    if ordem:
        resumo["_ordem"] = resumo["resposta"].map(lambda valor: ordem.index(valor) if valor in ordem else len(ordem))
        resumo = resumo.sort_values(["_ordem", "quantidade"], ascending=[True, False]).drop(columns="_ordem")
    else:
        resumo = resumo.sort_values("quantidade", ascending=False)
    return resumo.reset_index(drop=True), multipla


def indice_frequencia(respostas: pd.Series) -> pd.Series:
    """Escala de uso da IA (pergunta 1): 0 = não utiliza ... 4 = sempre."""
    valores = respostas.fillna("").astype(str).map(normalizar_nome)
    return valores.map(lambda valor: 4 if "sempre" in valor else 3 if "frequentemente" in valor or "sim_com_frequencia" in valor else 2 if "vezes" in valor else 1 if "raramente" in valor else 0)


CLASSES_FREQUENCIA = ["Uso constante ou frequente", "Uso não constante", "Não utilizo"]
CORES_CLASSE = {"Uso constante ou frequente": "#1D4ED8", "Uso não constante": "#F59E0B", "Não utilizo": "#94A3B8"}


def classe_frequencia(respostas: pd.Series) -> pd.Series:
    """Sempre/Frequentemente = constante; Às vezes/Raramente = não constante."""
    return indice_frequencia(respostas).map(lambda indice: CLASSES_FREQUENCIA[0] if indice >= 3 else CLASSES_FREQUENCIA[1] if indice >= 1 else CLASSES_FREQUENCIA[2])


def percentual_uso_frequente(respostas: pd.Series) -> float:
    """Percentual que usa IA ao menos 3 vezes por semana ("Sempre" ou "Frequentemente")."""
    if respostas.empty:
        return 0.0
    return float((indice_frequencia(respostas) >= 3).mean() * 100)


def percentual_que_comeca(respostas: pd.Series, *prefixos: str) -> float:
    """Percentual de respostas cujo texto normalizado começa com um dos prefixos."""
    if respostas.empty:
        return 0.0
    normalizadas = respostas.fillna("").astype(str).map(normalizar_nome)
    return float(normalizadas.map(lambda valor: valor.startswith(prefixos)).mean() * 100)


def pct(valor: float) -> str:
    """Formata percentual com duas casas, como no texto do TCC (ex.: 76,98%)."""
    return f"{valor:.2f}".replace(".", ",") + "%"


# -----------------------------------------------------------------------------
# Componentes visuais
# -----------------------------------------------------------------------------
def cabecalho(secao: str, titulo_pagina: str, descricao: str = "", compacto: bool = False) -> None:
    if compacto:
        # título grande em linguagem simples; o título formal da seção do TCC fica em letra pequena
        principal = descricao or titulo_pagina
        referencia = f"<div class=aba-frase>No TCC: {titulo_pagina}</div>" if descricao else ""
        st.markdown(f'<div class="aba-cab"><span class="aba-num">{secao}</span><div class="aba-tit">{principal}</div>{referencia}</div>', unsafe_allow_html=True)
        return
    st.markdown(f'<div class="eyebrow">{secao}</div>', unsafe_allow_html=True)
    st.title(titulo_pagina)


ANO_ESCOLAR = ("Ano escolar", "Qual ano você está estudando?")
NOTAS_ESCOLAS = ("Proficiência das escolas", "Notas de Língua Portuguesa e Matemática de cada escola (Tabela 1 do TCC).")


def texto_pergunta(chave: str) -> str:
    """Texto da pergunta sem o número (ex.: pergunta_8 -> "Na sua opinião, ...")."""
    return re.sub(r"^\d+\.\s*", "", PERGUNTAS[chave])


def perguntas_cruzadas(*itens: str | tuple[str, str]) -> None:
    """Mostra as perguntas cruzadas com o texto do questionário (ex.: Q1 × Q7)."""
    blocos = []
    for item in itens:
        if isinstance(item, tuple):
            rotulo, texto = item
        else:
            rotulo, texto = f"Q{item[-1]}", re.sub(r"^\d+\.\s*", "", PERGUNTAS[item])
        blocos.append(f'<div class="cruz-item"><div class="cruz-q">{rotulo}</div><div class="cruz-t">{texto}</div></div>')
    st.markdown(f'<div class="cruz">{'<div class="cruz-x">×</div>'.join(blocos)}</div>', unsafe_allow_html=True)


def kpi(rotulo: str, valor: str, cor: str = COLORS["blue"], texto: bool = False) -> None:
    classe = "kpi-text" if texto else "kpi-value"
    st.markdown(f'<div class="kpi" style="border-top-color:{cor}"><div class="kpi-label">{rotulo}</div><div class="{classe}">{valor}</div></div>', unsafe_allow_html=True)


def caixa(titulo_caixa: str, conteudo: str, autores: bool = False) -> None:
    classe = "caixa autores" if autores else "caixa"
    st.markdown(f'<div class="{classe}"><b class="titulo">{titulo_caixa}</b>{conteudo}</div>', unsafe_allow_html=True)


def rodape(dataframe: pd.DataFrame) -> None:
    periodo = f" em {PERIODO_COLETA}" if PERIODO_COLETA else ""
    st.markdown(f'<div class="rodape">Fonte: questionário aplicado{periodo} a {len(dataframe)} estudantes de {dataframe["escola"].nunique()} escolas estaduais de Curitiba – PR. Elaboração dos autores (2026).</div>', unsafe_allow_html=True)


def celular() -> bool:
    """True quando a página é aberta em um celular (pelo User-Agent do navegador)."""
    agente = st.context.headers.get("User-Agent", "") or ""
    return any(marca in agente for marca in ("Mobi", "Android", "iPhone"))


def _rotulo_celular(rotulo: object, limite: int) -> str:
    """Requebra um rótulo de eixo para tela estreita, mantendo a linha 'n = ...' quando houver."""
    texto = str(rotulo)
    extra = ""
    if "<span" in texto:
        texto, extra = texto.split("<span", 1)
        extra = "<br><span" + extra.replace("font-size:13px", "font-size:11px")
    texto = texto.replace("<br>", " ").strip()
    return quebrar(texto, limite) + extra


def adaptar_celular(figura: go.Figure) -> go.Figure:
    """Ajusta o gráfico para telas estreitas: fontes menores, rótulos curtos e barras empilhadas na vertical."""
    empilhado = figura.layout.barmode == "stack"
    for traco in figura.data:
        if traco.type == "bar" and traco.orientation == "h":
            if empilhado:
                modelo = (traco.hovertemplate or "").replace("%{x", "%{y")
                traco.update(x=[_rotulo_celular(r, 11) for r in traco.y], y=list(traco.x), orientation="v",
                             textfont=dict(size=11), hovertemplate=modelo)
            else:
                traco.update(y=[_rotulo_celular(r, 13) for r in traco.y], textfont=dict(size=12))
        elif traco.type == "scatter":
            traco.update(textfont=dict(size=10))
            if traco.text is not None and "markers" in (traco.mode or ""):
                # nomes curtos das escolas para os rótulos não se sobreporem
                traco.update(text=[re.sub(r"^C\. E\. (?!do )|\s*\(n = \d+\)$", "", str(t)) for t in traco.text])
        elif traco.type == "pie":
            traco.update(textfont=dict(size=13))
    if empilhado:
        figura.update_xaxes(visible=True, autorange=True, tickfont=dict(size=11))
        figura.update_yaxes(visible=False, autorange=False, range=[0, 100])
        figura.update_layout(height=460, bargap=.25)
    elif figura.data and figura.data[0].type == "bar" and figura.data[0].orientation == "h":
        inicio, fim = figura.layout.xaxis.range or (0, 100)
        figura.update_xaxes(range=[inicio, fim * 1.35])
    figura.update_layout(
        font=dict(size=12), margin=dict(l=0, r=8, t=30, b=10),
        legend=dict(orientation="h", x=0, y=1.02, yanchor="bottom", yref="paper", font=dict(size=11)),
        hoverlabel=dict(font=dict(size=12)),
    )
    figura.update_xaxes(tickfont=dict(size=11), title_font=dict(size=11))
    figura.update_yaxes(tickfont=dict(size=11), title_font=dict(size=11))
    return figura


def mostrar(figura: go.Figure) -> None:
    """Exibe o gráfico com título em HTML (mesma fonte da página, sem cortes)."""
    titulo = figura.layout.title.text
    if titulo:
        st.markdown(f"<div class='grafico-titulo'>{titulo}</div>", unsafe_allow_html=True)
        figura.update_layout(title=None, margin=dict(t=20))
    if celular():
        st.plotly_chart(adaptar_celular(figura), width="stretch", config={**PLOTLY_CONFIG, "displayModeBar": False})
    else:
        st.plotly_chart(figura, width="stretch", config=PLOTLY_CONFIG)


def quebrar(texto: object, limite: int = 22) -> str:
    """Quebra rótulos longos em linhas para o eixo dos gráficos."""
    linhas: list[str] = []
    linha = ""
    for palavra in str(texto).split():
        if linha and len(linha) + len(palavra) + 1 > limite:
            linhas.append(linha)
            linha = palavra
        else:
            linha = f"{linha} {palavra}".strip()
    if linha:
        linhas.append(linha)
    return "<br>".join(linhas)


def titulo_grafico(titulo: str, subtitulo: str) -> dict:
    return dict(text=f"<b>{titulo}</b><br><span style='font-size:14px;color:#64748B'>{subtitulo}</span>", x=0, xanchor="left")


def subtitulo_amostra(n: int, multipla: bool = False) -> str:
    texto = f"n = {n} respondentes"
    return texto + " · múltipla escolha" if multipla else texto


def cores_destaque(resumo: pd.DataFrame) -> list[str]:
    """Destaca a resposta mais escolhida; as demais ficam em tom claro."""
    maior = resumo["quantidade"].max()
    return [COR_DESTAQUE if quantidade == maior else COR_BASE for quantidade in resumo["quantidade"]]


def grafico_barras(resumo: pd.DataFrame, titulo: str, subtitulo: str, cores: list[str] | None = None, altura: int | None = None) -> go.Figure:
    """Barras horizontais com percentual e quantidade escritos em cada barra."""
    figura = go.Figure(go.Bar(
        x=resumo["percentual"], y=resumo["resposta"].map(quebrar), orientation="h",
        marker=dict(color=cores or cores_destaque(resumo)),
        text=[f"<b>{pct(p)}</b>  ({q})" for p, q in zip(resumo["percentual"], resumo["quantidade"])],
        textposition="outside", cliponaxis=False,
        customdata=resumo[["completo", "quantidade"]],
        hovertemplate="<b>%{customdata[0]}</b><br>%{x:.1f}% · %{customdata[1]} respostas<extra></extra>",
    ))
    figura.update_yaxes(autorange="reversed", showgrid=False)
    figura.update_xaxes(visible=False, range=[0, max(resumo["percentual"].max() * 1.45, 12)])
    figura.update_layout(title=titulo_grafico(titulo, subtitulo), bargap=.32, showlegend=False)
    return apply_layout(figura, altura or 150 + 62 * len(resumo))


def grafico_colunas(resumo: pd.DataFrame, titulo: str, subtitulo: str, cores: list[str] | None = None, altura: int = 500) -> go.Figure:
    """Barras verticais com rótulos quebrados."""
    figura = go.Figure(go.Bar(
        x=resumo["resposta"].map(lambda valor: quebrar(valor, 14)), y=resumo["percentual"],
        marker=dict(color=cores or cores_destaque(resumo), cornerradius=4),
        text=[f"<b>{pct(p)}</b><br>({q})" for p, q in zip(resumo["percentual"], resumo["quantidade"])],
        textposition="outside", cliponaxis=False, customdata=resumo["completo"],
        hovertemplate="<b>%{customdata}</b><br>%{y:.1f}%<extra></extra>",
    ))
    figura.update_yaxes(visible=False, range=[0, resumo["percentual"].max() * 1.3])
    figura.update_layout(title=titulo_grafico(titulo, subtitulo), bargap=.35, showlegend=False)
    return apply_layout(figura, altura)


def grafico_rosca(resumo: pd.DataFrame, titulo: str, subtitulo: str, n: int) -> go.Figure:
    """Gráfico de rosca para perguntas de escolha única."""
    cores = [COR_DESTAQUE, "#60A5FA", "#F59E0B", "#10B981", "#A78BFA", "#94A3B8"]
    figura = go.Figure(go.Pie(
        labels=resumo["resposta"], values=resumo["quantidade"], hole=.6, sort=False, direction="clockwise",
        marker=dict(colors=cores[:len(resumo)], line=dict(color="white", width=2)),
        textinfo="percent", textfont=dict(size=17), customdata=resumo["completo"],
        hovertemplate="<b>%{customdata}</b><br>%{percent} · %{value} respostas<extra></extra>",
    ))
    figura.update_layout(title=titulo_grafico(titulo, subtitulo), showlegend=True,
                         legend=dict(orientation="v", x=1.02, y=.5, font=dict(size=15)),
                         annotations=[dict(text=f"<b>{n}</b><br>respondentes", x=.5, y=.5, xref="paper", yref="paper", showarrow=False, font=dict(size=18, color=COLORS["title"]))])
    return apply_layout(figura, 480)


# -----------------------------------------------------------------------------
# Páginas
# -----------------------------------------------------------------------------
def bloco(titulo: str, descricao: str) -> None:
    """Título de bloco com uma descrição curta embaixo."""
    st.markdown(f'<div class="bloco-titulo">{titulo}</div><div class="bloco-desc">{descricao}</div>', unsafe_allow_html=True)


def titulo_html(titulo: str, subtitulo: str) -> None:
    st.markdown(f"<div class='grafico-titulo'><b>{titulo}</b><br><span style='color:#64748B'>{subtitulo}</span></div>", unsafe_allow_html=True)


def rotulo_valor(percentual: float, quantidade: int) -> str:
    return f"{pct(percentual)}  ({quantidade})"


def barras_visao(resumo: pd.DataFrame, cores: list[str], altura: int, horizontal: bool) -> None:
    """Barras com cantos arredondados e trilho cinza de fundo (Plotly), usadas na Visão geral."""
    percentuais = [float(v) for v in resumo["percentual"]]
    maximo = max(percentuais) if percentuais else 1.0
    limite = maximo * (1.55 if horizontal else 1.3)
    if horizontal:
        categorias = [quebrar(valor, 20) for valor in resumo["resposta"]]
        rotulos = [f"<b>{pct(v)}</b>  ({q})" for v, q in zip(percentuais, resumo["quantidade"])]
    else:
        categorias = [quebrar(valor, 14) for valor in resumo["resposta"]]
        rotulos = [f"<b>{pct(v)}</b><br>({q})" for v, q in zip(percentuais, resumo["quantidade"])]
    eixo = dict(y=categorias, orientation="h") if horizontal else dict(x=categorias)
    figura = go.Figure()
    # trilho: barra cinza até o fim do eixo, atrás da barra de dados
    figura.add_bar(**eixo, **({"x": [limite] * len(categorias)} if horizontal else {"y": [limite] * len(categorias)}),
                   marker=dict(color="#F1F5F9", cornerradius=6), hoverinfo="skip", showlegend=False)
    figura.add_bar(**eixo, **({"x": percentuais} if horizontal else {"y": percentuais}),
                   marker=dict(color=cores, cornerradius=6), text=rotulos, textposition="outside", cliponaxis=False,
                   textfont=dict(size=13, color="#0F172A"), customdata=resumo["completo"], showlegend=False,
                   hovertemplate="<b>%{customdata}</b><extra></extra>")
    figura.update_layout(barmode="overlay", bargap=.38 if horizontal else .32, margin=dict(l=4, r=12, t=10, b=4))
    if horizontal:
        figura.update_xaxes(visible=False, range=[0, limite])
        figura.update_yaxes(autorange="reversed", showgrid=False)
    else:
        figura.update_yaxes(visible=False, range=[0, limite])
    apply_layout(figura, altura)
    figura.update_xaxes(tickfont=dict(size=13))
    figura.update_yaxes(tickfont=dict(size=13))
    figura.update_layout(margin=dict(l=4, r=12, t=10, b=4))
    mostrar(figura)


def resumo_perfil(dataframe: pd.DataFrame, tipo: str) -> pd.DataFrame:
    n = len(dataframe)
    if tipo == "etapa":
        resumo = dataframe["serie"].value_counts().rename_axis("completo").reset_index(name="quantidade")
        resumo["resposta"] = [f"{rotulo_curto(serie)} · {faixa_etaria(serie)}" for serie in resumo["completo"]]
        resumo = resumo.assign(_ordem=resumo["completo"].map(ordem_serie)).sort_values("_ordem").drop(columns="_ordem")
    else:
        resumo = dataframe["escola"].value_counts().rename_axis("completo").reset_index(name="quantidade")
        resumo["resposta"] = resumo["completo"].map(nome_escola)
    resumo["percentual"] = (resumo["quantidade"] / n * 100).round(2)
    return resumo.reset_index(drop=True)


def pagina_visao_geral(dataframe: pd.DataFrame) -> None:
    cabecalho("01 / 04 · EduIA Analytics", "Visão geral")
    filtros = st.columns([2, 1.4])
    with filtros[0]:
        escola = st.selectbox("Instituição", ["Todas"] + opcoes(dataframe, "escola"), format_func=lambda valor: valor if valor == "Todas" else nome_escola(valor))
    with filtros[1]:
        etapa = st.segmented_control("Etapa", ["Todas"] + ETAPAS, default="Todas") or "Todas"
    dados = dataframe if escola == "Todas" else dataframe[dataframe["escola"] == escola]
    dados = dados if etapa == "Todas" else dados[dados["etapa"] == etapa]
    if dados.empty:
        st.warning("Não há respostas para esse filtro.")
        return
    n = len(dados)

    usam = 100 - percentual_que_comeca(dados["frequencia"], "nao_utilizo")
    medidores = [
        ("Usam IA 3 ou mais vezes na semana", percentual_uso_frequente(dados["frequencia"]), "#60A5FA"),
        ("Sentem que a IA atrapalha o próprio raciocínio", percentual_que_comeca(dados["pensamento"], "sim", "um_pouco"), "#FBBF24"),
        ("Dizem que o professor proíbe a IA", percentual_que_comeca(dados["reacao_professor"], "proibem"), "#F87171"),
    ]
    barras = "".join(f'<div><div class="meter-top"><span>{rotulo}</span><b>{pct(valor)}</b></div>'
                     f'<div class="meter-bar"><i style="width:{valor:.2f}%;background:{cor}"></i></div></div>' for rotulo, valor, cor in medidores)
    recorte = "" if escola == "Todas" else f" · {nome_escola(escola)}"
    recorte += "" if etapa == "Todas" else f" · {etapa}"
    st.markdown(f'<div class="hero"><div class="hero-main"><div class="hero-eyebrow">{n} estudantes · {dados["escola"].nunique()} escolas estaduais · Curitiba – PR{recorte}</div>'
                f'<div class="hero-num">{pct(usam)}</div><div class="hero-txt">dos alunos já usam IA para estudar</div></div>'
                f'<div class="hero-side">{barras}</div></div>', unsafe_allow_html=True)

    altura = 360
    linha1 = st.columns(2, gap="large")
    with linha1[0]:
        resumo, _ = resumir_pergunta(dados, "pergunta_8")
        titulo_html("IA ou professor: quem explica melhor?", f"Q8 · “{texto_pergunta('pergunta_8')}” · {subtitulo_amostra(n)}")
        barras_visao(resumo, cores_destaque(resumo), altura, False)
    with linha1[1]:
        resumo, _ = resumir_pergunta(dados, "pergunta_3")
        resumo = resumo.sort_values("quantidade", ascending=False).reset_index(drop=True)
        titulo_html("Para que os alunos usam a IA", f"Q3 · “{texto_pergunta('pergunta_3')}” · {subtitulo_amostra(n)}")
        barras_visao(resumo, [COR_DESTAQUE] + [COR_BASE] * (len(resumo) - 1), altura, True)
    bloco("Perfil da amostra", "Quem respondeu a pesquisa: em que ano estão e de qual escola são.")
    linha2 = st.columns(2, gap="large")
    with linha2[0]:
        resumo = resumo_perfil(dados, "etapa")
        titulo_html("Em que ano estão", f"Seção 4.1 · {subtitulo_amostra(n)}")
        barras_visao(resumo, [COR_DESTAQUE] * len(resumo), altura, False)
    with linha2[1]:
        resumo = resumo_perfil(dados, "escola")
        titulo_html("De qual escola são", f"Seção 4.1 · {subtitulo_amostra(n)}")
        barras_visao(resumo, [COLORS["purple"]] * len(resumo), altura, True)
    if dados["escola"].str.contains("Getúlio").any():
        st.caption("C. E. Getúlio Vargas: estudantes abordados perto de outra escola participante, sem visita à instituição.")
    rodape(dataframe)


def pagina_perguntas(dataframe: pd.DataFrame) -> None:
    """Análise individual de cada pergunta do questionário."""
    cabecalho("02 / 04 · Questionário", "Perguntas e Respostas")
    controles = st.columns([2.4, 1])
    with controles[0]:
        escolhida = st.selectbox("Pergunta", list(PERGUNTAS), format_func=lambda chave: PERGUNTAS[chave])
    with controles[1]:
        filtro_escola = st.selectbox("Instituição", ["Todas"] + opcoes(dataframe, "escola"), format_func=lambda valor: valor if valor == "Todas" else nome_escola(valor))
    filtrado = dataframe if filtro_escola == "Todas" else dataframe[dataframe["escola"] == filtro_escola]
    resumo, multipla = resumir_pergunta(filtrado, escolhida)
    n = len(filtrado)
    st.markdown(f"<div class='pergunta'><div class='eyebrow'>Pergunta {escolhida[-1]}</div><h2>{PERGUNTAS[escolhida][3:]}</h2></div>", unsafe_allow_html=True)
    if resumo.empty:
        st.warning("Não há respostas para esta pergunta no recorte selecionado.")
        return

    principal = resumo.loc[resumo["quantidade"].idxmax()]

    tipos = ["Barras horizontais", "Barras verticais"] + ([] if multipla else ["Rosca"])
    tipo = st.radio("Tipo de gráfico", tipos, horizontal=True, key=f"tipo_{escolhida}")
    titulo = f"{pct(principal['percentual'])} {'citaram' if multipla else 'responderam'} “{principal['resposta']}”"
    subtitulo = subtitulo_amostra(n, multipla)
    if tipo == "Barras verticais":
        mostrar(grafico_colunas(resumo, titulo, subtitulo))
    elif tipo == "Rosca":
        mostrar(grafico_rosca(resumo, titulo, subtitulo, n))
    else:
        mostrar(grafico_barras(resumo, titulo, subtitulo))

    if INTERPRETACOES.get(escolhida):
        caixa("Interpretação dos autores", INTERPRETACOES[escolhida], autores=True)
    with st.expander("Tabela de dados"):
        st.dataframe(resumo[["completo", "quantidade", "percentual"]].rename(columns={"completo": "Resposta", "quantidade": "Quantidade", "percentual": "Percentual (%)"}), width="stretch", hide_index=True)


def leitura_automatica(resumo: pd.DataFrame, multipla: bool) -> str:
    """Descrição objetiva do resultado, sem interpretar além dos números."""
    ranking = resumo.sort_values("quantidade", ascending=False).reset_index(drop=True)
    primeira = ranking.iloc[0]
    if multipla:
        texto = f"“{primeira['resposta']}” foi citada por <b>{pct(primeira['percentual'])}</b> dos estudantes"
        if len(ranking) > 1:
            texto += f", seguida de “{ranking.iloc[1]['resposta']}” ({pct(ranking.iloc[1]['percentual'])})"
        return texto + ". Como era possível marcar mais de uma opção, os percentuais somam mais de 100%."
    texto = f"A resposta mais frequente foi “{primeira['resposta']}”, com <b>{pct(primeira['percentual'])}</b>"
    if len(ranking) > 1:
        segunda = ranking.iloc[1]
        texto += f", seguida de “{segunda['resposta']}” ({pct(segunda['percentual'])}). Juntas, somam <b>{pct((primeira['quantidade'] + segunda['quantidade']) / resumo['quantidade'].sum() * 100)}</b> das respostas"
    texto += "."
    if primeira["percentual"] < 50:
        texto += " Nenhuma resposta alcança a maioria absoluta."
    return texto


ETAPAS = ["Ensino Fundamental", "Ensino Médio"]
DESCRICAO_ETAPA = {"Ensino Fundamental": "6º ao 9º ano", "Ensino Médio": "1ª a 3ª série"}
CORES_FREQUENCIA = {"Não utilizo": "#CBD5E1", "Raramente (1–2x/mês)": "#BFDBFE", "Às vezes (1–2x/sem.)": "#93C5FD", "Frequentemente (3–4x/sem.)": "#3B82F6", "Sim, com frequência": "#2563EB", "Sempre": "#1E3A8A"}
CORES_FINALIDADE = {"Resolver exercícios e praticar": "#1D4ED8", "Obter ideias e rascunhos": "#F59E0B", "Economizar tempo": "#DC2626", "Tirar dúvidas e revisar": "#10B981", "Não utilizo": "#CBD5E1"}
CORES_ATIVIDADE = {"Nunca": "#CBD5E1", "Raro (1 vez)": "#BFDBFE", "Pontual (2+ vezes)": "#60A5FA", "Sim, com frequência": "#1D4ED8"}
CORES_CLARAS = {"#CBD5E1", "#BFDBFE", "#93C5FD", "#60A5FA", "#F59E0B"}


def grafico_empilhado(base: pd.DataFrame, linha: str, coluna: str, ordem_linhas: list[str], cores: dict[str, str], titulo: str, subtitulo: str, rotulos_linha: dict[str, str] | None = None) -> tuple[go.Figure, pd.DataFrame]:
    """Barras 100% empilhadas: distribuição de `coluna` dentro de cada grupo de `linha`."""
    contagem = pd.crosstab(base[linha], base[coluna])
    percentuais = contagem.div(contagem.sum(axis=1), axis=0) * 100
    linhas = [valor for valor in ordem_linhas if valor in contagem.index]
    rotulos_linha = rotulos_linha or {}
    eixo = [f"{quebrar(rotulos_linha.get(valor, valor), 26)}<br><span style='font-size:13px;color:#64748B'>n = {int(contagem.loc[valor].sum())}</span>" for valor in linhas]
    figura = go.Figure()
    for categoria, cor in cores.items():
        if categoria not in contagem.columns:
            continue
        valores = [float(percentuais.loc[valor, categoria]) for valor in linhas]
        quantidades = [int(contagem.loc[valor, categoria]) for valor in linhas]
        figura.add_bar(name=categoria, y=eixo, x=valores, orientation="h", marker=dict(color=cor, line=dict(color="white", width=1)),
                       text=[pct(valor) if valor >= 7 else "" for valor in valores], textposition="inside", insidetextanchor="middle", textangle=0,
                       textfont=dict(color="#0F172A" if cor in CORES_CLARAS else "white", size=15), customdata=quantidades,
                       hovertemplate=f"<b>{categoria}</b><br>%{{x:.1f}}% · %{{customdata}} respostas<extra></extra>")
    figura.update_layout(barmode="stack", bargap=.3, title=titulo_grafico(titulo, subtitulo),
                         legend=dict(orientation="h", y=-.08, yanchor="top", x=0, font=dict(size=14), traceorder="normal"))
    figura.update_xaxes(visible=False, range=[0, 100])
    figura.update_yaxes(autorange="reversed")
    tabela = contagem.loc[linhas].copy()
    for categoria in tabela.columns:
        tabela[f"{categoria} (%)"] = percentuais.loc[linhas, categoria].round(2)
    tabela.insert(0, "Total", contagem.loc[linhas].sum(axis=1))
    apply_layout(figura, 230 + 78 * len(linhas))
    # legenda presa ao rodapé da figura: não invade as barras quando o gráfico é desenhado numa aba escondida
    figura.update_layout(margin=dict(b=70), legend=dict(yref="container", y=0, yanchor="bottom", x=0))
    return figura, tabela.reset_index().rename(columns={linha: "Grupo"})


def mostrar_tabela_cruzamento(tabela: pd.DataFrame) -> None:
    with st.expander("Ver tabela"):
        st.dataframe(tabela, width="stretch", hide_index=True)


def base_cruzamentos(dataframe: pd.DataFrame) -> pd.DataFrame:
    """Acrescenta os rótulos curtos usados nos cruzamentos."""
    return dataframe.assign(
        freq=dataframe["frequencia"].map(rotulo_curto), fin=dataframe["finalidade"].map(rotulo_curto),
        dep=dataframe["pensamento"].map(rotulo_curto), reacao=dataframe["reacao_professor"].map(rotulo_curto),
        ativ=dataframe["atividade_ia"].map(rotulo_curto),
    )


ROTULOS_ETAPA = {etapa: f"{etapa} ({DESCRICAO_ETAPA[etapa]})" for etapa in ETAPAS}
ORDEM_USO = [valor for valor in ORDEM_RESPOSTAS["pergunta_1"] if valor != "Não utilizo"][::-1]
ORDEM_REACAO = ["Proíbem e penalizam", "Não comentam", "Aceitam, sem copia e cola", "Incentivam o uso correto"]


@st.cache_data(show_spinner=False)
def comparar_abas(caminho: str, modificado_em: float, versao: int = VERSAO_DADOS) -> list[tuple[str, int]]:
    """Conta as respostas alteradas da aba Principal (original) para a Tratativas."""
    abas = {normalizar_nome(nome): tabela for nome, tabela in pd.read_excel(caminho, sheet_name=None, engine="openpyxl").items()}
    if "principal" not in abas or "tratativas" not in abas:
        return []
    original, tratada = abas["principal"].dropna(how="all"), abas["tratativas"].dropna(how="all")
    alteracoes = []
    for coluna in original.columns:
        if coluna in tratada.columns and len(original) == len(tratada):
            diferentes = int((original[coluna].astype(str).str.strip().values != tratada[coluna].astype(str).str.strip().values).sum())
            if diferentes:
                alteracoes.append((str(coluna), diferentes))
    return alteracoes


def pagina_secao_42(dataframe: pd.DataFrame, compacto: bool = False) -> None:
    cabecalho("Seção 5.3 · Uso por ano de ensino", "Frequência de utilização de IA por diferentes anos de ensino", "Quem usa mais IA: a galera do Fundamental ou a do Médio?", compacto=compacto)
    perguntas_cruzadas("pergunta_1", ANO_ESCOLAR)
    base = base_cruzamentos(dataframe)
    uso = {etapa: percentual_uso_frequente(base.loc[base["etapa"] == etapa, "frequencia"]) for etapa in ETAPAS}
    for coluna, etapa in zip(st.columns(2), ETAPAS):
        with coluna:
            kpi(f"Uso frequente · {etapa.replace('Ensino ', '')}", pct(uso[etapa]), COLORS["purple"] if etapa == "Ensino Fundamental" else COLORS["blue"])
    figura, tabela = grafico_empilhado(base, "etapa", "freq", ETAPAS, CORES_FREQUENCIA, "No Ensino Médio, a IA é bem mais frequente", "Q1 × etapa de ensino", ROTULOS_ETAPA)
    mostrar(figura)
    mostrar_tabela_cruzamento(tabela)
    if not compacto:
        rodape(dataframe)


def pagina_secao_421(dataframe: pd.DataFrame, compacto: bool = False) -> None:
    cabecalho("Seção 5.3.1 · Uso × finalidade", "Cruzamento entre a frequência do uso de IA e a finalidade principal de utilização escolar", "Quem usa IA com mais frequência usa para quê?", compacto=compacto)
    perguntas_cruzadas("pergunta_1", "pergunta_3")
    base = base_cruzamentos(dataframe)
    usuarios = base[base["freq"] != "Não utilizo"]
    geral = usuarios["fin"].value_counts()
    figura, tabela = grafico_empilhado(usuarios, "freq", "fin", ORDEM_USO, CORES_FINALIDADE, f"O preferido é “{geral.index[0].lower()}”", f"Q1 × Q3 · quem usa IA (n = {len(usuarios)})")
    mostrar(figura)
    mostrar_tabela_cruzamento(tabela)
    if not compacto:
        rodape(dataframe)


def pagina_secao_422(dataframe: pd.DataFrame, compacto: bool = False) -> None:
    cabecalho("Seção 5.3.2 · Uso × dependência", "Frequência de utilização da inteligência artificial e percepção de dependência", "Quanto mais a pessoa usa IA, mais sente que depende dela?", compacto=compacto)
    perguntas_cruzadas("pergunta_1", "pergunta_7")
    base = base_cruzamentos(dataframe)
    dependencia = {etapa: percentual_que_comeca(base.loc[base["etapa"] == etapa, "pensamento"], "sim", "um_pouco") for etapa in ETAPAS}
    for coluna, etapa in zip(st.columns(2), ETAPAS):
        with coluna:
            kpi(f"Sentem dependência · {etapa.replace('Ensino ', '')}", pct(dependencia[etapa]), COLORS["orange"])
    usuarios = base[(base["freq"] != "Não utilizo") & base["dep"].isin(CORES_PENSAMENTO)]
    figura, tabela = grafico_empilhado(usuarios, "freq", "dep", ORDEM_USO, CORES_PENSAMENTO, "Quem usa mais, sente mais dependência", f"Q1 × Q7 · quem usa IA (n = {len(usuarios)})")
    mostrar(figura)
    mostrar_tabela_cruzamento(tabela)
    if not compacto:
        rodape(dataframe)


def pagina_secao_533(dataframe: pd.DataFrame, compacto: bool = False) -> None:
    cabecalho("Seção 5.3.3 · Uso × idade", "Percentual da frequência de uso de IA em relação à idade dos alunos entrevistados", "Será que os alunos mais velhos usam mais IA?", compacto=compacto)
    perguntas_cruzadas("pergunta_1", ANO_ESCOLAR)
    base = dataframe.assign(classe=classe_frequencia(dataframe["frequencia"]), faixa=dataframe["serie"].map(faixa_etaria))
    contagem = pd.crosstab(base["faixa"], base["classe"])
    percentuais = contagem.div(contagem.sum(axis=1), axis=0) * 100
    faixas = [faixa for faixa in FAIXAS_ETARIAS if faixa in percentuais.index]
    eixo = [f"{faixa}<br><span style='font-size:13px;color:#64748B'>n = {int(contagem.loc[faixa].sum())}</span>" for faixa in faixas]
    figura = go.Figure()
    for classe in CLASSES_FREQUENCIA:
        if classe not in percentuais.columns:
            continue
        valores = [float(percentuais.loc[faixa, classe]) for faixa in faixas]
        figura.add_scatter(x=eixo, y=valores, mode="lines+markers+text", name=classe, line=dict(color=CORES_CLASSE[classe], width=4 if classe != "Não utilizo" else 2, dash="solid" if classe != "Não utilizo" else "dot"),
                           marker=dict(size=11), text=[pct(valor) for valor in valores], textposition="top center", textfont=dict(size=15, color=CORES_CLASSE[classe]),
                           hovertemplate=f"<b>{classe}</b><br>%{{x}}<br>%{{y:.1f}}%<extra></extra>")
    figura.update_yaxes(range=[0, 100], ticksuffix="%", title="Percentual na faixa etária", showgrid=True)
    inicio, fim = faixas[0], faixas[-1]
    figura.update_layout(title=titulo_grafico(f"Quanto mais velho, mais usa: de {pct(percentuais.loc[inicio, CLASSES_FREQUENCIA[0]])} para {pct(percentuais.loc[fim, CLASSES_FREQUENCIA[0]])}", "Q1 × faixa etária estimada pelo ano escolar"),
                         legend=dict(orientation="h", y=-.2, x=0))
    apply_layout(figura, 520)
    figura.update_layout(margin=dict(b=70), legend=dict(yref="container", y=0, yanchor="bottom", x=0))
    mostrar(figura)
    tabela = contagem.loc[faixas].copy()
    for classe in tabela.columns:
        tabela[f"{classe} (%)"] = percentuais.loc[faixas, classe].round(2)
    tabela.insert(0, "Total", contagem.loc[faixas].sum(axis=1))
    mostrar_tabela_cruzamento(tabela.reset_index().rename(columns={"faixa": "Faixa etária"}))
    if not compacto:
        rodape(dataframe)


def pagina_secao_423(dataframe: pd.DataFrame, compacto: bool = False) -> None:
    cabecalho("Seção 5.4 · Professores × atividades", "Relação entre a reação dos professores e a proposição de atividades envolvendo IA", "O jeito do professor lidar com a IA muda as atividades que ele passa?", compacto=compacto)
    perguntas_cruzadas("pergunta_5", "pergunta_6")
    base = base_cruzamentos(dataframe)
    proibem = base[base["reacao"] == ORDEM_REACAO[0]]["ativ"]
    incentivam = base[base["reacao"] == ORDEM_REACAO[-1]]["ativ"]
    for coluna, (rotulo, valor, cor) in zip(st.columns(2), [
        ("Onde proíbem: nunca ou só 1 vez teve atividade com IA", pct(proibem.isin(["Nunca", "Raro (1 vez)"]).mean() * 100), COLORS["red"]),
        ("Onde incentivam: atividade com IA é frequente", pct((incentivam == "Sim, com frequência").mean() * 100), COLORS["blue"]),
    ]):
        with coluna:
            kpi(rotulo, valor, cor)
    figura, tabela = grafico_empilhado(base, "reacao", "ativ", ORDEM_REACAO, CORES_ATIVIDADE, "Onde a IA é proibida, quase não rola atividade com IA", "Q5 × Q6")
    mostrar(figura)
    mostrar_tabela_cruzamento(tabela)
    if not compacto:
        rodape(dataframe)


# Proficiência média por escola (Tabela 1, seção 5.5 do TCC). None = sem dado.
PROFICIENCIA = {
    "Colégio Estadual do Paraná": {"LP Fundamental": 317.5, "LP Médio": 330.41, "MAT Fundamental": 322.91, "MAT Médio": 324.59},
    "Colégio Estadual Leôncio Correia": {"LP Fundamental": 262.05, "LP Médio": 293.69, "MAT Fundamental": 272.97, "MAT Médio": 291.67},
    "Colégio Estadual Victor do Amaral": {"LP Fundamental": 269.66, "LP Médio": None, "MAT Fundamental": 260.69, "MAT Médio": None},
    "Colégio Estadual Gottlieb Mueller": {"LP Fundamental": 275.69, "LP Médio": 294.17, "MAT Fundamental": 284.67, "MAT Médio": 276.6},
    "Colégio Estadual República Oriental do Uruguai": {"LP Fundamental": 288.52, "LP Médio": 301.65, "MAT Fundamental": 293.17, "MAT Médio": 312.36},
    "Colégio Estadual Paulo Leminsky": {"LP Fundamental": 279.69, "LP Médio": 286.52, "MAT Fundamental": 275.45, "MAT Médio": 277.69},
    "Colégio Estadual Dona Branca": {"LP Fundamental": 268.76, "LP Médio": 313.09, "MAT Fundamental": 272.97, "MAT Médio": 304.63},
}


CORES_PLATAFORMAS = {"Toda semana": "#1E3A8A", "Só quando o professor pede": "#3B82F6", "Raramente": "#93C5FD", "Não utilizo": "#CBD5E1"}


def nota(valor: float | None) -> str:
    return "—" if valor is None else f"{valor:.2f}".replace(".", ",")


def pagina_proficiencia(dataframe: pd.DataFrame, compacto: bool = False) -> None:
    cabecalho("Seção 5.5 · Redação Paraná e proficiência", "Análise exploratória entre a utilização da Redação Paraná e os indicadores de proficiência escolar",
              "As escolas com notas mais altas usam mais as plataformas do Estado?", compacto=compacto)
    perguntas_cruzadas("pergunta_4", NOTAS_ESCOLAS)
    etapa = st.segmented_control("Etapa", ETAPAS, default=ETAPAS[0], key="etapa_55") or ETAPAS[0]
    nivel = etapa.split()[-1]

    # Tabela 1: proficiência das escolas visitadas na etapa escolhida, da maior para a menor em Língua Portuguesa
    linhas = [{"Escola": nome_escola(escola), "Língua Portuguesa": dados[f"LP {nivel}"], "Matemática": dados[f"MAT {nivel}"]}
              for escola, dados in PROFICIENCIA.items() if dados[f"LP {nivel}"] is not None or dados[f"MAT {nivel}"] is not None]
    tabela = pd.DataFrame(linhas).sort_values("Língua Portuguesa", ascending=False, na_position="last").reset_index(drop=True)
    ordem_prof = list(tabela["Escola"])

    base = dataframe[dataframe["etapa"] == etapa].assign(plat=lambda d: d["plataformas"].map(rotulo_curto), escola_curta=lambda d: d["escola"].map(nome_escola))
    ordem = ordem_prof + sorted(set(base["escola_curta"]) - set(ordem_prof))

    esquerda, direita = st.columns([1.25, 1.6], gap="large")
    with esquerda:
        st.markdown(f"<div class='grafico-titulo'><b>Notas de cada escola · {etapa}</b><br><span style='color:#64748B'>Tabela 1 · da maior para a menor em Língua Portuguesa</span></div>", unsafe_allow_html=True)
        st.dataframe(pd.DataFrame({"Escola": tabela["Escola"], "Português": tabela["Língua Portuguesa"].map(nota), "Matemática": tabela["Matemática"].map(nota)}),
                     width="stretch", hide_index=True)
    with direita:
        figura, tabela_uso = grafico_empilhado(base, "escola_curta", "plat", ordem, CORES_PLATAFORMAS,
                                               f"Como cada escola usa as plataformas · {etapa}",
                                               "Q4 · escolas na mesma ordem da Tabela 1")
        mostrar(figura)
        mostrar_tabela_cruzamento(tabela_uso)
    if not compacto:
        rodape(dataframe)

def relatorio_texto(dataframe: pd.DataFrame) -> str:
    """Relatório textual com todas as perguntas, para anexar ao TCC."""
    secoes = []
    for chave, enunciado in PERGUNTAS.items():
        respostas, multipla = resumir_pergunta(dataframe, chave)
        observacao = " (múltipla escolha: percentuais somam mais de 100%)" if multipla else ""
        tabela = respostas[["completo", "quantidade", "percentual"]].rename(columns={"completo": "Resposta", "quantidade": "Qtd", "percentual": "%"}).to_string(index=False)
        secoes.append(f"{enunciado}{observacao}\n{tabela}")
    corpo = "\n\n".join(secoes)
    return f"""EduIA Analytics
Relatório consolidado | Gerado em {datetime.now():%d/%m/%Y %H:%M}

{TITULO_TCC}
{SUBTITULO_TCC}

Autores: {AUTORES.replace(' · ', ' e ')}
Orientador: {ORIENTADOR}

INDICADORES GERAIS
Participantes: {len(dataframe)}
Instituições: {dataframe['escola'].nunique()}
Usam IA 3+ vezes por semana: {pct(percentual_uso_frequente(dataframe['frequencia']))}
Sentem que a IA reduz o raciocínio (sim ou um pouco): {pct(percentual_que_comeca(dataframe['pensamento'], 'sim', 'um_pouco'))}

RESPOSTAS POR PERGUNTA

{corpo}
"""


def pdf_graficos(dataframe: pd.DataFrame) -> bytes | None:
    """PDF com um gráfico por pergunta (requer o pacote kaleido e um navegador Chrome/Edge)."""
    try:
        from plotly.subplots import make_subplots

        chaves = list(PERGUNTAS)
        figura = make_subplots(rows=len(chaves), cols=1, subplot_titles=[quebrar(PERGUNTAS[chave], 95) for chave in chaves], vertical_spacing=.045)
        for linha, chave in enumerate(chaves, start=1):
            resumo, _ = resumir_pergunta(dataframe, chave)
            figura.add_bar(row=linha, col=1, x=resumo["percentual"], y=resumo["resposta"], orientation="h", marker_color=cores_destaque(resumo),
                           text=resumo["percentual"].map(pct), textposition="outside", cliponaxis=False, showlegend=False)
            figura.update_yaxes(autorange="reversed", row=linha, col=1)
            figura.update_xaxes(range=[0, 115], visible=False, row=linha, col=1)
        figura.update_annotations(font=dict(size=13, family=FONT_FAMILY))
        figura.update_layout(title=f"EduIA Analytics – Respostas do questionário (n = {len(dataframe)})", width=1000, height=3400,
                             font=dict(family=FONT_FAMILY, size=13), margin=dict(l=230, r=40, t=90, b=40), plot_bgcolor="white")
        return figura.to_image(format="pdf")
    except Exception:
        return None


def pagina_exportacao(dataframe: pd.DataFrame, compacto: bool = False) -> None:
    if not compacto:
        cabecalho("Material de apoio", "Exportação")
    colunas = st.columns(3)
    with colunas[0]:
        st.download_button("Relatório (TXT)", relatorio_texto(dataframe), file_name="relatorio_eduia_analytics.txt", mime="text/plain", width="stretch")
    with colunas[1]:
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as escritor:
            dataframe.drop(columns=list(CAMPOS_PERGUNTA)).rename(columns=PERGUNTAS).to_excel(escritor, index=False, sheet_name="Respostas")
            for chave in PERGUNTAS:
                resumir_pergunta(dataframe, chave)[0][["completo", "quantidade", "percentual"]].to_excel(escritor, index=False, sheet_name=f"Pergunta {chave[-1]}")
        st.download_button("Planilha com resumos (Excel)", buffer.getvalue(), file_name="eduia_resultados.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
    with colunas[2]:
        if st.button("Gerar PDF dos gráficos", width="stretch"):
            with st.spinner("Gerando PDF..."):
                st.session_state["pdf_graficos"] = pdf_graficos(dataframe)
            if st.session_state["pdf_graficos"] is None:
                st.warning("Não foi possível gerar o PDF. Verifique se o pacote kaleido está instalado (`pip install kaleido`).")
        if st.session_state.get("pdf_graficos"):
            st.download_button("Baixar PDF", st.session_state["pdf_graficos"], file_name="eduia_graficos.pdf", mime="application/pdf", width="stretch")
    st.caption("Cada gráfico também pode ser salvo como imagem: passe o mouse sobre ele e use o ícone de câmera.")


def pagina_cruzamentos(dataframe: pd.DataFrame) -> None:
    cabecalho("03 / 04 · Capítulo 5", "Cruzamentos", "Escolha a análise nas abas. A numeração segue as seções do TCC.")
    abas = st.tabs(["5.3 Uso por ano de ensino", "5.3.1 Uso × finalidade", "5.3.2 Uso × dependência", "5.3.3 Uso × idade", "5.4 Professores × atividades", "5.5 Redação Paraná e proficiência"])
    for aba, pagina in zip(abas, [pagina_secao_42, pagina_secao_421, pagina_secao_422, pagina_secao_533, pagina_secao_423, pagina_proficiencia]):
        with aba:
            pagina(dataframe, compacto=True)


def pagina_sobre(dataframe: pd.DataFrame) -> None:
    cabecalho("04 / 04 · TCC 2026", "Sobre a pesquisa")
    st.markdown(f'''<div class="sobre-capa"><h2>{TITULO_TCC}</h2><div class="sub">{SUBTITULO_TCC}</div>
        <div class="meta">{AUTORES}</div><div class="meta">Orientador: {ORIENTADOR}</div><div class="meta">{CURSO} · {INSTITUICAO}</div>
        <div class="chips">{"".join(f'<span class="chip">{palavra}</span>' for palavra in PALAVRAS_CHAVE)}</div></div>''', unsafe_allow_html=True)

    arquivo_tcc = Path(__file__).with_name("docs") / "TCC.pdf"
    if arquivo_tcc.exists():
        st.download_button("Baixar o TCC completo (PDF)", arquivo_tcc.read_bytes(), file_name="TCC_Impactos_da_IA_no_Desempenho_Escolar.pdf",
                           mime="application/pdf", icon=":material/download:", type="primary")
        st.markdown("<div style='height:.6rem'></div>", unsafe_allow_html=True)

    n, escolas = len(dataframe), dataframe["escola"].nunique()
    fichas = [
        ("Tipo de estudo", "Estudo de caso exploratório", "Abordagem qualiquantitativa."),
        ("Amostra", f"{n} estudantes · {escolas} escolas", "Escolas estaduais de Curitiba com IDEB acima da média estadual; 7 visitadas."),
        ("Coleta", "Questionário com 8 perguntas", "Google Forms por QR Code ou registro manual, no 2º semestre de 2026."),
        ("Análise", "Frequências e cruzamentos", "Estatística descritiva, sem relação de causa e efeito."),
    ]
    for coluna, (rotulo, valor, detalhe) in zip(st.columns(4), fichas):
        with coluna:
            st.markdown(f'<div class="info"><div class="rot">{rotulo}</div><div class="val">{valor}</div><div class="det">{detalhe}</div></div>', unsafe_allow_html=True)

    arquivo = Path(__file__).with_name("Total_master.xlsx")
    alteracoes = comparar_abas(str(arquivo), arquivo.stat().st_mtime, VERSAO_DADOS) if arquivo.exists() else []
    padronizadas = sum(quantidade for _, quantidade in alteracoes)
    bloco("Tratamento dos dados · seção 5.1", "Etapas aplicadas às respostas antes das análises.")
    passos = [
        ("Reunião das respostas", "Formulário eletrônico e registros manuais numa única planilha."),
        ("Correção e padronização", f"{padronizadas} respostas padronizadas, sem mudar a categoria." if padronizadas else "Correção de inconsistências de preenchimento."),
        ("Unificação de grafias", "“Não utilizo” e nomes das escolas escritos de um só jeito."),
        ("Novas colunas", "Etapa de ensino, faixa etária estimada e classe de frequência de uso."),
    ]
    for coluna, (numero, (titulo, detalhe)) in zip(st.columns(4), enumerate(passos, start=1)):
        with coluna:
            st.markdown(f'<div class="passo"><span class="num">{numero:02d}</span><div class="tit">{titulo}</div><div class="det">{detalhe}</div></div>', unsafe_allow_html=True)

    faixas = dataframe.groupby("serie").size().rename("Respondentes").reset_index()
    faixas = faixas.assign(_ordem=faixas["serie"].map(ordem_serie)).sort_values("_ordem").drop(columns="_ordem")
    faixas.insert(1, "Faixa etária", faixas["serie"].map(faixa_etaria))
    faixas.insert(2, "Etapa", faixas["serie"].map(lambda valor: "Ensino Médio" if "medio" in normalizar_nome(valor) else "Ensino Fundamental"))
    st.markdown("<div style='height:.8rem'></div>", unsafe_allow_html=True)
    with st.expander("Ver classificação por ano escolar e faixa etária"):
        st.dataframe(faixas.rename(columns={"serie": "Ano escolar"}), width="stretch", hide_index=True)

    bloco("Exportação e código-fonte", "Baixe os resultados em relatório, planilha ou PDF, ou acesse o código no GitHub.")
    st.link_button("Código-fonte no GitHub", "https://github.com/Lucascanto-s/TCC-", icon=":material/code:")
    pagina_exportacao(dataframe, compacto=True)
    if AGRADECIMENTO:
        st.markdown('<div class="bloco-titulo">Agradecimento</div>', unsafe_allow_html=True)
        st.markdown(f'<div class="agradecimento"><div class="rot">Ao orientador</div><p>“{AGRADECIMENTO}”</p><div class="ass">{AUTORES}</div></div>', unsafe_allow_html=True)


# -----------------------------------------------------------------------------
# Navegação
# -----------------------------------------------------------------------------
PAGINAS = {
    "Visão geral": ("speedometer2", pagina_visao_geral),
    "Perguntas e Respostas": ("chat-square-text", pagina_perguntas),
    "Cruzamentos": ("diagram-3", pagina_cruzamentos),
    "Sobre a pesquisa": ("info-circle", pagina_sobre),
}


def main() -> None:
    with st.sidebar:
        st.markdown('<div class="brand"><span class="brand-mark">IA</span><span class="brand-title">EduIA Analytics</span></div><p class="brand-sub">Pesquisa escolar · Curitiba</p>', unsafe_allow_html=True)
        pagina = option_menu(
            menu_title=None,
            options=list(PAGINAS),
            icons=[icone for icone, _ in PAGINAS.values()],
            default_index=0,
            styles={
                "container": {"padding": "0!important", "background-color": "#0F172A"},
                "icon": {"color": "#93C5FD", "font-size": "18px"},
                "nav-link": {"color": "#E2E8F0", "font-size": "15px", "font-weight": "500", "text-align": "left", "margin": "2px 0", "padding": "9px 12px", "border-radius": "8px", "--hover-color": "#1E293B"},
                "nav-link-selected": {"background-color": "#1D4ED8", "color": "#FFFFFF", "font-weight": "700"},
            },
        )
        st.divider()
        modo_apresentacao = st.toggle("Modo apresentação", value=True, help="Esconde notas e rodapés e aumenta o espaço dos gráficos.")
        st.caption(f"TCC · {CURSO}")
    if modo_apresentacao:
        st.markdown("<style>.page-lead, .rodape, [data-testid='stCaptionContainer'] { display: none !important; } .block-container { padding-top: 3rem; max-width: 100%; }</style>", unsafe_allow_html=True)
    dataframe = carregar_dados()
    PAGINAS[pagina][1](dataframe)


if __name__ == "__main__":
    main()
