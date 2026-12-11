"""
Relatórios recorrentes - modo da aba 10 (Construção de Relatórios).

Relatórios prontos que enviamos com recorrência para clientes específicos. Cada um reproduz o
notebook que era rodado à mão:

  - Acessos da Biolab (relatorio_acesso_auth): base exportada do Auth -> last_login, nome,
    sobrenome e username, sem usuários da Mindsight, do acesso mais recente para o mais antigo.
  - Comunicados da JD Consultores (ATUALIZACAO_CONTROLE, parte "Relatório de Comunicados"):
    quem visualizou cada comunicado do People Hub.
  - Anotações e Feedbacks da Somos Global (RELATORIO_ANOTACOES_FEEDBACKS_SOMOS_SINGLO):
    feedbacks e anotações com remetente, destinatário, status, e-mail, área e área pai,
    um Excel por tenant (Somos Global e Singlo), com filtro opcional por área pai e mês.

Para criar um relatório novo: acrescente o nome em RELATORIOS e uma função render_<relatorio>.
"""

import html
import re
from datetime import date

import pandas as pd
import requests
import streamlit as st

from functions import *

MIME_EXCEL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
REL_BIOLAB = "Relatório de Acessos da Biolab"
REL_JD = "Relatório de Comunicados da JD Consultores"
REL_SOMOS = "Relatório de Anotações e Feedbacks da Somos Global"
RELATORIOS = [REL_BIOLAB, REL_JD, REL_SOMOS]


# =============================================================================
# FUNÇÕES DE APOIO
# =============================================================================
def _texto(valor):
    if isinstance(valor, (list, dict)):
        return ''
    if valor is None or (not isinstance(valor, str) and pd.isna(valor)):
        return ''
    texto = str(valor).strip()
    if texto.endswith('.0') and texto[:-2].isdigit():
        texto = texto[:-2]
    return '' if texto.lower() in ('nan', 'none', 'nat', 'null') else texto


def _id(valor):
    """Id numérico de um valor ou de uma URL da API (.../123/ -> '123'). Em lista, usa o 1º item."""
    if isinstance(valor, list):
        valor = valor[0] if valor else ''
    texto = _texto(valor)
    m = re.search(r'/(\d+)/?$', texto)
    return m.group(1) if m else texto


def _sem_html(valor):
    """Tira as tags HTML (ex.: <b>RG:</b> 123<br />) e mantém as quebras de linha."""
    texto = valor if isinstance(valor, str) else _texto(valor)
    if not texto:
        return ''
    texto = re.sub(r'(?i)<\s*br\s*/?\s*>|</\s*(p|div|li)\s*>', '\n', texto)
    texto = html.unescape(re.sub(r'<[^>]+>', '', texto))
    linhas = [" ".join(l.split()) for l in texto.replace('\r', '').split('\n')]
    return "\n".join(l for l in linhas if l).strip()


def _competencias(valor):
    if isinstance(valor, list):
        nomes = [str(c.get('name')) for c in valor if isinstance(c, dict) and c.get('name')]
        return '; '.join(nomes)
    return ''


def _data_hora(serie):
    """AAAA-MM-DD HH:MM:SS (como nos notebooks)."""
    d = pd.to_datetime(serie, errors='coerce', utc=False, format='mixed')
    return d.dt.strftime('%Y-%m-%d %H:%M:%S').fillna('')


def _data_publicacao(valor):
    texto = _texto(valor)
    if re.match(r'^\d{4}-\d{2}-\d{2}', texto):
        return pd.to_datetime(texto[:10], format='%Y-%m-%d', errors='coerce')
    return pd.to_datetime(texto, dayfirst=True, errors='coerce')


def _excel(abas):
    return gerar_excel_multi_abas(abas)


def _hub_direto(tenant, endpoint, token):
    """
    Busca um endpoint do People Hub direto pela URL (alguns, como announcements, não seguem a
    paginação padrão da biblioteca). Aceita lista simples ou resposta paginada (results/next).
    """
    url = f"https://hub.mindsight.com.br/{tenant}/api/v1/{endpoint.strip('/')}/"
    headers = {"Authorization": f"Token {token}"}
    linhas = []
    while url:
        try:
            resp = requests.get(url, headers=headers, timeout=120)
        except requests.RequestException as e:
            raise ErroAPI(f"Falha ao acessar o endpoint {endpoint} do People Hub: {e}")
        if resp.status_code != 200:
            raise ErroAPI(f"O endpoint {endpoint} do People Hub respondeu {resp.status_code}. "
                          "Confira o tenant e o token do Full.")
        dados = resp.json()
        if isinstance(dados, list):
            linhas.extend(dados)
            break
        if isinstance(dados, dict) and 'results' in dados:
            linhas.extend(dados['results'])
            url = dados.get('next')
        else:
            linhas.append(dados)
            break
    return pd.json_normalize(linhas) if linhas else pd.DataFrame()


# =============================================================================
# BIOLAB - ACESSOS
# =============================================================================
def montar_biolab(usuarios):
    faltando = [c for c in ['last_login', 'first_name', 'last_name', 'username'] if c not in usuarios.columns]
    if faltando:
        raise ErroAPI(f"O arquivo do Auth veio sem as colunas: {', '.join(faltando)}.")
    out = usuarios[['last_login', 'first_name', 'last_name', 'username']].copy()
    out = out[~out['username'].astype(str).str.contains('@mindsight', na=False)]
    out['last_login'] = out['last_login'].replace('', pd.NA)
    return out.sort_values(by='last_login', ascending=False, na_position='last').reset_index(drop=True).fillna('')


def render_biolab():
    st.caption("Exporte a base de usuários do Auth (Django → Users → Export → CSV) e suba aqui. O relatório "
               "traz o último acesso, nome, sobrenome e username, sem os usuários da Mindsight, do acesso mais "
               "recente para o mais antigo.")
    arquivo = st.file_uploader("Base exportada do Auth (.csv)", type=['csv'], key="arquivo_rec_biolab")
    if st.button("Gerar relatório", key="btn_rec_biolab", type="primary"):
        if arquivo is None:
            st.error("Suba a base exportada do Auth.")
        else:
            try:
                st.session_state.rec_biolab = montar_biolab(ler_csv_seguro(arquivo, como_texto=True))
            except ErroAPI as e:
                st.error(f"❌ {e}")
            except Exception as e:
                st.error(f"Ocorreu um erro ao ler o arquivo: {e}")
    df = st.session_state.get('rec_biolab')
    if df is None:
        return
    hoje = date.today().strftime('%Y-%m-%d')
    st.success(f"{len(df)} usuários no relatório.")
    st.dataframe(df, hide_index=True, width='stretch')
    st.download_button("📥 Baixar relatório (Excel)", data=_excel({'Sheet1': df}),
                       file_name=f"Relatório de Acessos - Auth - {hoje}.xlsx", mime=MIME_EXCEL,
                       key="down_rec_biolab", on_click="ignore")


# =============================================================================
# JD CONSULTORES - COMUNICADOS
# =============================================================================
def montar_comunicados(usuarios, comunicados, lidos):
    cols = ['Título do Comunicado', 'Comunicado', 'Data da Publicação', 'Quem visualizou']
    if usuarios.empty or comunicados.empty or lidos.empty:
        return pd.DataFrame(columns=cols)
    usuarios = usuarios[~usuarios['username'].astype(str).str.contains('@mindsight', na=False)].copy()
    usuarios['_id'] = usuarios['id'].map(_id)
    usuarios['Quem visualizou'] = (usuarios['first_name'].fillna('').astype(str) + ' '
                                   + usuarios['last_name'].fillna('').astype(str)).str.strip()
    lidos = lidos.copy()
    lidos['_user'] = lidos['user'].map(_id)
    col_com = 'announcement_id' if 'announcement_id' in lidos.columns else 'announcement'
    lidos['_com'] = lidos[col_com].map(_id)
    comunicados = comunicados.copy()
    comunicados['_com'] = comunicados['id'].map(_id)

    # inner: só visualizações de usuários (não Mindsight) e de comunicados que existem
    df = lidos.merge(usuarios[['_id', 'Quem visualizou']], left_on='_user', right_on='_id', how='inner')
    df = df.merge(comunicados[['_com', 'title', 'text', 'initial_date']], on='_com', how='inner')
    out = df.rename(columns={'title': 'Título do Comunicado', 'text': 'Comunicado',
                             'initial_date': 'Data da Publicação'})[cols].copy()
    out['Comunicado'] = out['Comunicado'].map(_sem_html)
    # Aceita AAAA-MM-DD e DD/MM/AAAA; ordena do mais recente e só depois formata em DD/MM/AAAA
    datas = out['Data da Publicação'].map(_data_publicacao)
    out = out.assign(_d=datas).sort_values('_d', ascending=False, na_position='last')
    out['Data da Publicação'] = out['_d'].dt.strftime('%d/%m/%Y').fillna('')
    out = out.drop(columns='_d')
    return out.reset_index(drop=True)


def render_jd():
    st.caption("Lista quem visualizou cada comunicado do People Hub, do comunicado mais recente para o mais "
               "antigo. Usuários da Mindsight ficam de fora.")
    c1, c2 = st.columns(2)
    tenant = c1.text_input("Tenant", value="jdconsultores", key="tenant_rec_jd")
    token = c2.text_input("Token do Full (People Hub)", key="token_rec_jd")
    if st.button("Gerar relatório", key="btn_rec_jd", type="primary"):
        if not tenant or not token:
            st.error("Preencha o tenant e o token do Full.")
        else:
            bar = st.progress(0, text="Obtendo os usuários do People Hub...")
            try:
                t, k = tenant.strip(), token.strip()
                usuarios = chamar_api("os usuários do People Hub", get_hub_users_api, t, k)
                bar.progress(40, text="Obtendo os comunicados...")
                comunicados = _hub_direto(t, 'announcements', k)
                bar.progress(70, text="Obtendo as visualizações dos comunicados...")
                lidos = _hub_direto(t, 'announcements_views', k)
                st.session_state.rec_jd = montar_comunicados(usuarios, comunicados, lidos)
                bar.empty()
            except ErroAPI as e:
                bar.empty()
                st.error(f"❌ Falha na comunicação com a API. {e}")
            except Exception as e:
                bar.empty()
                st.error(f"Ocorreu um erro: {e}")
    df = st.session_state.get('rec_jd')
    if df is None:
        return
    hoje = date.today().strftime('%Y-%m-%d')
    st.success(f"{len(df)} visualizações no relatório.")
    st.dataframe(df, hide_index=True, width='stretch')
    st.download_button("📥 Baixar relatório (Excel)", data=_excel({'Sheet1': df}),
                       file_name=f"{hoje}_Relatorio_Visualizacoes_Comunicados.xlsx", mime=MIME_EXCEL,
                       key="down_rec_jd", on_click="ignore")


# =============================================================================
# SOMOS GLOBAL - ANOTAÇÕES E FEEDBACKS
# =============================================================================
ORDEM_FEEDBACKS = [
    'Criada', 'Remetente', 'Status do Remetente', 'E-mail do Remetente', 'Área do Remetente',
    'Área-pai da área do remetente', 'Destinatário', 'Status do Destinatário', 'E-mail do Destinatário',
    'Área do Destinatário', 'Área-pai da área do destinatário', 'Feedback', 'Categoria', 'Competências']
ORDEM_ANOTACOES = ORDEM_FEEDBACKS[:11] + ['Anotação', 'Categoria']
TENANTS_SOMOS = [("Somos Global", "somosglobal"), ("Singlo", "singlo")]


def _pessoas_somos(funcionarios, hierarquia):
    """id do person -> status, e-mail, área, área pai e nome completo."""
    f = funcionarios.copy()
    f['_id'] = f['id'].map(_id)
    pai = {}
    if not hierarquia.empty and {'name', 'name_parent'}.issubset(hierarquia.columns):
        pai = dict(zip(hierarquia['name'].map(_texto), hierarquia['name_parent'].map(_texto)))
    g = lambda c: f[c].map(_texto) if c in f.columns else ''
    out = pd.DataFrame({'_id': f['_id'], 'status': g('status do funcionario'), 'email': g('email'),
                        'area': g('área'), 'nome': g('nome completo')})
    out['pai'] = out['area'].map(lambda a: pai.get(a, ''))
    return out.drop_duplicates('_id').set_index('_id')


def _lados(df, pessoas, col_rem, col_dest):
    """Acrescenta status, e-mail, área e área pai do remetente e do destinatário."""
    for col, lado, art in [(col_rem, 'Remetente', 'remetente'), (col_dest, 'Destinatário', 'destinatário')]:
        ids = df[col].map(_id) if col in df.columns else pd.Series('', index=df.index)
        df[f'Status do {lado}'] = ids.map(pessoas['status']).fillna('')
        df[f'E-mail do {lado}'] = ids.map(pessoas['email']).fillna('')
        df[f'Área do {lado}'] = ids.map(pessoas['area']).fillna('')
        df[f'Área-pai da área do {art}'] = ids.map(pessoas['pai']).fillna('')
    return df


def montar_feedbacks_somos(fb, pessoas):
    if fb.empty:
        return pd.DataFrame(columns=ORDEM_FEEDBACKS)
    g = lambda c: fb[c] if c in fb.columns else pd.Series('', index=fb.index)
    df = pd.DataFrame({
        'Criada': _data_hora(g('created')), 'Remetente': g('sender.name').map(_texto),
        'Destinatário': g('target.name').map(_texto), 'Feedback': g('description'),
        'Categoria': g('category.name').map(_texto), 'Competências': g('local_competences').map(_competencias),
        '_rem': g('sender.id') if 'sender.id' in fb.columns else g('sender'),
        '_dest': g('target.id') if 'target.id' in fb.columns else g('target'),
    })
    teste = df['Feedback'].astype(str).str.strip().str.lower().isin(['teste', 'teste.'])
    df = df[~teste].copy()
    df['Feedback'] = df['Feedback'].map(_sem_html)
    df = _lados(df, pessoas, '_rem', '_dest')
    return df[ORDEM_FEEDBACKS].reset_index(drop=True)


def montar_anotacoes_somos(anot, pessoas, categorias):
    if anot.empty:
        return pd.DataFrame(columns=ORDEM_ANOTACOES)
    g = lambda c: anot[c] if c in anot.columns else pd.Series('', index=anot.index)
    nome_cat = {}
    if not categorias.empty and {'id', 'name'}.issubset(categorias.columns):
        nome_cat = dict(zip(categorias['id'].map(_id), categorias['name'].map(_texto)))
    df = pd.DataFrame({
        'Criada': _data_hora(g('created')), 'Remetente': g('user.person.name').map(_texto),
        'Anotação': g('text').map(_sem_html), 'Categoria': g('categories').map(lambda v: nome_cat.get(_id(v), '')),
        '_rem': g('user.person.id'), '_dest': g('person'),
    })
    df['Destinatário'] = df['_dest'].map(_id).map(pessoas['nome']).fillna('')
    df = _lados(df, pessoas, '_rem', '_dest')
    return df[ORDEM_ANOTACOES].reset_index(drop=True)


def buscar_somos(tenant, token):
    from mindsight_api_requests.main import get_dataframe_from_api
    funcionarios = chamar_api("o relatório de funcionários do People Hub", get_hub_relatorio_funcionarios_api, tenant, token)
    anot = chamar_api("as anotações do People Hub", get_hub_annotations_api, tenant, token)
    fb = chamar_api("os feedbacks do People Hub", get_hub_feedbacks_api, tenant, token)
    cats = chamar_api("as categorias de anotação do People Hub", get_dataframe_from_api, 'hub', tenant,
                      'annotation_categories', token)
    hier = chamar_api("a hierarquia de áreas do People Hub", get_hub_area_hierarchy_api, tenant, token)
    pessoas = _pessoas_somos(funcionarios, hier)
    return {'Feedbacks': montar_feedbacks_somos(fb, pessoas),
            'Anotações': montar_anotacoes_somos(anot, pessoas, cats if isinstance(cats, pd.DataFrame) else pd.DataFrame())}


def filtrar_somos(abas, area_pai, mes):
    """Linhas em que a área pai do remetente ou do destinatário é a escolhida, no mês (AAAA-MM)."""
    out = {}
    for nome, df in abas.items():
        m = pd.Series(True, index=df.index)
        if area_pai:
            m &= (df['Área-pai da área do destinatário'] == area_pai) | (df['Área-pai da área do remetente'] == area_pai)
        if mes:
            m &= df['Criada'].astype(str).str.startswith(mes)
        out[nome] = df[m].reset_index(drop=True)
    return out


def render_somos():
    st.caption("Feedbacks e anotações com remetente, destinatário, status, e-mail, área e área pai. Gera um Excel "
               "por tenant (abas Feedbacks e Anotações). Feedbacks com o texto \"Teste\" ficam de fora.")
    entradas = []
    for rotulo, padrao in TENANTS_SOMOS:
        c0, c1, c2 = st.columns([1, 2, 2])
        usar = c0.checkbox(rotulo, value=True, key=f"usar_rec_somos_{padrao}")
        tenant = c1.text_input(f"Tenant ({rotulo})", value=padrao, key=f"tenant_rec_somos_{padrao}", disabled=not usar)
        token = c2.text_input(f"Token do Full ({rotulo})", key=f"token_rec_somos_{padrao}", disabled=not usar)
        if usar:
            entradas.append((rotulo, tenant.strip(), token.strip()))

    if st.button("Gerar relatório", key="btn_rec_somos", type="primary"):
        if not entradas:
            st.error("Marque pelo menos um tenant.")
        elif any(not t or not k for _, t, k in entradas):
            st.error("Preencha o tenant e o token do Full de cada tenant marcado.")
        else:
            bar = st.progress(0, text="Iniciando...")
            try:
                res = {}
                for i, (rotulo, t, k) in enumerate(entradas):
                    bar.progress(10 + int(80 * i / len(entradas)), text=f"Obtendo os dados de {rotulo}...")
                    res[rotulo] = buscar_somos(t, k)
                st.session_state.rec_somos = res
                bar.empty()
            except ErroAPI as e:
                bar.empty()
                st.error(f"❌ Falha na comunicação com a API. {e}")
            except Exception as e:
                bar.empty()
                st.error(f"Ocorreu um erro: {e}")
    res = st.session_state.get('rec_somos')
    if not res:
        return

    hoje = date.today().strftime('%Y-%m-%d')
    st.markdown("#### Relatório completo")
    for rotulo, abas in res.items():
        st.markdown(f"**{rotulo}:** {len(abas['Feedbacks'])} feedbacks e {len(abas['Anotações'])} anotações")
        with st.expander(f"👁️ Ver dados de {rotulo}"):
            for nome, df in abas.items():
                st.markdown(f"*{nome}*")
                st.dataframe(df, hide_index=True, width='stretch')
        st.download_button(f"📥 Baixar relatório {rotulo} (Excel)", data=_excel(abas),
                           file_name=f"{hoje}_Relatório - {rotulo}.xlsx", mime=MIME_EXCEL,
                           key=f"down_rec_somos_{rotulo}", on_click="ignore")

    st.markdown("#### Filtro específico (opcional)")
    pais = sorted({p for abas in res.values() for df in abas.values()
                   for col in ['Área-pai da área do remetente', 'Área-pai da área do destinatário']
                   for p in df[col].unique() if p})
    c1, c2 = st.columns(2)
    area_pai = c1.selectbox("Área pai (do remetente ou do destinatário)", [''] + pais, key="area_rec_somos",
                            format_func=lambda v: v or "(todas)")
    mes = c2.text_input("Mês (AAAA-MM)", key="mes_rec_somos", placeholder="Ex: 2026-10").strip()
    if mes and not re.fullmatch(r'\d{4}-\d{2}', mes):
        st.warning("Use o formato AAAA-MM (ex.: 2026-10).")
        return
    if not area_pai and not mes:
        st.caption("Escolha uma área pai e/ou um mês para gerar a versão filtrada.")
        return
    sufixo = " - ".join(x for x in [area_pai.title() if area_pai else '', mes] if x)
    for rotulo, abas in res.items():
        filtrado = filtrar_somos(abas, area_pai, mes)
        st.markdown(f"**{rotulo}:** {len(filtrado['Feedbacks'])} feedbacks e {len(filtrado['Anotações'])} anotações "
                    "no filtro")
        st.download_button(f"📥 Baixar {rotulo} filtrado (Excel)", data=_excel(filtrado),
                           file_name=f"{hoje}_Relatório - {rotulo} - {sufixo}.xlsx", mime=MIME_EXCEL,
                           key=f"down_rec_somos_filtro_{rotulo}", on_click="ignore")


# =============================================================================
# TELA
# =============================================================================
def render_relatorios_recorrentes():
    st.info("📅 Relatórios prontos que enviamos com recorrência para clientes específicos. Escolha o relatório, "
            "preencha o que ele pede e baixe o Excel.")
    rel = st.radio("Relatório", RELATORIOS, key="rel_recorrente_t10")
    st.markdown(f"### {rel}")
    {REL_BIOLAB: render_biolab, REL_JD: render_jd, REL_SOMOS: render_somos}[rel]()
