"""
Relatório Livre (People Hub + Performance) - modo da aba 10 (Construção de Relatórios).

Monta um relatório juntando várias fontes de dados ligadas à pessoa. Nada é gravado em
nenhum módulo.

Como funciona:
  1. Você escolhe as fontes (catálogo FONTES). A tela só pede o token dos módulos usados.
  2. A ferramenta busca os dados e liga cada linha à pessoa do People Hub (id do person;
     no Performance, pelo e-mail ou username do participante).
  3. Para cada fonte você escolhe o filtro de status (ativos/desligados) e as colunas.
  4. Saída em Excel: uma aba por fonte, ou tudo em uma aba só (uma linha por item, com a
     coluna "Fonte" dizendo de onde veio).

Para criar uma fonte nova do People Hub ligada pelo person: acrescente uma entrada em FONTES
e em FONTES_SIMPLES (função da API + nomes das colunas).
"""

import html
import json
import re

import pandas as pd
import streamlit as st

from functions import *

MIME_EXCEL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
VAZIOS = {'nan', 'none', '', 'nat', 'null'}
COLS_PESSOA = ['Nome', 'E-mail', 'CPF', 'Status']
STATUS_OPCOES = ["Todos", "Só ativos", "Só desligados"]
FMT_ABAS, FMT_UNICA = "Uma aba por fonte", "Tudo em uma aba só"

# Catálogo: chave -> (nome na tela, módulo)
FONTES = {
    'base': ("Base de funcionários (ativos e desligados)", 'hub'),
    'historico': ("Histórico cadastral (empresa, filial, contrato, admissão, desligamento, cargo, área, gestor e salário)", 'hub'),
    'anotacoes': ("Anotações dos perfis", 'hub'),
    'feedbacks': ("Feedbacks recebidos", 'hub'),
    'ausencias': ("Ausências", 'hub'),
    'ferias': ("Férias (períodos e saldo)", 'hub'),
    'formacao': ("Formação acadêmica", 'hub'),
    'treinamentos': ("Treinamentos", 'hub'),
    'perf_notas': ("Notas de avaliação por rodada (Performance)", 'performance'),
    'perf_respostas': ("Respostas de múltipla escolha por rodada (Performance)", 'performance'),
}
ABA_EXCEL = {
    'base': "Base de funcionários", 'historico': "Histórico cadastral", 'anotacoes': "Anotações",
    'feedbacks': "Feedbacks", 'ausencias': "Ausências", 'ferias': "Férias", 'formacao': "Formação",
    'treinamentos': "Treinamentos", 'perf_notas': "Notas Performance", 'perf_respostas': "Respostas Performance",
}

# Fontes do People Hub que são só "uma linha por item do person": função e colunas (api -> nome)
FONTES_SIMPLES = {
    'ausencias': ("as ausências do People Hub", 'get_hub_absences_api', {
        'type': 'Tipo', 'start_date': 'Início', 'end_date': 'Fim', 'days': 'Dias', 'number_of_days': 'Quantidade de dias',
        'is_approved': 'Aprovada', 'observations': 'Observações'}),
    'ferias': ("as férias do People Hub", 'get_hub_vacation_information_api', {
        'vesting_period_start_date': 'Início do período aquisitivo', 'vesting_period_end_date': 'Fim do período aquisitivo',
        'concessive_period_start_date': 'Início do período concessivo',
        'concessive_period_end_date': 'Fim do período concessivo', 'due_date': 'Vencimento', 'limit_date': 'Data limite',
        'balance': 'Saldo'}),
    'formacao': ("a formação acadêmica do People Hub", 'get_hub_educations_api', {
        'education_institution': 'Instituição', 'education_degree': 'Grau', 'education_field': 'Curso/Área',
        'start_date': 'Início', 'end_date': 'Fim', 'has_been_completed': 'Concluído'}),
    'treinamentos': ("os treinamentos do People Hub", 'get_hub_trainings_api', {
        'date': 'Data', 'course_pt_br': 'Curso', 'course': 'Curso (código)', 'status': 'Status do treinamento',
        'performance_pt_br': 'Desempenho', 'mandatory': 'Obrigatório'}),
}

# Colunas do relatório de funcionários do Hub (people/export_info) -> nome no relatório
NOMES_EXPORT = {
    'status do funcionario': 'Status no People Hub', 'gênero': 'Gênero', 'data_de_aniversário': 'Data de nascimento',
    'tipo_de_trabalho': 'Tipo de trabalho', 'gestor': 'Gestor', 'email_gestor': 'E-mail do gestor',
    'contrato': 'Tipo de contrato', 'cidade_de_trabalho': 'Cidade de trabalho', 'data_de_inicio': 'Data de admissão',
    'data_de_saída': 'Data de desligamento', 'data_do_ultimo_registro': 'Data do último registro', 'área': 'Área',
    'posição': 'Cargo', 'empresa': 'Empresa', 'tempo_total_de_empresas_em_dias': 'Tempo de empresa (dias)',
    'centro_de_custos': 'Centro de custos', 'código_centro_de_custos': 'Código do centro de custos',
}
TIPOS_ENTRADA_SAIDA = {
    'admission': 'Admissão', 'rehire': 'Recontratação', 'transfer': 'Transferência', 'resignation': 'Pedido de demissão',
    'dismissal': 'Demissão', 'termination': 'Desligamento', 'retirement': 'Aposentadoria', 'death': 'Falecimento',
}
IGNORAR_EXPORT = {'id', 'nome', 'sobrenome', 'email', 'cpf', 'nome completo', 'id_gestor'}


# =============================================================================
# FUNÇÕES DE APOIO
# =============================================================================
def _codigo(valor):
    """Texto de um código/id vindo da API (ex.: 40.0 -> '40'; vazio -> '')."""
    if isinstance(valor, (list, dict)):
        return ''
    if valor is None or (not isinstance(valor, str) and pd.isna(valor)):
        return ''
    texto = str(valor).strip()
    if texto.endswith('.0') and texto[:-2].isdigit():
        texto = texto[:-2]
    return '' if texto.lower() in VAZIOS else texto


def _id(valor):
    """Id de um registro: aceita número ou URL da API (.../people/123/ -> '123')."""
    texto = _codigo(valor)
    m = re.search(r'/(\d+)/?$', texto)
    return m.group(1) if m else texto


def _cpf(valor):
    digitos = re.sub(r'\D', '', _codigo(valor))
    return digitos.zfill(11) if digitos and len(digitos) <= 11 else ''


def _email(valor):
    texto = _codigo(valor).lower()
    return texto if '@' in texto else ''


def _data_br(valor):
    """Data em DD/MM/AAAA ('' se vazia ou inválida)."""
    texto = _codigo(valor)
    if not texto:
        return ''
    d = pd.to_datetime(texto[:10], errors='coerce')
    return '' if pd.isna(d) else d.strftime('%d/%m/%Y')


def _sem_html(valor):
    """Tira as tags HTML do texto (ex.: <b>RG:</b> 123<br />) e mantém as quebras de linha."""
    texto = _codigo(valor) if not isinstance(valor, str) else valor
    if not texto:
        return ''
    texto = re.sub(r'(?i)<\s*br\s*/?\s*>|</\s*(p|div|li)\s*>', '\n', texto)
    texto = re.sub(r'(?i)<\s*li[^>]*>', '• ', texto)
    texto = html.unescape(re.sub(r'<[^>]+>', '', texto))
    linhas = [" ".join(l.split()) for l in texto.replace('\r', '').split('\n')]
    return "\n".join(l for l in linhas if l).strip()


def _legivel(valor):
    """Listas e dicionários viram texto legível; o resto fica como está."""
    if isinstance(valor, list):
        partes = []
        for item in valor:
            if isinstance(item, dict):
                item = item.get('name') or item.get('name_pt_br') or item.get('title') or json.dumps(item, ensure_ascii=False)
            partes.append(str(item))
        return ", ".join(partes)
    if isinstance(valor, dict):
        return valor.get('name') or json.dumps(valor, ensure_ascii=False)
    return valor


def _col(df, opcoes):
    return next((c for c in opcoes if c in df.columns), None)


def _funcao(nome):
    f = globals().get(nome)
    if not callable(f):
        raise ErroAPI(f"Não encontrei a função {nome} no pacote mindsight_api_requests.")
    return f


def _api(descricao, nome_funcao, *args):
    df = chamar_api(descricao, _funcao(nome_funcao), *args)
    return df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame()


def buscar_vinculos(tenant, token):
    """
    Vínculos com a empresa no People Hub (endpoint companies com ?expand=~all): um registro por
    período, com empresa, filial, tipo de contrato, tipo de entrada e de desligamento.
    """
    from mindsight_api_requests.main import get_dataframe_from_api
    df = chamar_api("os vínculos (empresa, filial e contrato) do People Hub", get_dataframe_from_api,
                    'hub', tenant, 'companies/?expand=~all', token, end_url_with_slash=False)
    return preparar_vinculos(df if isinstance(df, pd.DataFrame) else pd.DataFrame())


def preparar_vinculos(df):
    """Padroniza os vínculos: _pid, Empresa, Filial, Contrato, Entrada, Saída, start, end."""
    cols = ['_pid', 'Empresa', 'Filial', 'Contrato', 'Entrada', 'Saída', 'start', 'end']
    if df.empty or 'person' not in df.columns:
        return pd.DataFrame(columns=cols)

    def pega(opcoes):
        for c in opcoes:
            if c in df.columns:
                return df[c].map(lambda v: _codigo(_legivel(v)))
        return pd.Series('', index=df.index)

    out = pd.DataFrame({
        '_pid': df['person'].map(_id),
        'Empresa': pega(['corporation.name', 'name', 'corporation']),
        'Filial': pega(['branch_corporation.name', 'unit_name', 'branch_corporation']),
        'Contrato': pega(['contract.description_pt_br', 'contract.description', 'contract']),
        'Entrada': pega(['entrance_type']).map(lambda v: TIPOS_ENTRADA_SAIDA.get(v, v)),
        'Saída': pega(['termination_type']).map(lambda v: TIPOS_ENTRADA_SAIDA.get(v, v)),
        'start': pega(['start_date']), 'end': pega(['end_date']),
    })
    # Filial vazia que veio como URL/id da API não ajuda: mantém só texto
    out['Filial'] = out['Filial'].map(lambda v: '' if v.startswith('http') else v)
    return out[out['_pid'] != ''].reset_index(drop=True)


def vinculo_atual(vinc):
    """Por pessoa, o vínculo aberto mais recente (ou o mais recente, para desligados)."""
    if vinc.empty:
        return vinc
    v = vinc.copy()
    v['_aberto'] = v['end'] == ''
    v['_ini'] = pd.to_datetime(v['start'], errors='coerce')
    return v.sort_values(['_pid', '_aberto', '_ini']).groupby('_pid').tail(1).drop(columns=['_aberto', '_ini'])


def _formatar_datas(df, colunas):
    for c in colunas:
        if c in df.columns:
            df[c] = df[c].map(_data_br)
    return df


# =============================================================================
# PESSOAS (base de ligação de todas as fontes)
# =============================================================================
def montar_pessoas(todos, ativos, ignorar_mindsight=True):
    """Pessoas do People Hub (ativas e desligadas) com _pid, Nome, E-mail, CPF e Status."""
    if todos.empty or 'id' not in todos.columns:
        raise ErroAPI("A API de funcionários do People Hub voltou vazia. Confira o tenant e o token do Full.")
    p = pd.DataFrame({
        '_pid': todos['id'].map(_id),
        'Nome': todos['name'].map(_codigo) if 'name' in todos.columns else '',
        'E-mail': todos['email'].map(_codigo) if 'email' in todos.columns else '',
        'CPF': todos['cpf'].map(_cpf) if 'cpf' in todos.columns else '',
        '_user': todos['user'].map(_id) if 'user' in todos.columns else '',
    })
    ids_ativos = set(ativos['id'].map(_id)) if not ativos.empty and 'id' in ativos.columns else set()
    p['Status'] = p['_pid'].map(lambda x: 'Ativo' if x in ids_ativos else 'Desligado')
    p = p[p['_pid'] != ''].drop_duplicates('_pid')
    if ignorar_mindsight:
        p = p[~p['E-mail'].str.lower().str.contains('@mindsight', na=False)]
    return p.reset_index(drop=True)


def _com_pessoa(df, pessoas, col_pid='_pid'):
    """Junta Nome, E-mail, CPF e Status da pessoa na frente das colunas da fonte (só pessoas conhecidas)."""
    base = pessoas[['_pid'] + COLS_PESSOA]
    out = df.rename(columns={col_pid: '_pid'}).merge(base, on='_pid', how='inner')
    resto = [c for c in out.columns if c not in COLS_PESSOA and c != '_pid']
    return out[['_pid'] + COLS_PESSOA + resto].reset_index(drop=True)


# =============================================================================
# FONTES DO PEOPLE HUB
# =============================================================================
def montar_base(pessoas, exportacao):
    """Base completa: pessoas + campos do relatório de funcionários do Hub (contrato, admissão, etc.)."""
    base = pessoas[['_pid'] + COLS_PESSOA].copy()
    if exportacao.empty:
        return base
    exp = exportacao.copy()
    extras = [c for c in exp.columns if c not in IGNORAR_EXPORT]
    exp['_pid'] = exp['id'].map(_id) if 'id' in exp.columns else ''
    exp['_email'] = exp['email'].map(_email) if 'email' in exp.columns else ''
    # Liga pelo id do person; quem não ligar pelo id tenta pelo e-mail
    por_id = exp[exp['_pid'].isin(base['_pid'])].drop_duplicates('_pid')
    out = base.merge(por_id[['_pid'] + extras], on='_pid', how='left')
    sem = out[extras[0]].isna() if extras else pd.Series(False, index=out.index)
    if sem.any() and exp['_email'].ne('').any():
        por_email = exp[exp['_email'] != ''].drop_duplicates('_email').set_index('_email')
        emails = out.loc[sem, 'E-mail'].str.lower()
        for c in extras:
            out.loc[sem, c] = emails.map(por_email[c]).values
    out = out.rename(columns=NOMES_EXPORT)
    _formatar_datas(out, ['Data de nascimento', 'Data de admissão', 'Data de desligamento', 'Data do último registro'])
    for c in out.columns:
        out[c] = out[c].map(_legivel)
    return out


def montar_historico(pessoas, cargos, areas, gestores, salarios, base, vinculos=None):
    """Uma linha por período: Tipo, Valor, Detalhe, Início, Fim."""
    linhas = []
    nome_por_pid = dict(zip(pessoas['_pid'], pessoas['Nome']))

    def add(df, tipo, col_valor, detalhe=None, col_ini='start_date', col_fim='end_date', valor_map=None):
        if df is None or df.empty or 'person' not in df.columns or col_valor not in df.columns:
            return
        for _, r in df.iterrows():
            valor = _codigo(r[col_valor])
            if valor_map:
                valor = valor_map(valor)
            linhas.append({'_pid': _id(r['person']), 'Tipo': tipo, 'Valor': valor,
                           'Detalhe': detalhe(r) if detalhe else '',
                           'Início': _data_br(r.get(col_ini)), 'Fim': _data_br(r.get(col_fim)) if col_fim else ''})

    add(cargos, 'Cargo', 'name', lambda r: _codigo(r.get('level_pt_br')) or _codigo(r.get('level')))
    add(areas, 'Área', 'name', lambda r: " | ".join(x for x in [
        f"Código {_codigo(r.get('code'))}" if _codigo(r.get('code')) else '',
        'Principal' if str(r.get('is_primary')).strip().lower() in ('true', '1', '1.0') else ''] if x))
    if gestores is not None and not gestores.empty:
        gestores = gestores.copy()
        col = _col(gestores, ['manager.id', 'manager'])
        if col:
            gestores['_gestor'] = gestores[col].map(_id)
            add(gestores, 'Gestor', '_gestor', valor_map=lambda g: nome_por_pid.get(g, g))
    add(salarios, 'Salário', 'salary', lambda r: " | ".join(x for x in [
        _codigo(r.get('raise_type')), _codigo(r.get('salary_currency'))] if x), col_ini='date', col_fim=None)

    # Vínculos (endpoint companies): cada período traz empresa, filial, contrato, entrada e saída
    if vinculos is not None and not vinculos.empty:
        for _, r in vinculos.iterrows():
            ini, fim = _data_br(r['start']), _data_br(r['end'])
            linhas.append({'_pid': r['_pid'], 'Tipo': 'Empresa', 'Valor': r['Empresa'],
                           'Detalhe': f"Filial {r['Filial']}" if r['Filial'] else '', 'Início': ini, 'Fim': fim})
            if r['Contrato']:
                linhas.append({'_pid': r['_pid'], 'Tipo': 'Tipo de contrato', 'Valor': r['Contrato'],
                               'Detalhe': '', 'Início': ini, 'Fim': fim})
            if ini:
                linhas.append({'_pid': r['_pid'], 'Tipo': 'Entrada' if r['Entrada'] == 'Transferência' else 'Admissão',
                               'Valor': ini, 'Detalhe': r['Entrada'],
                               'Início': ini, 'Fim': ''})
            if fim:
                linhas.append({'_pid': r['_pid'], 'Tipo': 'Saída' if r['Saída'] == 'Transferência' else 'Desligamento',
                               'Valor': fim, 'Detalhe': r['Saída'],
                               'Início': fim, 'Fim': ''})
        base = base[~base['_pid'].isin(set(vinculos['_pid']))]  # quem tem vínculo já entrou acima

    # Quem não tem vínculo: usa o valor atual do relatório de funcionários (contrato, admissão e desligamento)
    for _, r in base.iterrows():
        adm, desl = _codigo(r.get('Data de admissão')), _codigo(r.get('Data de desligamento'))
        contrato = _codigo(r.get('Tipo de contrato'))
        if contrato:
            linhas.append({'_pid': r['_pid'], 'Tipo': 'Tipo de contrato', 'Valor': contrato,
                           'Detalhe': 'Valor atual no People Hub', 'Início': adm, 'Fim': desl})
        if adm:
            linhas.append({'_pid': r['_pid'], 'Tipo': 'Admissão', 'Valor': adm, 'Detalhe': '', 'Início': adm, 'Fim': ''})
        if desl:
            linhas.append({'_pid': r['_pid'], 'Tipo': 'Desligamento', 'Valor': desl, 'Detalhe': '', 'Início': desl, 'Fim': ''})

    hist = pd.DataFrame(linhas, columns=['_pid', 'Tipo', 'Valor', 'Detalhe', 'Início', 'Fim'])
    if hist.empty:
        return _com_pessoa(hist, pessoas)
    ordem = {t: i for i, t in enumerate(['Admissão', 'Entrada', 'Empresa', 'Tipo de contrato', 'Cargo', 'Área', 'Gestor', 'Salário',
                                             'Saída', 'Desligamento'])}
    hist['_o'] = hist['Tipo'].map(ordem)
    hist['_d'] = pd.to_datetime(hist['Início'], format='%d/%m/%Y', errors='coerce')
    hist = hist.sort_values(['_pid', '_o', '_d']).drop(columns=['_o', '_d'])
    return _com_pessoa(hist, pessoas)


def montar_anotacoes(pessoas, anot):
    if anot.empty or 'person' not in anot.columns:
        return _com_pessoa(pd.DataFrame(columns=['_pid', 'Data', 'Autor', 'Anotação']), pessoas)
    nome_por_user = dict(zip(pessoas['_user'], pessoas['Nome']))
    col_autor_nome = _col(anot, ['user.person.name', 'user.name', 'user.full_name', 'author.name'])
    col_autor_id = _col(anot, ['user.id'])

    def autor(r):
        if col_autor_nome and _codigo(r[col_autor_nome]):
            return _codigo(r[col_autor_nome])
        uid = _id(r[col_autor_id]) if col_autor_id else _id(r.get('user'))
        return nome_por_user.get(uid, _codigo(r.get('user')) if not isinstance(r.get('user'), dict) else uid)

    out = pd.DataFrame({
        '_pid': anot['person'].map(_id),
        'Data': anot[_col(anot, ['date', 'created'])].map(_data_br) if _col(anot, ['date', 'created']) else '',
        'Autor': anot.apply(autor, axis=1),
        'Anotação': anot['text'].map(_sem_html) if 'text' in anot.columns else '',
    })
    out['_d'] = pd.to_datetime(out['Data'], format='%d/%m/%Y', errors='coerce')
    out = out.sort_values(['_pid', '_d']).drop(columns='_d')
    return _com_pessoa(out, pessoas)


def montar_feedbacks(pessoas, fb):
    cols = ['_pid', 'Data', 'Assunto', 'Feedback', 'Categoria', 'Enviado por', 'E-mail de quem enviou', 'Lido em', 'Competências']
    if fb.empty:
        return _com_pessoa(pd.DataFrame(columns=cols), pessoas)
    g = lambda c: fb[c] if c in fb.columns else pd.Series('', index=fb.index)
    out = pd.DataFrame({
        '_pid': g('target.id').map(_id) if 'target.id' in fb.columns else g('target').map(_id),
        'Data': g('created').map(_data_br), 'Assunto': g('subject').map(lambda v: _sem_html(_legivel(v))),
        'Feedback': g('description').map(lambda v: _sem_html(_legivel(v))),
        'Categoria': (g('category.name') if 'category.name' in fb.columns else g('category')).map(_legivel), 'Enviado por': g('sender.name').map(_codigo),
        'E-mail de quem enviou': g('sender.email').map(_codigo), 'Lido em': g('read_date').map(_data_br),
        'Competências': g('local_competences').map(_legivel),
    })
    return _com_pessoa(out, pessoas)


def montar_simples(pessoas, df, colunas):
    if df.empty or 'person' not in df.columns:
        return _com_pessoa(pd.DataFrame(columns=['_pid'] + list(colunas.values())), pessoas)
    out = pd.DataFrame({'_pid': df['person'].map(_id)})
    for api, nome in colunas.items():
        if api in df.columns:
            serie = df[api]
            out[nome] = serie.map(_data_br) if ('date' in api) else serie.map(_legivel)
            if api == 'observations':
                out[nome] = out[nome].map(_sem_html)
    return _com_pessoa(out, pessoas)


# =============================================================================
# PERFORMANCE
# =============================================================================
def _achatar_notas(valor, prefixo=''):
    """
    Achata as notas por seção (score_by_question_set_instances) em {coluna: nota}.
    Em cada nível usa o nome do item (name/label/title...) como parte do nome da coluna e
    guarda todo valor numérico cujo nome tenha 'score' (ou 'value'/'average').
    """
    if isinstance(valor, str):
        try:
            valor = json.loads(valor)
        except (ValueError, TypeError):
            return {}
    out = {}
    if isinstance(valor, list):
        for i, item in enumerate(valor):
            out.update(_achatar_notas(item, prefixo))
    elif isinstance(valor, dict):
        rotulo = next((_legivel(valor[k]) for k in ('name', 'question_set_name', 'label', 'title', 'evaluation_group_name',
                                                     'appraiser_label', 'key') if k in valor and _codigo(_legivel(valor[k]))), '')
        if not rotulo:
            for k in ('question_set', 'question_set_instance', 'evaluation_group', 'section'):
                if isinstance(valor.get(k), dict):
                    rotulo = _codigo(_legivel(valor[k]))
                    break
        base = f"{prefixo} | {rotulo}" if prefixo and rotulo else (rotulo or prefixo)
        for k, v in valor.items():
            if isinstance(v, (list, dict)):
                out.update(_achatar_notas(v, base))
            elif isinstance(v, (int, float)) and not isinstance(v, bool) and any(
                    t in k.lower() for t in ('score', 'value', 'average', 'grade', 'nota')):
                out[f"{base} - {k}" if base else k] = v
    return out


def _ligar_participante(df, pessoas, cols_email, cols_user):
    """_pid da pessoa do Hub pelo e-mail do participante; se não achar, pelo username (e-mail ou CPF)."""
    por_email = {e.lower(): p for p, e in zip(pessoas['_pid'], pessoas['E-mail']) if e}
    por_cpf = {c: p for p, c in zip(pessoas['_pid'], pessoas['CPF']) if c}

    def achar(r):
        for c in cols_email + cols_user:
            if c in r and _codigo(r[c]):
                v = _codigo(r[c]).lower()
                if v in por_email:
                    return por_email[v]
                if re.fullmatch(r'[\d.\- ]+', v) and _cpf(v) in por_cpf:
                    return por_cpf[_cpf(v)]
        return ''
    return df.apply(achar, axis=1) if not df.empty else pd.Series(dtype=str)


def _com_participante(out, pessoas, nome_part, email_part):
    """Como _com_pessoa, mas mantém quem não foi achado no Hub (com o nome/e-mail do Performance)."""
    base = pessoas[['_pid'] + COLS_PESSOA]
    out = out.merge(base, on='_pid', how='left')
    out['Nome'] = out['Nome'].fillna(nome_part)
    out['E-mail'] = out['E-mail'].fillna(email_part)
    out['Status'] = out['Status'].fillna('Não encontrado no People Hub')
    out['CPF'] = out['CPF'].fillna('')
    resto = [c for c in out.columns if c not in COLS_PESSOA and c != '_pid']
    return out[['_pid'] + COLS_PESSOA + resto].reset_index(drop=True)


def montar_notas_perf(pessoas, por_rodada):
    """por_rodada: lista de (nome da rodada, DataFrame do result_scores)."""
    partes = []
    for rodada, df in por_rodada:
        if df.empty:
            continue
        g = lambda c: df[c] if c in df.columns else pd.Series('', index=df.index)
        out = pd.DataFrame({
            'Rodada': [rodada] * len(df),
            'Nota final': g('final_score').values, 'Nota final (rótulo)': g('final_score_label').map(_codigo).values,
            'Nota calibrada': g('calibrated_final_score').values,
            'Nota calibrada (rótulo)': g('calibrated_final_score_label').map(_codigo).values,
            'Status da calibração': g('participant_calibration_status').map(_codigo).values,
            'Justificativa da calibração': g('calibration_justification').map(_sem_html).values,
            'Gestor no Performance': g('manager.name').map(_codigo).values,
        })
        secoes = df['score_by_question_set_instances'].map(_achatar_notas) if 'score_by_question_set_instances' in df.columns \
            else pd.Series([{}] * len(df))
        secoes = pd.DataFrame(list(secoes.values)).add_prefix('Seção: ')
        out = pd.concat([out.reset_index(drop=True), secoes.reset_index(drop=True)], axis=1)
        out['_pid'] = _ligar_participante(df, pessoas, ['participant.email'], ['participant.username', 'participant.key']).values
        out['_nome'] = g('participant.name').map(_codigo).values
        out['_email'] = g('participant.email').map(_codigo).values
        partes.append(out)
    if not partes:
        return pd.DataFrame(columns=['_pid'] + COLS_PESSOA + ['Rodada', 'Nota final'])
    tudo = pd.concat(partes, ignore_index=True)
    nome, email = tudo.pop('_nome'), tudo.pop('_email')
    return _com_participante(tudo, pessoas, nome, email)


def montar_respostas_perf(pessoas, por_rodada):
    partes = []
    for rodada, df in por_rodada:
        if df.empty:
            continue
        g = lambda c: df[c] if c in df.columns else pd.Series('', index=df.index)
        out = pd.DataFrame({
            'Rodada': [rodada] * len(df),
            'Avaliador': g('appraiser_name').map(_codigo).values,
            'Grupo de avaliação': g('evaluation_group').map(_legivel).values,
            'Pergunta': g('question').map(_legivel).values,
            'Resposta': g('answer').map(_legivel).values,
            'Valor da resposta': g('answer_value').values,
            'Comentário': g('comment').map(lambda v: _sem_html(_legivel(v))).values,
        })
        out['_pid'] = _ligar_participante(df, pessoas, [], ['evaluated_key']).values
        out['_nome'] = g('evaluated_name').map(_codigo).values
        partes.append(out)
    if not partes:
        return pd.DataFrame(columns=['_pid'] + COLS_PESSOA + ['Rodada', 'Pergunta', 'Resposta'])
    tudo = pd.concat(partes, ignore_index=True)
    nome = tudo.pop('_nome')
    return _com_participante(tudo, pessoas, nome, '')


# =============================================================================
# BUSCA
# =============================================================================
def buscar(tenant, token_hub, token_perf, fontes, rodadas, ignorar_mindsight, bar):
    """Busca e monta cada fonte escolhida. rodadas: lista de (id, nome) do Performance."""
    passos = 4 + len(fontes) + (len(rodadas) if any(f.startswith('perf') for f in fontes) else 0)
    feito = [0]

    def avancar(texto):
        feito[0] += 1
        bar.progress(min(95, 5 + int(90 * feito[0] / max(passos, 1))), text=texto)

    avancar("Obtendo os funcionários do People Hub...")
    todos = _api("os funcionários do People Hub", 'get_hub_employees_api', tenant, token_hub)
    ativos = _api("os funcionários ativos do People Hub", 'get_hub_active_employees_api', tenant, token_hub)
    pessoas = montar_pessoas(todos, ativos, ignorar_mindsight)

    res = {}
    base, vinculos = None, None
    if 'base' in fontes or 'historico' in fontes:
        avancar("Obtendo o relatório de funcionários do People Hub...")
        exp = _api("o relatório de funcionários do People Hub", 'get_hub_relatorio_funcionarios_api', tenant, token_hub)
        base = montar_base(pessoas, exp)
        avancar("Obtendo os vínculos (empresa, filial e contrato) do People Hub...")
        vinculos = buscar_vinculos(tenant, token_hub)
        if not vinculos.empty:
            # Base: empresa, filial e contrato do vínculo atual
            atual = vinculo_atual(vinculos).set_index('_pid')
            for col, origem in [('Empresa', 'Empresa'), ('Filial', 'Filial'), ('Tipo de contrato', 'Contrato')]:
                valores = base['_pid'].map(atual[origem]).fillna('')
                base[col] = valores.where(valores != '', base[col] if col in base.columns else '')
            frente = ['_pid'] + COLS_PESSOA
            base = base[frente + [c for c in base.columns if c not in frente]]
        if 'base' in fontes:
            res['base'] = base
    if 'historico' in fontes:
        avancar("Obtendo o histórico de cargos, áreas, gestores e salários do People Hub...")
        res['historico'] = montar_historico(
            pessoas,
            _api("os cargos do People Hub", 'get_hub_positions_api', tenant, token_hub),
            _api("as áreas do People Hub", 'get_hub_areas_api', tenant, token_hub),
            _api("os gestores do People Hub", 'get_hub_managers_api', tenant, token_hub),
            _api("os salários do People Hub", 'get_hub_salaries_api', tenant, token_hub),
            base, vinculos)
    if 'anotacoes' in fontes:
        avancar("Obtendo as anotações do People Hub...")
        res['anotacoes'] = montar_anotacoes(pessoas, _api("as anotações do People Hub", 'get_hub_annotations_api', tenant, token_hub))
    if 'feedbacks' in fontes:
        avancar("Obtendo os feedbacks do People Hub...")
        res['feedbacks'] = montar_feedbacks(pessoas, _api("os feedbacks do People Hub", 'get_hub_feedbacks_api', tenant, token_hub))
    for chave, (desc, funcao, colunas) in FONTES_SIMPLES.items():
        if chave in fontes:
            avancar(f"Obtendo {desc}...")
            res[chave] = montar_simples(pessoas, _api(desc, funcao, tenant, token_hub), colunas)

    bruto = {}
    for chave, funcao, desc, montar in [
            ('perf_notas', 'get_performance_result_scores_api', "as notas da rodada", montar_notas_perf),
            ('perf_respostas', 'get_performance_choice_answers_api', "as respostas da rodada", montar_respostas_perf)]:
        if chave not in fontes:
            continue
        por_rodada = []
        for rid, rnome in rodadas:
            avancar(f"Obtendo {desc} {rnome} do Performance...")
            df = _api(f"{desc} {rnome} do Performance", funcao, tenant, token_perf, rid)
            por_rodada.append((rnome, df))
            if chave == 'perf_notas' and not df.empty and 'score_by_question_set_instances' in df.columns:
                bruto.setdefault(rnome, df['score_by_question_set_instances'].iloc[0])
        res[chave] = montar(pessoas, por_rodada)
    return res, bruto


def filtrar(df, status, colunas):
    if status == "Só ativos":
        df = df[df['Status'] == 'Ativo']
    elif status == "Só desligados":
        df = df[df['Status'] == 'Desligado']
    return df[[c for c in colunas if c in df.columns]].reset_index(drop=True)


def aba_unica(tabelas):
    """Empilha as fontes: uma linha por item, com a coluna Fonte na frente."""
    partes = [df.assign(Fonte=nome)[['Fonte'] + list(df.columns)] for nome, df in tabelas.items() if not df.empty]
    if not partes:
        return pd.DataFrame(columns=['Fonte'])
    tudo = pd.concat(partes, ignore_index=True)
    frente = ['Fonte'] + [c for c in COLS_PESSOA if c in tudo.columns]
    return tudo[frente + [c for c in tudo.columns if c not in frente]].fillna('')


# =============================================================================
# TELA
# =============================================================================
def render_relatorio_livre():
    st.info(
        "💡 Junte dados de vários módulos em um relatório só. Escolha as fontes, informe os tokens "
        "dos módulos usados e clique em **Buscar dados**. Depois, para cada fonte, escolha o filtro "
        "de status e as colunas, e baixe o Excel com **uma aba por fonte** ou **tudo em uma aba só** "
        "(uma linha por item, com a coluna *Fonte*).\n\n"
        "🔗 Tudo é ligado à pessoa do People Hub. No Performance, a ligação é pelo e-mail ou username "
        "do participante; quem não for encontrado aparece com status *Não encontrado no People Hub*."
    )

    st.markdown("### 1️⃣ Fontes")
    fontes = st.multiselect("O que entra no relatório?", list(FONTES), format_func=lambda k: FONTES[k][0],
                            default=['base'], key="fontes_t12")
    usa_perf = any(FONTES[f][1] == 'performance' for f in fontes)

    st.markdown("### 🔑 Credenciais de Acesso")
    c1, c2, c3 = st.columns(3)
    tenant = c1.text_input("Tenant do Cliente", key="tenant_t12", placeholder="Ex: empresa123")
    token_hub = c2.text_input("Token do Full (People Hub)", key="token_full_t12")
    token_perf = c3.text_input("Token do Performance", key="token_perf_t12") if usa_perf else ''
    ignorar_mindsight = st.checkbox("Ignorar usuários da Mindsight (e-mail @mindsight)", value=True, key="mindsight_t12")

    rodadas_sel = []
    if usa_perf:
        st.markdown("#### Rodadas do Performance")
        if st.button("Carregar rodadas", key="btn_rodadas_t12"):
            if not tenant or not token_perf:
                st.error("Preencha o Tenant e o Token do Performance para carregar as rodadas.")
            else:
                try:
                    r = _api("as rodadas do Performance", 'get_performance_evaluation_rounds_api', tenant.strip(), token_perf.strip())
                    r['_id'] = r['id'].map(_id) if 'id' in r.columns else r['api_url'].map(_id)
                    r['_ini'] = pd.to_datetime(r.get('start_date'), errors='coerce')
                    r = r.sort_values('_ini', ascending=False)
                    st.session_state.t12_rodadas = list(zip(r['_id'], r['name'].map(_codigo)))
                except ErroAPI as e:
                    st.error(f"❌ Falha na comunicação com a API. {e}")
        rodadas = st.session_state.get('t12_rodadas', [])
        if rodadas:
            rodadas_sel = st.multiselect("Rodadas", rodadas, format_func=lambda r: r[1], key="rodadas_t12")
        else:
            st.caption("Clique em **Carregar rodadas** para escolher as rodadas.")

    if st.button("Buscar dados", key="btn_t12", type="primary"):
        if not fontes:
            st.error("Escolha pelo menos uma fonte.")
        elif not tenant or not token_hub:
            st.error("Preencha o Tenant e o Token do Full (People Hub).")
        elif usa_perf and (not token_perf or not rodadas_sel):
            st.error("Para as fontes do Performance, preencha o Token do Performance e escolha pelo menos uma rodada.")
        else:
            bar = st.progress(0, text="Iniciando...")
            try:
                res, bruto = buscar(tenant.strip(), token_hub.strip(), token_perf.strip(), fontes, rodadas_sel,
                                    ignorar_mindsight, bar)
                st.session_state.t12_resultado = res
                st.session_state.t12_bruto = bruto
                st.session_state.t12_tenant = tenant.strip()
                st.session_state.t12_processed = True
                bar.empty()
            except ErroAPI as e:
                bar.empty()
                st.session_state.t12_processed = False
                st.error(f"❌ Falha na comunicação com a API. {e}")
            except Exception as e:
                bar.empty()
                st.session_state.t12_processed = False
                st.error(f"Ocorreu um erro: {e}")

    if not st.session_state.get('t12_processed'):
        return
    res, tenant_ok = st.session_state.t12_resultado, st.session_state.t12_tenant

    st.write("---")
    st.markdown("### 2️⃣ Filtros e colunas")
    tabelas = {}
    for chave, df in res.items():
        nome = ABA_EXCEL[chave]
        colunas_todas = [c for c in df.columns if c != '_pid']
        with st.expander(f"{nome} ({len(df)} linhas)", expanded=False):
            c1, c2 = st.columns([1, 3])
            status = c1.radio("Status", STATUS_OPCOES, key=f"status_t12_{chave}",
                              index=2 if chave == 'historico' else 0)
            colunas = c2.multiselect("Colunas", colunas_todas, default=colunas_todas, key=f"cols_t12_{chave}")
            tabela = filtrar(df, status, colunas)
            st.caption(f"{len(tabela)} linhas depois do filtro (mostrando até 200).")
            st.dataframe(tabela.head(200), hide_index=True, width='stretch')
        tabelas[nome] = tabela

    bruto = st.session_state.get('t12_bruto') or {}
    if bruto:
        with st.expander("🔍 Estrutura das notas por seção (como veio da API, 1º participante de cada rodada)"):
            for rnome, valor in bruto.items():
                st.markdown(f"**{rnome}**")
                st.json(valor if isinstance(valor, (list, dict)) else str(valor), expanded=False)

    st.markdown("### 3️⃣ Baixar")
    formato = st.radio("Formato do Excel", [FMT_ABAS, FMT_UNICA], horizontal=True, key="formato_t12")
    planilhas = {"Relatório": aba_unica(tabelas)} if formato == FMT_UNICA else tabelas
    st.download_button("📥 Baixar relatório (Excel)", data=gerar_excel_multi_abas(planilhas),
                       file_name=f"{tenant_ok}_relatorio_livre.xlsx", mime=MIME_EXCEL, key="down_t12",
                       on_click="ignore")
