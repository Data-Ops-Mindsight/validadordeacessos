"""
Aba 9 - Criação de Hierarquia de Áreas (Controle).

Monta uma nova hierarquia de áreas e gera os arquivos de importação.
A ferramenta NÃO grava nada no Controle: você confere e sobe.

Duas bases possíveis:
  A) Dados que já estão no sistema: o usuário escolhe quantos níveis a hierarquia terá e o
     que é cada nível: EMPRESA, FILIAL, ÁREA PAI ou ÁREA (cada opção só em um nível).
     Empresa e filial vêm do registro de funcionário que valia na data do vínculo; a área
     pai vem da relação em aberto mais recente.
  B) Planilha: o usuário sobe um Excel/CSV com uma linha por colaborador, escolhe as colunas
     de identificação (CPF, e-mail, nome) e quais colunas são os níveis, em ordem
     (ex.: Empresa > Unidade > Área > Sub-área), sem limite de níveis.
       - O colaborador é encontrado no Controle primeiro pelo CPF, depois pelo e-mail e por
         fim pelo nome (sem acentos, maiúsculo, sem espaços sobrando). Quando a chave bate
         com mais de um funcionário, tenta a próxima; se nada resolver, a tela mostra os
         cadastros possíveis (nome, código, ativo/inativo, e-mail) para o usuário escolher.
         Se só um deles está ativo, ele já vem escolhido. Sem cadastro: vira aviso.
       - Funcionários do Controle que não estão na planilha ficam intactos.
       - O 1º nível é a raiz: se uma linha vier sem ele e a planilha tiver uma raiz só,
         ela é usada.

Regras comuns:
  - Cada trecho do caminho vira uma área nova. Nível vazio é pulado e nível com o mesmo
    nome do anterior (ex.: sub-área igual à área) é juntado com ele.
  - Nomes sempre em MAIÚSCULAS. Nome curto quando o valor aparece em um só caminho da
    hierarquia; quando aparece em caminhos diferentes, o caminho completo separado por " - ".
  - Código = nome da área. Se passar de 50 caracteres, é abreviado:
      1) os níveis de cima viram 3 letras e o último fica inteiro
         (MOD - TAM - ENG - ENGENHARIA DE ALIMENTOS);
      2) se ainda não couber, o último também é abreviado: 3 letras por palavra, sem
         DE/DA/DO/E... (MOD - TAM - ENG - ENG ALI);
      3) em último caso, é cortado em 50.
    Área que já existe no Controle: se UMA única área bate pelo código ou pelo nome (sem acento,
    maiúsculo), ela é reaproveitada (não é criada de novo) e só a área pai dela é atualizada: pelo id em "todas as áreas"; fechando hoje e abrindo
    outra em "só a atual". Se mais de uma área bate (ex.: três COMERCIAL), é criada uma área
    nova que junta os funcionários delas; código já usado ganha sufixo -2, -3...
  - Atualização dos funcionários (uma opção ou outra):
       - Todas as áreas: os vínculos de área atuais E antigos passam a apontar para a
         nova área (o registro é atualizado pelo id, sem fechar nada);
       - Só a área atual: o vínculo atual é fechado hoje e um novo vínculo é aberto
         hoje na nova área.
    Funcionário sem vínculo de área ganha um vínculo novo a partir de hoje.
  - Arquivos gerados (CSV, para importar no Controle): áreas (instâncias), registros de
    área, áreas pai e áreas dos funcionários, além de uma planilha de conferência e de
    uma árvore em cascata para visualizar a hierarquia.
  Funcionários da Mindsight são ignorados.
"""

import html
import re
import unicodedata
from datetime import date

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from functions import *

MIME_EXCEL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
VAZIOS = {'nan', 'none', '', '-', 'nat', 'null'}

EMPRESA, FILIAL, AREA_PAI, AREA = 'EMPRESA', 'FILIAL', 'ÁREA PAI', 'ÁREA'
DIMENSOES = [EMPRESA, FILIAL, AREA_PAI, AREA]
INICIO_PADRAO = '1900-01-01'
SEPARADOR_NOME = ' - '
LIMITE_CODIGO = 50
PALAVRAS_IGNORADAS = {'DE', 'DA', 'DO', 'DAS', 'DOS', 'E', 'EM', 'NA', 'NO', 'NAS', 'NOS', 'A', 'O', 'AS', 'OS', '&', '/'}

MODO_TODAS = 'todas'
MODO_ATUAL = 'atual'
OPCOES_MODO = {
    MODO_TODAS: "Atualizar **todas** as áreas dos funcionários (atuais e antigas) para a nova hierarquia, "
                "sem fechar o registro atual",
    MODO_ATUAL: "Atualizar **apenas a área atual** do funcionário: fecha o registro atual hoje e abre um novo "
                "na nova área",
}
SEM_COLUNA = '(não tem)'


# =============================================================================
# FUNÇÕES DE APOIO
# =============================================================================
def _codigo(valor):
    """Texto de um código/id vindo da API (ex.: 40.0 -> '40'; vazio -> '')."""
    if valor is None or (not isinstance(valor, str) and pd.isna(valor)):
        return ''
    texto = str(valor).strip()
    if texto.endswith('.0') and texto[:-2].isdigit():
        texto = texto[:-2]
    return '' if texto.lower() in VAZIOS else texto


def _texto(valor):
    """Nome limpo (sem espaços sobrando); '' para vazio."""
    return " ".join(_codigo(valor).split())


def _nivel(valor):
    """Valor de um nível da hierarquia: limpo e em MAIÚSCULAS."""
    return _texto(valor).upper()


def _chave(valor):
    """Nome padronizado para comparação (minúsculo, sem espaços sobrando)."""
    return _texto(valor).lower()


def _sem_acento(texto):
    return ''.join(c for c in unicodedata.normalize('NFKD', texto) if not unicodedata.combining(c))


def _chave_nome(valor):
    """Nome de pessoa para comparação: sem acentos, MAIÚSCULO, só letras/números e espaços únicos."""
    texto = re.sub(r'[^A-Z0-9 ]', ' ', _sem_acento(_texto(valor)).upper())
    return " ".join(texto.split())


def _chave_cpf(valor):
    """CPF só com dígitos e 11 posições ('' se não houver dígitos)."""
    digitos = re.sub(r'\D', '', _codigo(valor))
    return digitos.zfill(11) if digitos else ''


def _chave_email(valor):
    texto = _codigo(valor).lower()
    return texto if '@' in texto else ''


def _data(valor):
    """Data no formato AAAA-MM-DD ('' para vazio)."""
    d = pd.to_datetime(_codigo(valor), errors='coerce')
    return '' if pd.isna(d) else d.strftime('%Y-%m-%d')


def _abreviar_trecho(trecho):
    """3 primeiras letras/números do trecho (ex.: 'MODIRUM GESPI' -> 'MOD')."""
    limpo = re.sub(r'[^0-9A-Za-zÀ-ÿ]', '', trecho)
    return (limpo or trecho)[:3].upper()


def _abreviar_palavras(trecho):
    """3 letras por palavra, sem preposições (ex.: 'ENGENHARIA DE ALIMENTOS' -> 'ENG ALI')."""
    palavras = [p for p in re.split(r'[\s/]+', trecho) if p and p.upper() not in PALAVRAS_IGNORADAS]
    partes = [_abreviar_trecho(p) for p in palavras if _abreviar_trecho(p)]
    return " ".join(partes) or _abreviar_trecho(trecho)


def _codigo_area(nome, caminho, limite=LIMITE_CODIGO):
    """
    Código da área: o próprio nome; se passar do limite, abreviado em etapas
    (níveis de cima com 3 letras; depois o último nível abreviado; por fim, cortado).
    """
    if len(nome) <= limite:
        return nome
    repetido = nome != caminho[-1]  # nome com o caminho completo
    if repetido:
        acima = [_abreviar_trecho(t) for t in caminho[:-1]]
        tentativa = SEPARADOR_NOME.join(acima + [caminho[-1]])
        if len(tentativa) <= limite:
            return tentativa
        tentativa = SEPARADOR_NOME.join(acima + [_abreviar_palavras(caminho[-1])])
    else:
        tentativa = _abreviar_palavras(nome)
    return tentativa[:limite].strip()


def _codigo_unico(base, usados, limite=LIMITE_CODIGO):
    """Garante código único (comparação sem maiúsc./minúsc.) com sufixo -2, -3..."""
    codigo, n = base, 1
    while _chave(codigo) in usados:
        n += 1
        sufixo = f"-{n}"
        codigo = base[:limite - len(sufixo)].rstrip() + sufixo
    usados.add(_chave(codigo))
    return codigo


def _registro_na_data(registros, data_ref):
    """
    Registro de funcionário que valia na data informada (start <= data <= end).
    Sem data ou sem registro na data: o registro aberto mais recente; senão, o mais recente.
    `registros` já vem ordenado do mais recente para o mais antigo.
    """
    if registros.empty:
        return None
    if data_ref:
        no_periodo = registros[(registros['_start'] <= data_ref) &
                               ((registros['_end'] == '') | (registros['_end'] >= data_ref))]
        if not no_periodo.empty:
            return no_periodo.iloc[0]
    abertos = registros[registros['_end'] == '']
    return (abertos if not abertos.empty else registros).iloc[0]


def _juntar_caminho(valores):
    """Pula níveis vazios e junta nível igual ao anterior. Devolve (caminho, posições usadas)."""
    caminho, posicoes = [], []
    for i, valor in enumerate(valores):
        if valor and not (caminho and _chave(caminho[-1]) == _chave(valor)):
            caminho.append(valor)
            posicoes.append(i)
    return tuple(caminho), posicoes


def _mindsight(df):
    """employee_codes de funcionários da Mindsight."""
    if df.empty or 'employee_code' not in df.columns:
        return set()
    marca = df['employee_code'].astype(str).str.contains('mindsight', case=False, na=False)
    for col in ['user.username', 'email', 'user.email', 'username']:
        if col in df.columns:
            marca |= df[col].astype(str).str.contains('mindsight', case=False, na=False)
    return set(df.loc[marca, 'employee_code'].map(_codigo))


def _preparar_vinculos(dados, ignorar, modo):
    """Vínculos de área de funcionário (sem Mindsight), filtrados pelo modo."""
    vinc = dados['areas_func'].copy()
    vinc['id'] = vinc['id'].map(_codigo)
    vinc['employee_code'] = vinc['employee_code'].map(_codigo)
    vinc['area_code'] = vinc['area_code'].map(_codigo)
    vinc['_start'] = vinc['start'].map(_data)
    vinc['_end'] = vinc['end'].map(_data)
    vinc = vinc[~vinc['employee_code'].isin(ignorar)]
    if modo == MODO_ATUAL:
        vinc = vinc[vinc['_end'] == '']
    return vinc.sort_values(['employee_code', '_start'])


# =============================================================================
# LEITURA DO CONTROLE
# =============================================================================
CONSULTAS = {
    'registros': ("os registros de funcionário do Controle", get_controle_employee_records_api,
                  ['employee_code', 'start', 'end']),
    'empresas': ("as empresas do Controle", get_controle_corporations_api, ['id', 'name']),
    'filiais': ("as filiais do Controle", get_controle_branch_corporations_api, ['id', 'name']),
    'areas': ("as áreas do Controle", get_controle_areas_api, ['id', 'code', 'name']),
    'areas_pai': ("as áreas pai do Controle", get_controle_parent_areas_api, None),
    'areas_func': ("as áreas dos funcionários do Controle", get_controle_employee_areas_api,
                   ['id', 'employee_code', 'area_code', 'start', 'end']),
    'funcionarios': ("os funcionários do Controle", get_controle_employees_api, ['employee_code']),
}
CONSULTAS_SISTEMA = ['registros', 'empresas', 'filiais', 'areas', 'areas_pai', 'areas_func']
CONSULTAS_PLANILHA = ['funcionarios', 'registros', 'areas', 'areas_pai', 'areas_func']


def _buscar_dados(tenant, token, bar, chaves):
    """Busca no Controle o que a aba usa."""
    dados = {}
    passo = 85 // max(len(chaves), 1)
    for i, chave in enumerate(chaves):
        descricao, funcao, obrigatorias = CONSULTAS[chave]
        bar.progress(5 + i * passo, text=f"Obtendo {descricao.split(' ', 1)[1]}...")
        df = chamar_api(descricao, funcao, tenant, token)
        if obrigatorias:
            validar_retorno_api(df, descricao, obrigatorias)
        dados[chave] = df if isinstance(df, pd.DataFrame) else pd.DataFrame()
    return dados


# =============================================================================
# MONTAGEM: BASE = DADOS DO SISTEMA
# =============================================================================
def _linhas_sistema(dados, niveis, modo, hoje):
    """Caminho de cada vínculo de área a partir dos dados do Controle."""
    emp = dados['empresas']
    fil = dados['filiais']
    nome_empresa = dict(zip(emp['id'].map(_codigo), emp['name'].map(_texto)))
    nome_filial = dict(zip(fil['id'].map(_codigo), fil['name'].map(_texto)))

    reg = dados['registros'].copy()
    reg['employee_code'] = reg['employee_code'].map(_codigo)
    reg['_start'] = reg['start'].map(_data)
    reg['_end'] = reg['end'].map(_data)

    def _col(df, nome):
        return df[nome] if nome in df.columns else pd.Series([''] * len(df), index=df.index)

    id_emp = _col(reg, 'id_corporation').map(_codigo)
    id_emp = id_emp.where(id_emp != '', _col(reg, 'corporation').map(_codigo))
    reg['_empresa'] = id_emp.map(nome_empresa).fillna('')
    reg['_empresa'] = reg['_empresa'].where(reg['_empresa'] != '', _col(reg, 'name').map(_texto))
    id_fil = _col(reg, 'id_branch_corporation').map(_codigo)
    id_fil = id_fil.where(id_fil != '', _col(reg, 'branch_corporation').map(_codigo))
    reg['_filial'] = id_fil.map(nome_filial).fillna('')
    reg['_filial'] = reg['_filial'].where(reg['_filial'] != '', _col(reg, 'name_branch_corporation').map(_texto))
    reg = reg.sort_values(['employee_code', '_start'], ascending=[True, False])
    registros_por_func = {cod: g for cod, g in reg.groupby('employee_code')}

    nome_col = 'name_employee' if 'name_employee' in reg.columns else None
    nome_func = dict(zip(reg['employee_code'], reg[nome_col].map(_texto))) if nome_col else {}

    areas = dados['areas']
    nome_area = dict(zip(areas['code'].map(_codigo), areas['name'].map(_texto)))

    pais = dados['areas_pai'].copy()
    pai_da_area = {}
    if not pais.empty and {'area_code', 'parent_code'}.issubset(pais.columns):
        pais['area_code'] = pais['area_code'].map(_codigo)
        pais['parent_code'] = pais['parent_code'].map(_codigo)
        pais['_start'] = pais['start'].map(_data) if 'start' in pais.columns else ''
        pais['_end'] = pais['end'].map(_data) if 'end' in pais.columns else ''
        pais = pais.sort_values(['area_code', '_start'], ascending=[True, False])
        for cod, g in pais.groupby('area_code'):
            abertas = g[g['_end'] == '']
            pai_da_area[cod] = (abertas if not abertas.empty else g).iloc[0]['parent_code']

    vinc = _preparar_vinculos(dados, _mindsight(reg), modo)

    linhas, avisos = [], []
    for _, v in vinc.iterrows():
        cod_func = v['employee_code']
        data_ref = v['_start'] if modo == MODO_TODAS else hoje
        r = _registro_na_data(registros_por_func.get(cod_func, pd.DataFrame()), data_ref)
        area_nome = nome_area.get(v['area_code'], '') or _texto(v.get('name', ''))
        cod_pai = pai_da_area.get(v['area_code'], '')
        valores = {
            EMPRESA: r['_empresa'] if r is not None else '',
            FILIAL: r['_filial'] if r is not None else '',
            AREA_PAI: nome_area.get(cod_pai, cod_pai),
            AREA: area_nome,
        }
        caminho, posicoes = _juntar_caminho([_nivel(valores[n]) for n in niveis])
        faltando = [n for n in niveis if not valores[n]]
        if r is None:
            avisos.append((cod_func, nome_func.get(cod_func, ''), v['area_code'],
                           'Funcionário sem registro de funcionário: empresa e filial ficaram vazias'))
        elif faltando:
            avisos.append((cod_func, nome_func.get(cod_func, ''), v['area_code'],
                           f"Sem {', '.join(faltando)}: esse nível foi pulado no caminho"))
        if not caminho:
            avisos.append((cod_func, nome_func.get(cod_func, ''), v['area_code'],
                           'Nenhum nível preenchido: o vínculo não foi atualizado'))
            continue
        linhas.append({
            'id_vinculo': v['id'], 'employee_code': cod_func, 'area_code_antigo': v['area_code'],
            'area_antiga': area_nome, 'start': v['_start'], 'end': v['_end'],
            'caminho': caminho, 'tipos': [niveis[p] for p in posicoes],
            'origem': {'Empresa': valores[EMPRESA], 'Filial': valores[FILIAL], 'Área pai': valores[AREA_PAI]},
        })
    return linhas, avisos, nome_func, len(vinc), vinc['employee_code'].nunique()


# =============================================================================
# MONTAGEM: BASE = PLANILHA
# =============================================================================
def _indice_unico(series_chave, series_codigo):
    """{chave: employee_code} só para chaves de um único funcionário; e {chave: códigos} das ambíguas."""
    grupos = {}
    for chave, cod in zip(series_chave, series_codigo):
        if chave:
            grupos.setdefault(chave, set()).add(cod)
    unicos = {k: next(iter(v)) for k, v in grupos.items() if len(v) == 1}
    ambiguos = {k: v for k, v in grupos.items() if len(v) > 1}
    return unicos, ambiguos


def situacao_funcionarios(registros, hoje):
    """{employee_code: 'Ativo' | 'Inativo desde AAAA-MM-DD'} pelos registros de funcionário."""
    if registros is None or registros.empty or 'employee_code' not in registros.columns:
        return {}
    reg = registros.copy()
    reg['employee_code'] = reg['employee_code'].map(_codigo)
    reg['_end'] = reg['end'].map(_data) if 'end' in reg.columns else ''
    situacao = {}
    for cod, g in reg.groupby('employee_code'):
        fins = list(g['_end'])
        if any(f == '' or f >= hoje for f in fins):
            situacao[cod] = 'Ativo'
        else:
            situacao[cod] = f"Inativo desde {max(fins)}"
    return situacao


def mapear_funcionarios(planilha, funcionarios, col_cpf, col_email, col_nome, escolhas=None):
    """
    Encontra o employee_code de cada linha da planilha: CPF -> e-mail -> nome.
    Quando uma chave bate com mais de um funcionário e nenhuma outra resolve, a linha fica pendente
    com os candidatos em '_candidatos'; `escolhas` ({índice da linha: employee_code}) resolve essas linhas.
    Devolve a planilha com as colunas 'employee_code', 'Encontrado por' e 'Funcionário no Controle'.
    """
    escolhas = escolhas or {}
    func = funcionarios.copy()
    func['employee_code'] = func['employee_code'].map(_codigo)
    func = func[func['employee_code'] != '']
    if 'name' not in func.columns:
        func['name'] = ''
    nome_por_codigo = dict(zip(func['employee_code'], func['name'].map(_texto)))

    vazio = pd.Series([''] * len(func), index=func.index)
    idx_cpf = _indice_unico(func['cpf'].map(_chave_cpf) if 'cpf' in func.columns else vazio, func['employee_code'])
    emails = vazio
    for col in ['email', 'user.email']:
        if col in func.columns:
            emails = emails.where(emails != '', func[col].map(_chave_email))
    idx_email = _indice_unico(emails, func['employee_code'])
    idx_nome = _indice_unico(func['name'].map(_chave_nome), func['employee_code'])

    tentativas = [('CPF', col_cpf, _chave_cpf, idx_cpf),
                  ('E-mail', col_email, _chave_email, idx_email),
                  ('Nome', col_nome, _chave_nome, idx_nome)]

    codigos, formas, motivos, lista_candidatos = [], [], [], []
    for idx, linha in planilha.iterrows():
        achado, forma, motivo, candidatos = '', '', [], None
        for rotulo, coluna, normalizar, (unicos, ambiguos) in tentativas:
            if not coluna:
                continue
            chave = normalizar(linha[coluna])
            if not chave:
                continue
            if chave in unicos:
                achado, forma = unicos[chave], rotulo
                break
            if chave in ambiguos:
                grupo = ambiguos[chave]
                # Junta as pistas: candidatos que batem em todas as chaves ambíguas
                candidatos = set(grupo) if candidatos is None else (candidatos & grupo or candidatos)
                motivo.append(f"{rotulo} com mais de um funcionário")
            else:
                motivo.append(f"{rotulo} não encontrado")
        candidatos = sorted(candidatos) if (candidatos and not achado) else []
        if candidatos and escolhas.get(idx) in candidatos:
            achado, forma = escolhas[idx], 'Escolha manual'
        elif candidatos:
            motivo.append('escolha o cadastro certo na seção de colaboradores com mais de um cadastro')
        codigos.append(achado)
        formas.append(forma)
        motivos.append('; '.join(motivo) if not achado else '')
        lista_candidatos.append(candidatos)
    saida = planilha.copy()
    saida['employee_code'] = codigos
    saida['Encontrado por'] = formas
    saida['Funcionário no Controle'] = [nome_por_codigo.get(c, '') for c in codigos]
    saida['_motivo'] = [m or 'Sem CPF, e-mail ou nome preenchido' for m in motivos]
    saida['_candidatos'] = lista_candidatos
    return saida


def candidatos_pendentes(mapa, funcionarios, situacao):
    """
    Linhas com mais de um cadastro possível: [(índice, linha no Excel, [(employee_code, descrição)], sugestão)].
    A sugestão é o único candidato ativo, quando houver só um.
    """
    func = funcionarios.copy()
    func['employee_code'] = func['employee_code'].map(_codigo)
    info = {}
    for _, f in func.iterrows():
        email = ''
        for col in ['email', 'user.email', 'user.username']:
            if col in func.columns and _codigo(f[col]):
                email = _codigo(f[col])
                break
        info[f['employee_code']] = (_texto(f['name']) if 'name' in func.columns else '', email)
    pendentes = []
    for idx, linha in mapa.iterrows():
        cands = linha['_candidatos']
        if not cands:
            continue
        opcoes = []
        for cod in cands:
            nome, email = info.get(cod, ('', ''))
            partes = [nome or '(sem nome)', f"código {cod}", situacao.get(cod, 'Sem registro de funcionário')]
            if email:
                partes.append(email)
            opcoes.append((cod, ' · '.join(partes)))
        ativos = [c for c in cands if situacao.get(c) == 'Ativo']
        pendentes.append((idx, idx + 2, opcoes, ativos[0] if len(ativos) == 1 else ''))
    return pendentes


def _linhas_planilha(dados, planilha, cols_niveis, col_cpf, col_email, col_nome, modo, hoje, escolhas=None):
    """Caminho de cada vínculo a partir da planilha (uma linha por colaborador)."""
    func = dados['funcionarios']
    ignorar = _mindsight(func)
    mapa = mapear_funcionarios(planilha, func, col_cpf, col_email, col_nome, escolhas)

    areas = dados['areas']
    nome_area = dict(zip(areas['code'].map(_codigo), areas['name'].map(_texto)))
    vinc = _preparar_vinculos(dados, ignorar, modo)
    vinc_por_func = {cod: g for cod, g in vinc.groupby('employee_code')}

    raizes = {_nivel(v) for v in mapa[cols_niveis[0]] if _nivel(v)}
    raiz_unica = next(iter(raizes)) if len(raizes) == 1 else ''

    def _ident(linha):
        return _texto(linha[col_nome]) if col_nome else (_codigo(linha[col_cpf]) if col_cpf else '')

    linhas, avisos, nome_func, ja_vistos = [], [], {}, {}
    for num, linha in mapa.iterrows():
        n_linha = num + 2  # linha no Excel (cabeçalho = 1)
        cod = linha['employee_code']
        if not cod:
            avisos.append(('', _ident(linha), '', f"Linha {n_linha}: colaborador não encontrado ({linha['_motivo']})"))
            continue
        if cod in ignorar:
            continue
        nome_func[cod] = linha['Funcionário no Controle']
        valores = [_nivel(linha[c]) for c in cols_niveis]
        if not valores[0] and raiz_unica:
            valores[0] = raiz_unica
        caminho, posicoes = _juntar_caminho(valores)
        if not caminho:
            avisos.append((cod, nome_func[cod], '', f"Linha {n_linha}: nenhum nível preenchido"))
            continue
        if not valores[0]:
            avisos.append((cod, nome_func[cod], '', f"Linha {n_linha}: sem {cols_niveis[0]} (raiz); "
                                                    f"a área ficou fora da raiz"))
        if cod in ja_vistos:
            if ja_vistos[cod] != caminho:
                avisos.append((cod, nome_func[cod], '', f"Linha {n_linha}: colaborador repetido na planilha com outra "
                                                        f"área ({' > '.join(caminho)}). Vale a primeira linha."))
            continue
        ja_vistos[cod] = caminho
        tipos = [cols_niveis[p] for p in posicoes]

        vinculos = vinc_por_func.get(cod)
        if vinculos is None or vinculos.empty:
            avisos.append((cod, nome_func[cod], '', f"Sem vínculo de área {'atual ' if modo == MODO_ATUAL else ''}"
                                                    f"no Controle: será aberto um vínculo novo a partir de {hoje}"))
            linhas.append({'id_vinculo': '', 'employee_code': cod, 'area_code_antigo': '', 'area_antiga': '',
                           'start': hoje, 'end': '', 'caminho': caminho, 'tipos': tipos, 'origem': {},
                           'novo': True})
            continue
        for _, v in vinculos.iterrows():
            linhas.append({
                'id_vinculo': v['id'], 'employee_code': cod, 'area_code_antigo': v['area_code'],
                'area_antiga': nome_area.get(v['area_code'], ''), 'start': v['_start'], 'end': v['_end'],
                'caminho': caminho, 'tipos': tipos, 'origem': {},
            })

    envolvidos = {l['employee_code'] for l in linhas}
    resumo_mapa = mapa['Encontrado por'].replace('', 'Não encontrado').value_counts().to_dict()
    return linhas, avisos, nome_func, sum(1 for l in linhas if l['id_vinculo']), len(envolvidos), resumo_mapa, mapa


# =============================================================================
# SAÍDA (comum aos dois modos)
# =============================================================================
def _relacoes_pai_abertas(areas_pai):
    """{código da área (chave): relação de área pai em aberto mais recente} no Controle."""
    if areas_pai is None or areas_pai.empty or not {'area_code', 'parent_code'}.issubset(areas_pai.columns):
        return {}
    pais = areas_pai.copy()
    pais['_area'] = pais['area_code'].map(_codigo)
    pais['_pai'] = pais['parent_code'].map(_codigo)
    pais['_id'] = pais['id'].map(_codigo) if 'id' in pais.columns else ''
    pais['_start'] = pais['start'].map(_data) if 'start' in pais.columns else ''
    pais['_end'] = pais['end'].map(_data) if 'end' in pais.columns else ''
    pais = pais[pais['_end'] == ''].sort_values('_start', ascending=False)
    abertas = {}
    for _, p in pais.iterrows():
        abertas.setdefault(_chave(p['_area']), {'id': p['_id'], 'parent_code': p['_pai'], 'start': p['_start']})
    return abertas


def gerar_saida(linhas, avisos, nome_func, areas_controle, niveis, modo, hoje, qtd_vinculos, qtd_func,
                extras=None, areas_pai=None):
    """
    Nós da hierarquia, códigos, arquivos de importação e conferência.
    Área que bate com UMA única área do Controle (código ou nome) é reaproveitada: não é criada de novo e só a área pai dela
    é atualizada (pelo id em "todas as áreas"; fechando hoje e abrindo outra em "só a atual").
    """
    codigo_real = {}
    nome_real = {}
    for c, n in zip(areas_controle['code'], areas_controle['name']):
        if _codigo(c):
            codigo_real.setdefault(_chave(c), _codigo(c))
            nome_real.setdefault(_chave(c), _texto(n))
    pai_aberto = _relacoes_pai_abertas(areas_pai)

    # --- Nós (cada trecho de caminho) ---
    nos, tipo_no = {}, {}
    for linha in linhas:
        c = linha['caminho']
        for k in range(1, len(c) + 1):
            nos.setdefault(c[:k], None)
            tipo_no.setdefault(c[:k], linha['tipos'][k - 1])

    caminhos_por_valor = {}
    for caminho in nos:
        caminhos_por_valor.setdefault(_chave(caminho[-1]), set()).add(caminho)

    ordenados = sorted(nos, key=lambda c: (len(c), [_chave(x) for x in c]))
    # Áreas do Controle por código e por nome (nome sem acento/maiúsc.), para achar a área já existente
    areas_por_codigo, areas_por_nome = {}, {}
    for c, n in zip(areas_controle['code'], areas_controle['name']):
        if _codigo(c):
            areas_por_codigo.setdefault(_chave(c), set()).add(_codigo(c))
            if _chave_nome(n):
                areas_por_nome.setdefault(_chave_nome(n), set()).add(_codigo(c))

    usados = set(codigo_real)          # códigos que uma área NOVA não pode usar
    reaproveitados = set()             # códigos existentes já usados por um nó
    for caminho in ordenados:
        repetido = len(caminhos_por_valor[_chave(caminho[-1])]) > 1
        nome = SEPARADOR_NOME.join(caminho) if repetido else caminho[-1]
        base = _codigo_area(nome, caminho)
        # Reaproveita só quando UMA única área do Controle bate pelo código ou pelo nome
        iguais = areas_por_codigo.get(_chave(base), set()) | areas_por_nome.get(_chave_nome(nome), set())
        if len(iguais) == 1 and _chave(next(iter(iguais))) not in reaproveitados:
            existente = next(iter(iguais))
            reaproveitados.add(_chave(existente))
            nos[caminho] = {'code': existente, 'name': nome, 'nivel': len(caminho), 'existe': True}
            continue
        codigo = _codigo_unico(base, usados)
        nos[caminho] = {'code': codigo, 'name': nome, 'nivel': len(caminho), 'existe': False}
        if len(iguais) > 1:
            avisos.append(('', '', codigo, f"Já existem {len(iguais)} áreas no Controle com o nome ou código "
                                           f"{nome} ({', '.join(sorted(iguais))}): foi criada a área nova "
                                           f"{codigo}, que junta os funcionários delas"))
        elif codigo != base:
            avisos.append(('', '', codigo, f"Código {base} já usado por outra área: "
                                           f"a área {nome} ficou com o código {codigo}"))

    novos = [c for c in ordenados if not nos[c]['existe']]

    # --- Arquivos de importação: áreas e registros só das áreas novas ---
    df_areas = pd.DataFrame([{'id': '', 'code': nos[c]['code'], 'name': nos[c]['name']} for c in novos],
                            columns=['id', 'code', 'name'])
    df_registros = pd.DataFrame([{'id': '', 'area_code': nos[c]['code'], 'start': INICIO_PADRAO, 'end': ''}
                                 for c in novos], columns=['id', 'area_code', 'start', 'end'])

    # --- Áreas pai ---
    pais_rows = []
    for c in ordenados:
        n = nos[c]
        atual = pai_aberto.get(_chave(n['code'])) if n['existe'] else None
        if len(c) == 1:
            if atual:
                avisos.append(('', '', n['code'], f"A área raiz {n['code']} já existe e tem a área pai "
                                                  f"{atual['parent_code']} no Controle. Ela não foi alterada."))
            continue
        novo_pai = nos[c[:-1]]['code']
        if not atual:
            pais_rows.append({'id': '', 'area_code': n['code'], 'parent_code': novo_pai,
                              'start': INICIO_PADRAO, 'end': '',
                              'Ação': 'Criar área pai' if not n['existe'] else 'Criar área pai (área já existente)'})
        elif _chave(atual['parent_code']) == _chave(novo_pai):
            continue  # já está com o pai certo
        elif modo == MODO_TODAS or not atual['start'] or atual['start'] >= hoje:
            pais_rows.append({'id': atual['id'], 'area_code': n['code'], 'parent_code': novo_pai,
                              'start': atual['start'] or INICIO_PADRAO, 'end': '',
                              'Ação': f"Atualizar área pai (era {atual['parent_code']})"})
        else:
            pais_rows.append({'id': atual['id'], 'area_code': n['code'], 'parent_code': atual['parent_code'],
                              'start': atual['start'], 'end': hoje, 'Ação': 'Fechar área pai atual'})
            pais_rows.append({'id': '', 'area_code': n['code'], 'parent_code': novo_pai,
                              'start': hoje, 'end': '', 'Ação': 'Abrir nova área pai'})
    df_pais_conf = pd.DataFrame(pais_rows, columns=['id', 'area_code', 'parent_code', 'start', 'end', 'Ação'])
    df_pais = df_pais_conf.drop(columns=['Ação'])

    # --- Áreas dos funcionários ---
    func_rows = []
    sem_mudanca = 0
    for linha in linhas:
        novo = nos[linha['caminho']]['code']
        if linha.get('novo'):
            func_rows.append({'employee_code': linha['employee_code'], 'area_code': novo,
                              'start': hoje, 'end': '', 'id': '', 'Ação': 'Abrir vínculo na nova área'})
        elif _chave(linha['area_code_antigo']) == _chave(novo):
            sem_mudanca += 1  # o vínculo já está nessa área
        elif modo == MODO_TODAS:
            func_rows.append({'employee_code': linha['employee_code'], 'area_code': novo,
                              'start': linha['start'], 'end': linha['end'], 'id': linha['id_vinculo'],
                              'Ação': 'Atualizar vínculo'})
        else:
            if linha['start'] and linha['start'] >= hoje:
                avisos.append((linha['employee_code'], nome_func.get(linha['employee_code'], ''),
                               linha['area_code_antigo'],
                               f"O vínculo atual começa em {linha['start']}, igual ou depois de hoje: "
                               f"não dá para fechar em {hoje}. Ajuste esse vínculo manualmente."))
                continue
            func_rows.append({'employee_code': linha['employee_code'], 'area_code': linha['area_code_antigo'],
                              'start': linha['start'], 'end': hoje, 'id': linha['id_vinculo'],
                              'Ação': 'Fechar vínculo atual'})
            func_rows.append({'employee_code': linha['employee_code'], 'area_code': novo,
                              'start': hoje, 'end': '', 'id': '', 'Ação': 'Abrir vínculo na nova área'})
    df_func_conf = pd.DataFrame(func_rows, columns=['employee_code', 'area_code', 'start', 'end', 'id', 'Ação'])
    df_func = df_func_conf.drop(columns=['Ação'])

    # --- Conferência ---
    df_mapa = pd.DataFrame([{
        'Colaborador': nome_func.get(l['employee_code'], ''),
        'employee_code': l['employee_code'],
        'id do vínculo': l['id_vinculo'],
        'Início do vínculo': l['start'],
        'Fim do vínculo': l['end'],
        **l['origem'],
        'Área antiga': l['area_antiga'],
        'Código antigo': l['area_code_antigo'],
        'Nova área': nos[l['caminho']]['name'],
        'Novo código': nos[l['caminho']]['code'],
        'Caminho': ' > '.join(l['caminho']),
    } for l in linhas])

    # Funcionários por área (posição atual de cada um: vínculo em aberto mais recente; sem vínculo
    # em aberto, o mais recente). Direto e somando as áreas abaixo.
    posicao = {}
    for l in linhas:
        ordem = (l['end'] == '', l['start'])
        atual = posicao.get(l['employee_code'])
        if atual is None or ordem > atual[0]:
            posicao[l['employee_code']] = (ordem, l['caminho'])
    func_direto = {}
    for cod, (_, caminho) in posicao.items():
        func_direto.setdefault(caminho, set()).add(cod)
    func_total = {}
    for c in nos:
        func_total[c] = set().union(*[f for cam, f in func_direto.items() if cam[:len(c)] == c] or [set()])

    df_arvore = pd.DataFrame([{
        'Nível': nos[c]['nivel'],
        'Tipo': tipo_no[c],
        'Situação': 'Já existe (reaproveitada)' if nos[c]['existe'] else 'Nova',
        'Nome': nos[c]['name'],
        'Código': nos[c]['code'],
        'Nome atual no Controle': nome_real.get(_chave(nos[c]['code']), '') if nos[c]['existe'] else '',
        'Área pai (nome)': nos[c[:-1]]['name'] if len(c) > 1 else '',
        'Área pai (código)': nos[c[:-1]]['code'] if len(c) > 1 else '',
        'Caminho': ' > '.join(c),
        'Funcionários na área': len(func_direto.get(c, ())),
        'Funcionários na área e abaixo': len(func_total[c]),
    } for c in ordenados])

    df_avisos = pd.DataFrame(avisos, columns=['employee_code', 'Colaborador', 'Área (código)', 'Aviso']).drop_duplicates()

    resumo = [
        ('Hierarquia', ' > '.join(niveis)),
        ('Atualização dos funcionários', 'Todas as áreas (atuais e antigas)' if modo == MODO_TODAS
         else f'Só a área atual (fecha e abre em {hoje})'),
        *(extras or []),
        ('Vínculos de área analisados', qtd_vinculos),
        ('Vínculos que já estão na área certa (sem alteração)', sem_mudanca),
        ('Funcionários envolvidos', qtd_func),
        ('Áreas na hierarquia', len(ordenados)),
        ('Áreas novas', len(df_areas)),
        ('Áreas que já existem (reaproveitadas)', len(ordenados) - len(novos)),
        ('Linhas no arquivo de áreas pai', len(df_pais)),
        ('Linhas no arquivo de áreas dos funcionários', len(df_func)),
        ('Avisos', len(df_avisos)),
    ]
    resumo = pd.DataFrame(resumo, columns=['Item', 'Valor'])
    resumo['Valor'] = resumo['Valor'].astype(str)

    def _pessoas(codigos):
        return sorted(((nome_func.get(cod, '') or cod, cod) for cod in codigos), key=lambda x: _chave_nome(x[0]))

    arvore_nos = {c: {**nos[c], 'direto': len(func_direto.get(c, ())), 'total': len(func_total[c]),
                      'pessoas': _pessoas(func_direto.get(c, ()))}
                  for c in ordenados}

    return {
        'resumo': resumo,
        'areas': df_areas,
        'registros': df_registros,
        'pais': df_pais,
        'pais_conf': df_pais_conf,
        'funcionarios': df_func,
        'funcionarios_conf': df_func_conf,
        'arvore': df_arvore,
        'arvore_nos': arvore_nos,
        'mapa': df_mapa,
        'avisos': df_avisos,
    }


def montar_hierarquia(dados, niveis, modo, hoje):
    """Base = dados do sistema. niveis: dimensões do 1º ao último (ex.: [EMPRESA, FILIAL, ÁREA PAI, ÁREA])."""
    linhas, avisos, nome_func, qtd_vinc, qtd_func = _linhas_sistema(dados, niveis, modo, hoje)
    return gerar_saida(linhas, avisos, nome_func, dados['areas'], niveis, modo, hoje, qtd_vinc, qtd_func,
                       areas_pai=dados.get('areas_pai'))


def montar_hierarquia_planilha(dados, planilha, cols_niveis, col_cpf, col_email, col_nome, modo, hoje,
                               escolhas=None):
    """Base = planilha. cols_niveis: colunas da planilha do 1º ao último nível.
    escolhas: {índice da linha: employee_code} para colaboradores com mais de um cadastro."""
    linhas, avisos, nome_func, qtd_vinc, qtd_func, resumo_mapa, mapa = _linhas_planilha(
        dados, planilha, cols_niveis, col_cpf, col_email, col_nome, modo, hoje, escolhas)
    extras = [('Linhas da planilha', len(planilha))] + \
             [(f"Colaboradores encontrados por {k}" if k != 'Não encontrado' else 'Colaboradores não encontrados', v)
              for k, v in resumo_mapa.items()]
    res = gerar_saida(linhas, avisos, nome_func, dados['areas'], cols_niveis, modo, hoje, qtd_vinc, qtd_func,
                      extras, areas_pai=dados.get('areas_pai'))
    colunas_mapa = [c for c in [col_nome, col_cpf, col_email] if c] + \
                   ['employee_code', 'Encontrado por', 'Funcionário no Controle']
    res['identificacao'] = mapa[colunas_mapa].rename(columns={'employee_code': 'employee_code encontrado'})
    return res


# =============================================================================
# ÁRVORE EM CASCATA
# =============================================================================
def html_arvore(nos, titulo='', subtitulo='', interno=True):
    """
    Página HTML (autossuficiente) com a árvore em cascata: raiz em cima, filhos abrem em cascata e
    cada área mostra, recolhida, a lista dos funcionários que ficam nela. Tem busca (área ou pessoa),
    botões para abrir/fechar tudo e para esconder os funcionários.
    titulo/subtitulo: cabeçalho (para o arquivo enviado ao cliente).
    interno: mostra códigos e a etiqueta "já existe" (uso interno). Para o cliente, use False.
    """
    filhos = {}
    for c in nos:
        filhos.setdefault(c[:-1], []).append(c)
    e = html.escape

    def _lista(pessoas):
        if not pessoas:
            return ''
        itens = ''.join(
            f"<li>{e(nome)}" + (f" <span class='cod'>{e(cod)}</span>" if interno and nome != cod else '') + "</li>"
            for nome, cod in pessoas)
        rotulo = f"{len(pessoas)} funcionário{'s' if len(pessoas) != 1 else ''} nesta área"
        return f"<details class='funcs'><summary>👥 {rotulo}</summary><ul class='lista'>{itens}</ul></details>"

    def _no(c, profundidade):
        n = nos[c]
        etiqueta = (f"<b>{e(n['name'])}</b>"
                    + (f" <span class='cod'>{e(n['code'])}</span>" if interno else '')
                    + f" <span class='qtd' title='Funcionários na área e nas áreas abaixo dela'>{n['total']}</span>"
                    + ("<span class='existe'>já existe</span>" if interno and n.get('existe') else ''))
        conteudo = _lista(n.get('pessoas', [])) + ''.join(_no(f, profundidade + 1) for f in filhos.get(c, []))
        busca = e(n['name'], quote=True)
        if not conteudo:
            return f"<div class='no folha' data-nome=\"{busca}\">{etiqueta}</div>"
        aberto = ' open' if profundidade == 0 else ''
        return (f"<details class='no' data-nome=\"{busca}\"{aberto}><summary>{etiqueta}</summary>"
                f"<div class='filhos'>{conteudo}</div></details>")

    corpo = ''.join(_no(c, 0) for c in filhos.get((), []))
    cabecalho = ''
    if titulo:
        cabecalho = f"<h1>{e(titulo)}</h1>" + (f"<p class='sub'>{e(subtitulo)}</p>" if subtitulo else '')
    return f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{e(titulo or 'Hierarquia de áreas')}</title>
<style>
  body {{ font-family: 'Source Sans Pro', 'Segoe UI', Arial, sans-serif; font-size: 14px; color: #262730;
         margin: {'24px auto; max-width: 1100px; padding: 0 16px' if titulo else '0'}; }}
  h1 {{ font-size: 22px; margin: 0 0 4px; }}
  .sub {{ color: #666; margin: 0 0 16px; }}
  .barra {{ position: sticky; top: 0; background: #fff; padding: 6px 0 10px; display: flex; gap: 8px;
            flex-wrap: wrap; align-items: center; z-index: 1; border-bottom: 1px solid #eee; margin-bottom: 8px; }}
  .barra input[type=search] {{ flex: 1; min-width: 220px; padding: 6px 10px; border: 1px solid #ccc; border-radius: 6px; font-size: 14px; }}
  .barra button {{ padding: 6px 10px; border: 1px solid #ccc; background: #f7f7f9; border-radius: 6px; cursor: pointer; font-size: 13px; }}
  .barra label {{ font-size: 13px; color: #444; }}
  details > summary {{ cursor: pointer; padding: 3px 0; }}
  .filhos {{ margin-left: 22px; border-left: 1px dashed #bbb; padding-left: 10px; }}
  .folha {{ padding: 3px 0 3px 16px; }}
  .cod {{ color: #777; font-family: Consolas, monospace; font-size: 12px; margin-left: 4px; }}
  .qtd {{ background: #eef3fb; color: #1f4e8c; border-radius: 8px; padding: 0 7px; font-size: 12px; margin-left: 6px; }}
  .existe {{ background: #fff4e0; color: #8a5a00; border-radius: 8px; padding: 0 6px; font-size: 12px; margin-left: 6px; }}
  details.funcs > summary {{ color: #555; font-size: 13px; }}
  .lista {{ list-style: none; margin: 4px 0 8px; padding: 8px 10px; background: #fafafa; border: 1px solid #eee;
           border-radius: 6px; display: grid; grid-template-columns: repeat(auto-fill, minmax(240px, 1fr));
           gap: 2px 16px; max-height: 260px; overflow-y: auto; }}
  .lista li {{ font-size: 13px; padding: 1px 0; }}
  .marca {{ background: #fff3a3; border-radius: 3px; }}
  .lista li.marca {{ justify-self: start; padding: 1px 4px; }}
  body.sem-func details.funcs {{ display: none; }}
  .vazio {{ color: #888; padding: 8px 0; display: none; }}
</style></head>
<body>
{cabecalho}
<div class="barra">
  <input type="search" id="busca" placeholder="Buscar área ou funcionário...">
  <button onclick="abrirTudo(true)">Abrir tudo</button>
  <button onclick="abrirTudo(false)">Fechar tudo</button>
  <label><input type="checkbox" id="mostrar" checked onchange="document.body.classList.toggle('sem-func', !this.checked)"> Mostrar funcionários</label>
</div>
<div id="arvore">{corpo}</div>
<div class="vazio" id="vazio">Nada encontrado.</div>
<script>
  const norm = t => (t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  function abrirTudo(abrir) {{
    document.querySelectorAll('#arvore details.no').forEach(d => d.open = abrir);
    if (!abrir) document.querySelectorAll('#arvore details.funcs').forEach(d => d.open = false);
  }}
  function mostrarAcima(el) {{
    let p = el.parentElement;
    while (p && p.id !== 'arvore') {{
      if (p.classList.contains('no')) p.style.display = '';
      if (p.tagName === 'DETAILS') p.open = true;
      p = p.parentElement;
    }}
  }}
  document.getElementById('busca').addEventListener('input', ev => {{
    const q = norm(ev.target.value.trim());
    const nos = document.querySelectorAll('#arvore .no');
    const pessoas = document.querySelectorAll('#arvore .lista li');
    document.querySelectorAll('#arvore .marca').forEach(x => x.classList.remove('marca'));
    if (!q) {{
      nos.forEach(n => n.style.display = '');
      pessoas.forEach(li => li.style.display = '');
      document.getElementById('vazio').style.display = 'none';
      return;
    }}
    nos.forEach(n => n.style.display = 'none');
    pessoas.forEach(li => li.style.display = 'none');
    let achou = 0;
    nos.forEach(n => {{
      if (norm(n.dataset.nome).includes(q)) {{
        achou++;
        n.style.display = '';
        n.querySelectorAll('.no, li').forEach(x => x.style.display = '');
        n.querySelector('b').classList.add('marca');
        mostrarAcima(n);
      }}
    }});
    pessoas.forEach(li => {{
      if (norm(li.textContent).includes(q)) {{
        achou++;
        li.style.display = '';
        li.classList.add('marca');
        mostrarAcima(li);
      }}
    }});
    document.getElementById('vazio').style.display = achou ? 'none' : 'block';
  }});
</script>
</body></html>"""


# =============================================================================
# TELA
# =============================================================================
def _ler_planilha(arquivo):
    """Lê Excel (escolhendo a aba) ou CSV, tudo como texto."""
    if arquivo.name.lower().endswith('.csv'):
        return ler_csv_seguro(arquivo, como_texto=True)
    abas = pd.ExcelFile(arquivo).sheet_names
    aba = st.selectbox("Aba da planilha", abas, key="aba_planilha_t9") if len(abas) > 1 else abas[0]
    df = pd.read_excel(arquivo, sheet_name=aba, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df.dropna(how='all').reset_index(drop=True)


def _sugerir(colunas, termos):
    """Coluna cujo nome (sem acento, minúsculo) contém um dos termos."""
    for c in colunas:
        if any(t in _sem_acento(c).lower() for t in termos):
            return c
    return SEM_COLUNA


def _config_sistema():
    qtd = st.number_input("Quantos níveis a hierarquia terá?", min_value=1, max_value=len(DIMENSOES),
                          value=len(DIMENSOES), step=1, key="qtd_niveis_t9")
    niveis = []
    colunas = st.columns(int(qtd))
    for i in range(int(qtd)):
        opcoes = [d for d in DIMENSOES if d not in niveis]
        chave = f"nivel_{i}_t9"
        if st.session_state.get(chave) not in opcoes:
            st.session_state[chave] = opcoes[0]
        niveis.append(colunas[i].selectbox(f"{i + 1}º nível", opcoes, key=chave))
    st.caption("Cada opção só pode ser usada em um nível. Os funcionários ficam no último nível do caminho deles.")
    return niveis


def _config_planilha():
    """Upload e escolha das colunas. Devolve (planilha, cols_niveis, col_cpf, col_email, col_nome) ou None."""
    arquivo = st.file_uploader("Planilha com uma linha por colaborador (Excel ou CSV)",
                               type=['xlsx', 'xls', 'csv'], key="arquivo_t9")
    if arquivo is None:
        return None
    try:
        planilha = _ler_planilha(arquivo)
    except Exception as e:
        st.error(f"Não foi possível ler a planilha: {e}")
        return None
    if planilha.empty:
        st.error("A planilha está vazia.")
        return None
    colunas = list(planilha.columns)
    st.caption(f"{len(planilha)} linhas lidas.")

    st.markdown("**Identificação do colaborador** (procura nesta ordem: CPF → e-mail → nome)")
    opcoes = [SEM_COLUNA] + colunas
    c1, c2, c3 = st.columns(3)
    escolhas = []
    for col, rotulo, termos, chave in [(c1, "Coluna do CPF", ['cpf'], 'col_cpf_t9'),
                                       (c2, "Coluna do e-mail", ['mail'], 'col_email_t9'),
                                       (c3, "Coluna do nome", ['nome', 'name', 'colaborador'], 'col_nome_t9')]:
        if st.session_state.get(chave) not in opcoes:
            st.session_state[chave] = _sugerir(colunas, termos)
        valor = col.selectbox(rotulo, opcoes, key=chave)
        escolhas.append(None if valor == SEM_COLUNA else valor)
    col_cpf, col_email, col_nome = escolhas
    usadas = {c for c in escolhas if c}

    st.markdown("**Níveis da hierarquia** (do maior para o menor; o 1º é a raiz)")
    livres = [c for c in colunas if c not in usadas]
    qtd = st.number_input("Quantos níveis a hierarquia terá?", min_value=1, max_value=max(len(livres), 1),
                          value=min(4, max(len(livres), 1)), step=1, key="qtd_niveis_planilha_t9")
    cols_niveis = []
    linha_cols = st.columns(min(int(qtd), 6))
    for i in range(int(qtd)):
        opcoes_nivel = [c for c in livres if c not in cols_niveis]
        if not opcoes_nivel:
            break
        chave = f"col_nivel_{i}_t9"
        if st.session_state.get(chave) not in opcoes_nivel:
            st.session_state[chave] = opcoes_nivel[0]
        cols_niveis.append(linha_cols[i % len(linha_cols)].selectbox(f"{i + 1}º nível", opcoes_nivel, key=chave))
    st.caption("Cada coluna só pode ser usada em um nível. Os colaboradores ficam no último nível preenchido "
               "da linha deles. Os nomes das áreas ficam em MAIÚSCULAS.")

    with st.expander("Prévia da planilha"):
        st.dataframe(planilha.head(20), width='stretch', hide_index=True)
    return planilha, cols_niveis, col_cpf, col_email, col_nome


def _escolher_cadastros(dados, planilha, col_cpf, col_email, col_nome, hoje):
    """Mostra os colaboradores com mais de um cadastro possível e devolve {índice da linha: employee_code}."""
    mapa = mapear_funcionarios(planilha, dados['funcionarios'], col_cpf, col_email, col_nome)
    situacao = situacao_funcionarios(dados.get('registros'), hoje)
    pendentes = candidatos_pendentes(mapa, dados['funcionarios'], situacao)
    if not pendentes:
        return {}
    st.write(f"### 👤 Colaboradores com mais de um cadastro ({len(pendentes)})")
    st.caption("O CPF, o e-mail ou o nome dessas linhas bate com mais de um funcionário no Controle. Escolha o "
               "cadastro certo. Quando só um deles está ativo, ele já vem marcado. Linhas sem escolha não "
               "são atualizadas.")
    escolhas = {}
    for idx, n_linha, opcoes, sugestao in pendentes:
        linha = planilha.loc[idx]
        partes = [_texto(linha[c]) for c in [col_nome, col_cpf, col_email] if c and _texto(linha[c])]
        rotulos = {'': '(não atualizar este colaborador)', **dict(opcoes)}
        valores = list(rotulos)
        chave = f"esc_t9_{idx}"
        if chave not in st.session_state:
            st.session_state[chave] = sugestao
        escolha = st.selectbox(f"Linha {n_linha}: {' · '.join(partes)}", valores,
                               format_func=rotulos.get, key=chave)
        if escolha:
            escolhas[idx] = escolha
    return escolhas


def render_aba9():
    for chave, valor in {'t9_processed': False, 't9_tenant': "", 't9_resultado': {}, 't9_params': {}}.items():
        st.session_state.setdefault(chave, valor)

    st.header("Criação de Hierarquia de Áreas")

    st.info(
        "💡 **O que esta página faz?**\n"
        "Monta uma nova hierarquia de áreas no Controle, a partir dos dados que já estão no sistema "
        "(**Empresa**, **Filial**, **Área pai** e **Área**) ou de uma **planilha** com uma linha por "
        "colaborador, e gera os arquivos de importação: áreas novas, registros de área, áreas pai e áreas "
        "dos funcionários. Nada é gravado no Controle.\n\n"
        "🏷️ **Nomes:** sempre em MAIÚSCULAS. Uma área mantém o nome curto quando aparece em um só caminho "
        "da hierarquia; quando aparece em caminhos diferentes, recebe o caminho completo, como "
        "`MODIRUM GESPI - TAMOIOS - ENGENHARIA`.\n\n"
        "🔤 **Código:** o próprio nome da área. Acima de 50 caracteres ele é abreviado "
        "(ex.: `MOD - TAM - ENG - ENGENHARIA DE ALIMENTOS`). Se **uma única** área do Controle tem o "
        "mesmo código ou o mesmo nome, ela é reaproveitada e só a área pai dela é atualizada. Se houver mais de "
        "uma (ex.: três COMERCIAL), é criada uma área nova e o código ganha `-2`, `-3`...\n\n"
        "👤 **Planilha:** quando um colaborador tem mais de um cadastro (ex.: um ativo e um inativo), você "
        "escolhe qual usar.\n\n"
        "🚫 Funcionários da Mindsight são desconsiderados."
    )

    st.markdown("### 🔑 Credenciais de Acesso")
    c1, c2 = st.columns(2)
    tenant_t9 = c1.text_input("Tenant do Cliente", key="tenant_t9", placeholder="Ex: empresa123")
    token_controle_t9 = c2.text_input("Token do Controle", key="token_controle_t9")

    st.markdown("### 🧱 Como será a hierarquia")
    base = st.radio("A hierarquia será montada com base em:",
                    ["Dados que já estão no sistema", "Planilha"], key="base_t9", horizontal=True)
    usar_planilha = base == "Planilha"
    config = _config_planilha() if usar_planilha else _config_sistema()

    st.markdown("### 👥 Atualização das áreas dos funcionários")
    modo = st.radio("Como os funcionários serão atualizados?", list(OPCOES_MODO),
                    format_func=OPCOES_MODO.get, index=None, key="modo_t9")
    if usar_planilha:
        st.caption("Só os colaboradores encontrados na planilha são atualizados; os demais ficam como estão.")

    if st.button("Gerar Hierarquia", key="btn_t9"):
        if not tenant_t9 or not token_controle_t9:
            st.error("Preencha o Tenant e o Token do Controle.")
        elif modo is None:
            st.error("Escolha como as áreas dos funcionários serão atualizadas.")
        elif usar_planilha and config is None:
            st.error("Envie a planilha.")
        elif usar_planilha and not any(config[2:]):
            st.error("Escolha ao menos uma coluna de identificação (CPF, e-mail ou nome).")
        else:
            hoje = date.today().strftime('%Y-%m-%d')
            bar = st.progress(0, text="Iniciando...")
            try:
                chaves = CONSULTAS_PLANILHA if usar_planilha else CONSULTAS_SISTEMA
                dados = _buscar_dados(tenant_t9.strip(), token_controle_t9.strip(), bar, chaves)
                bar.progress(90, text="Montando a hierarquia...")
                # Escolhas de cadastro de uma geração anterior não valem mais
                for k in [k for k in st.session_state if str(k).startswith('esc_t9_')]:
                    del st.session_state[k]
                st.session_state.t9_params = {'planilha': usar_planilha, 'config': config, 'modo': modo,
                                              'hoje': hoje, 'dados': dados}
                if not usar_planilha:
                    st.session_state.t9_resultado = montar_hierarquia(dados, config, modo, hoje)
                st.session_state.t9_tenant = tenant_t9.strip()
                st.session_state.t9_processed = True
                bar.progress(100, text="Concluído!")
            except Exception as e:
                st.session_state.t9_processed = False
                bar.empty()
                st.error(f"Erro ao montar a hierarquia: {e}")

    if not st.session_state.t9_processed or not st.session_state.t9_params:
        return

    params = st.session_state.t9_params
    if params['planilha']:
        planilha, cols_niveis, col_cpf, col_email, col_nome = params['config']
        dados = params['dados']
        escolhas = _escolher_cadastros(dados, planilha, col_cpf, col_email, col_nome, params['hoje'])
        try:
            res = montar_hierarquia_planilha(dados, planilha, cols_niveis, col_cpf, col_email, col_nome,
                                             params['modo'], params['hoje'], escolhas)
        except Exception as e:
            st.error(f"Erro ao montar a hierarquia: {e}")
            return
    else:
        res = st.session_state.t9_resultado
    tenant = st.session_state.t9_tenant
    st.write("### Resumo")
    st.dataframe(res['resumo'], width='stretch', hide_index=True)

    if not res['avisos'].empty:
        st.write(f"### ⚠️ Avisos ({len(res['avisos'])})")
        st.caption("Confira antes de importar: colaboradores não encontrados, vínculos sem empresa, filial ou "
                   "área pai, códigos que ganharam sufixo etc.")
        st.dataframe(res['avisos'], width='stretch', hide_index=True)

    st.write(f"### 🌳 Nova hierarquia ({len(res['arvore'])} áreas)")
    st.caption("Clique em uma área para abrir as de baixo e em 👥 para ver os funcionários dela. O número azul mostra "
               "os funcionários da área e das áreas abaixo dela. Dá para buscar por área ou por funcionário.")
    pagina = html_arvore(res['arvore_nos'])
    if hasattr(st, 'iframe'):  # Streamlit novo (components.v1.html está sendo descontinuado)
        st.iframe(pagina, height=620)
    else:
        components.html(pagina, height=620, scrolling=True)

    qtd_func = len({cod for n in res['arvore_nos'].values() for _, cod in n['pessoas']})
    subtitulo = (f"{len(res['arvore'])} áreas · {qtd_func} funcionários · gerado em "
                 f"{date.today().strftime('%d/%m/%Y')}")
    c1, c2 = st.columns([1, 2])
    com_codigos = c2.checkbox("Incluir códigos de área e de funcionário no arquivo", value=False, key="codigos_html_t9")
    c1.download_button("📥 Baixar árvore para o cliente (HTML)",
                       data=html_arvore(res['arvore_nos'], titulo=f"Hierarquia de áreas · {tenant}",
                                        subtitulo=subtitulo, interno=com_codigos).encode('utf-8'),
                       file_name=f"{tenant}_hierarquia_areas.html", mime="text/html", key="down_t9_html")
    st.caption("O arquivo abre em qualquer navegador, sem internet e sem login. Ele mostra só nomes "
               "(sem os códigos, a menos que você marque a opção ao lado).")
    with st.expander("Ver a hierarquia em tabela"):
        st.caption("Áreas com situação 'Já existe' são reaproveitadas: não são criadas de novo, só a área pai "
                   "delas é atualizada (veja o arquivo 3).")
        st.dataframe(res['arvore'], width='stretch', hide_index=True)

    if 'identificacao' in res:
        with st.expander(f"🔎 Identificação dos colaboradores da planilha ({len(res['identificacao'])})"):
            st.dataframe(res['identificacao'], width='stretch', hide_index=True)

    st.write(f"### 🔁 De → para dos vínculos ({len(res['mapa'])})")
    st.dataframe(res['mapa'], width='stretch', hide_index=True)

    st.markdown("### 📥 Arquivos de importação (suba nesta ordem)")
    arquivos = [
        ('areas', "1. Áreas (instâncias)", "areas"),
        ('registros', "2. Registros de área", "registros_area"),
        ('pais', "3. Áreas pai", "areas_pai"),
        ('funcionarios', "4. Áreas dos funcionários", "areas_funcionarios"),
    ]
    cols = st.columns(len(arquivos))
    for col, (chave, titulo, nome) in zip(cols, arquivos):
        df = res[chave]
        col.metric(titulo, len(df))
        col.download_button("📥 Baixar (CSV)", data=df.to_csv(index=False, sep=',', encoding='utf-8-sig'),
                            file_name=f"{tenant}_{nome}.csv", mime="text/csv",
                            key=f"down_t9_{chave}", disabled=df.empty)
    st.caption("No arquivo 4, as linhas com `id` preenchido atualizam um vínculo que já existe; "
               "as linhas com `id` vazio criam um vínculo novo.")

    st.markdown("---")
    planilhas = {
        'Resumo': res['resumo'],
        '1 Áreas': res['areas'],
        '2 Registros de área': res['registros'],
        '3 Áreas pai': res['pais_conf'],
        '4 Áreas dos funcionários': res['funcionarios_conf'],
        'Nova hierarquia': res['arvore'],
        'De para dos vínculos': res['mapa'],
    }
    if 'identificacao' in res:
        planilhas['Identificação'] = res['identificacao']
    if not res['avisos'].empty:
        planilhas['Avisos'] = res['avisos']
    st.download_button("📥 Baixar Relatório Completo (Excel)", data=gerar_excel_multi_abas(planilhas),
                       file_name=f"{tenant}_hierarquia_areas.xlsx", mime=MIME_EXCEL, key="down_t9_completo")
