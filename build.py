"""Gera dados.json (criptografado) a partir das planilhas de metas, um mês por planilha.

Uso:  PAINEL_SENHA='...' python3 build.py "META NOVEMBRO.xlsx" "META DEZEMBRO.xlsx" ...

Lê a aba Lançamentos (meta, faturado e a faturar por consultor, nas linhas
Medicamentos e Vetfós) e os dias úteis da fórmula de projeção da aba
Resumo Geral. O resultado é criptografado com a senha (AES-GCM, chave
derivada por PBKDF2-SHA256), e só a página com a senha consegue ler.
"""
import base64, csv, datetime, json, os, re, sys

import openpyxl
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

ITER = 250_000
MESES = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ']
NOMES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']


def ler_planilha(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    wf = openpyxl.load_workbook(caminho)  # fórmulas, para ler os dias úteis
    ws = wb['Lançamentos']
    num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0
    consultores = []
    for r in range(7, ws.max_row + 1):
        nome = ws.cell(r, 1).value
        if not nome or str(nome).strip().upper() == 'TOTAL EMPRESA':
            continue
        g = lambda c: num(ws.cell(r, c).value)
        consultores.append({
            'consultor': str(nome).strip(),
            'meta_med': g(3), 'faturado_med': g(4), 'a_faturar_med': g(5),
            'meta_vet': g(8), 'faturado_vet': g(9), 'a_faturar_vet': g(10),
        })
    if not consultores:
        raise SystemExit('Nenhum consultor encontrado na aba Lançamentos.')
    # A projeção da planilha é =TOTAL/decorridos*mes (Resumo Geral!L11)
    m = re.search(r'/(\d+)\*(\d+)', str(wf['Resumo Geral']['L11'].value or ''))
    decorridos, mes = (int(m.group(1)), int(m.group(2))) if m else (None, None)
    if not m:  # planilha com o bloco CALENDÁRIO (AUTOMÁTICO): dias em Resumo Geral!O10 (mês) e O12 (projeção)
        rg = wb['Resumo Geral']
        if isinstance(rg['O10'].value, (int, float)) and isinstance(rg['O12'].value, (int, float)):
            mes, decorridos = int(rg['O10'].value), int(rg['O12'].value)
    # Último dia de trabalho do mês (Resumo Geral!O15; vazio = fim do mês), ex.: férias coletivas
    u = wb['Resumo Geral']['O15'].value
    ultimo_dia = u.date().isoformat() if isinstance(u, datetime.datetime) else (u.isoformat() if isinstance(u, datetime.date) else None)
    rot = str(wb['Resumo Geral']['F8'].value or '')
    dm = re.search(r'(\d{1,2}/\d{1,2})', rot)
    meta_ate = dm.group(1) if dm else None
    v = wb['Resumo Geral']['F11'].value  # META ATÉ <data> do TOTAL EMPRESA, como a planilha calcula
    meta_ate_valor = float(v) if isinstance(v, (int, float)) else None
    periodo = str(ws['B3'].value or '').strip().upper()
    pm = re.match(r'([A-ZÇ]{3})\.?\s*(\d{2,4})$', periodo)
    if not pm or pm.group(1) not in MESES:
        raise SystemExit(f'{os.path.basename(caminho)}: período inválido na célula B3 da aba Lançamentos ({periodo!r}); use por exemplo DEZ.26')
    mi = MESES.index(pm.group(1)); ano = int(pm.group(2)); ano += 2000 if ano < 100 else 0
    diaria = None
    if 'Diaria' in wb.sheetnames:
        # A aba pode ter vários blocos (um por semana), cada um com a sua linha de datas.
        wd = wb['Diaria']
        cab = {}            # coluna -> data (do bloco atual)
        por_consultor = {}  # nome -> {data: valor}
        ordem = []
        todas = set()
        for r in range(1, wd.max_row + 1):
            datas_linha = {c: wd.cell(r, c).value.date().isoformat()
                           for c in range(2, wd.max_column + 1)
                           if isinstance(wd.cell(r, c).value, datetime.datetime)}
            if datas_linha:
                cab = datas_linha
                todas.update(datas_linha.values())
                continue
            nome = wd.cell(r, 1).value
            if not cab or not nome or str(nome).strip().upper().startswith('TOTAL'):
                continue
            nome = str(nome).strip()
            if nome not in por_consultor:
                por_consultor[nome] = {}
                ordem.append(nome)
            for c, d in cab.items():
                por_consultor[nome][d] = por_consultor[nome].get(d, 0.0) + num(wd.cell(r, c).value)
        datas = sorted(todas)
        if datas:
            linhas = [{'consultor': n, 'dias': [por_consultor[n].get(d, 0.0) for d in datas]} for n in ordem]
            diaria = {'datas': datas, 'linhas': linhas}
    return {
        'id': f'{ano}-{mi + 1:02d}',
        'nome': f'{NOMES[mi]} {ano}',
        'periodo': periodo,
        'dias_uteis_mes': mes,
        'dias_uteis_decorridos': decorridos,
        'consultores': consultores,
        'diaria': diaria,
        'meta_ate_data': meta_ate,
        'meta_ate_valor': meta_ate_valor,
        'ultimo_dia': ultimo_dia,
        'arquivo': os.path.basename(caminho),
    }


# Nome do vendedor no BI (VW_BI_DASHCOMERCIAL) -> nome da linha na aba Lançamentos
MAPA_BI = {
    'TULIO - GERENTE COMERCIAL': 'Tulio',
    'CLECIA - AGRESTE': 'Clecia',
    'JOELSON - SERTAO/ALTO': 'Joelson',
    'ORLANDO - MATA NORTE': 'Orlando',
    'LUCIANA - ASSIST. VENDAS': 'Luciana',
    'ESCRITORIO': 'Escritório',
    'CHATBOT - LUCIANA': 'Luciana - ChatBot',
}


def aplicar_faturado_bi(mes, caminho_csv):
    """Troca o faturado da planilha pelo do BI (faturado_bi.csv, gerado pelo Power Automate).

    O CSV traz, para o mês corrente, uma linha por vendedor com MEDICAMENTOS e VETFOS.
    Consultores mapeados que não aparecem no CSV ficam com faturado zero; os não
    mapeados (rotas sem vendedor no BI) mantêm o valor da planilha.
    """
    with open(caminho_csv, newline='', encoding='utf-8-sig') as f:
        linhas = list(csv.reader(f))
    if len(linhas) < 2:
        print('faturado_bi.csv sem linhas; mantendo o faturado da planilha.')
        return False
    cab = [re.sub(r'.*\[(.*)\]$', r'\1', c).strip().upper() for c in linhas[0]]
    iv, im, it = cab.index('NOME_VENDEDOR'), cab.index('MEDICAMENTOS'), cab.index('VETFOS')
    n = lambda v: float(v) if v not in (None, '') else 0.0
    import unicodedata
    sem_acento = lambda t: ''.join(ch for ch in unicodedata.normalize('NFD', t) if unicodedata.category(ch) != 'Mn').upper().strip()
    da_planilha = {sem_acento(c['consultor']): c['consultor'] for c in mes['consultores']}
    bi = {}
    for l in linhas[1:]:
        if not l or not l[iv].strip():
            continue
        nome = MAPA_BI.get(l[iv].strip().upper())
        if not nome:  # ex.: "OLIMPIO - DIRETOR" -> linha "Olimpio" da planilha
            nome = da_planilha.get(sem_acento(l[iv].split(' - ')[0]))
        if not nome:
            nome = l[iv].strip().title()
            print(f'AVISO: vendedor do BI sem linha na planilha: {l[iv]!r} (incluído como linha nova)')
        med, vet = bi.get(nome, (0.0, 0.0))
        bi[nome] = (med + n(l[im]), vet + n(l[it]))
    por_nome = {c['consultor']: c for c in mes['consultores']}
    for nome in set(MAPA_BI.values()) | set(bi):
        if nome in por_nome:
            por_nome[nome]['faturado_med'], por_nome[nome]['faturado_vet'] = bi.get(nome, (0.0, 0.0))
    for nome, (med, vet) in bi.items():
        if nome not in por_nome:
            mes['consultores'].append({'consultor': nome, 'meta_med': 0.0, 'faturado_med': med, 'a_faturar_med': 0.0,
                                       'meta_vet': 0.0, 'faturado_vet': vet, 'a_faturar_vet': 0.0})
    mes['faturado_fonte'] = 'BI'
    tm = sum(v[0] for v in bi.values()); tv = sum(v[1] for v in bi.values())
    print(f"Faturado do BI aplicado em {mes['periodo']}: Medicamentos {tm:,.2f} | Vetfós {tv:,.2f}")
    return True


# Dias que não contam como úteis, além de sábado e domingo (mês, dia).
# 31/12 não é feriado oficial, mas a Agroneto não conta (pedido do usuário).
FERIADOS = {(1, 1), (4, 21), (5, 1), (9, 7), (10, 12), (11, 2), (11, 15), (11, 20), (12, 25), (12, 31)}


def dia_util(d):
    return d.weekday() < 5 and (d.month, d.day) not in FERIADOS


def aplicar_dias_auto(mes, agora):
    """Calcula os dias pela data/hora (Fortaleza), na regra do usuário:
    meta até = dias úteis até hoje; projeção = até ontem, ou até hoje a partir das 18h;
    diária = dias do mês − dias da projeção (a página calcula)."""
    ano, mi = map(int, mes['id'].split('-'))
    hoje = agora.date()
    dias = [datetime.date(ano, mi, n) for n in range(1, 32) if _valida(ano, mi, n)]
    uteis = [d for d in dias if dia_util(d)]
    if mes.get('ultimo_dia'):  # mês encerrado antes do fim (ex.: férias a partir do dia seguinte)
        ult = datetime.date.fromisoformat(mes['ultimo_dia'])
        uteis = [d for d in uteis if d <= ult]
    total = len(uteis) or 1
    if mes['dias_uteis_mes'] and mes['dias_uteis_mes'] != total:
        print(f"AVISO: a planilha (cache) usa {mes['dias_uteis_mes']} dias úteis no mês; o calendário dá {total}. Vale o calendário.")
    mes['dias_uteis_mes'] = total
    ate_meta = [d for d in uteis if d <= hoje]
    corte = hoje if agora.hour >= 18 else hoje - datetime.timedelta(days=1)
    proj = len([d for d in uteis if d <= corte])
    meta = sum(c['meta_med'] + c['meta_vet'] for c in mes['consultores'])
    mes['dias_uteis_decorridos'] = max(min(proj, total), 1)
    if ate_meta:
        mes['meta_ate_data'] = ate_meta[-1].strftime('%d/%m')
        mes['meta_ate_valor'] = meta / total * min(len(ate_meta), total)
    mes['dias_fonte'] = 'auto'
    print(f"Dias automáticos ({agora:%d/%m %H:%M}): meta até {mes.get('meta_ate_data')} = {len(ate_meta)} dias, "
          f"projeção {mes['dias_uteis_decorridos']}, restam {max(total - mes['dias_uteis_decorridos'], 0)} de {total}")


def _valida(a, m, d):
    try:
        datetime.date(a, m, d)
        return True
    except ValueError:
        return False


# Vendedor na Listagem de Pedidos (SIGEC) -> linha da aba Lançamentos / nome na aba Diaria
VEND_PDF = {
    'TULIO': ('Tulio', 'TULIO'), 'CLECIA': ('Clecia', 'CLECIA'), 'JOELSON': ('Joelson', 'JOELSON'),
    'ORLANDO': ('Orlando', 'ORLANDO'), 'LUCIANA': ('Luciana', 'LUCIANA'), 'ESCRITORIO': ('Escritório', 'ESCRITORIO'),
    'CHATBOT': ('Luciana - ChatBot', 'CHATBOT'), 'OLIMPIO': ('Olimpio', 'OLIMPIO'), 'EQUIPE': ('Equipe Agroneto', 'EQUIPE'),
}


def ler_regras():
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'regras_pedidos.json')
    try:
        r = json.load(open(p, encoding='utf-8'))
    except FileNotFoundError:
        r = {}
    return set(map(str, r.get('fora', []))), set(map(str, r.get('entra_mesmo_bloqueado', [])))


def aplicar_pedidos_pdf(mes, caminho_pdf, data_pdf, historico):
    """A faturar (pedidos pendentes, sem situação B) e vendas do dia (pedidos com a data do PDF)."""
    import pedidos as P
    peds, total_pdf = P.ler(caminho_pdf)
    soma_itens = round(sum(p['soma_itens'] for p in peds), 2)
    if not peds or (total_pdf is not None and abs(soma_itens - total_pdf) > 0.5):
        raise SystemExit(f'PDF de pedidos não conferiu: {len(peds)} pedidos, itens {soma_itens:.2f} x total do PDF {total_pdf}')
    fora, entra_b = ler_regras()
    af, n_in, fora_lista = {}, 0, []
    for p in peds:
        # 'F' = já faturado (aparece quando o relatório é puxado com os faturados): nunca entra no a faturar
        if p['ped'] in fora or p['sit'] == 'F' or (p['sit'] == 'B' and p['ped'] not in entra_b):
            fora_lista.append(p); continue
        nome = VEND_PDF.get(p['vend'], (p['vend'].title(), p['vend']))[0]
        a = af.setdefault(nome, [0.0, 0.0]); a[0] += p['med']; a[1] += p['vet']; n_in += 1
    por_nome = {c['consultor']: c for c in mes['consultores']}
    for nome in set(v[0] for v in VEND_PDF.values()) | set(af):
        med, vet = af.get(nome, (0.0, 0.0))
        if nome in por_nome:
            por_nome[nome]['a_faturar_med'], por_nome[nome]['a_faturar_vet'] = round(med, 2), round(vet, 2)
        elif med or vet:
            print(f'AVISO: vendedor do PDF sem linha na planilha: {nome} (incluído como linha nova)')
            mes['consultores'].append({'consultor': nome, 'meta_med': 0.0, 'faturado_med': 0.0, 'a_faturar_med': round(med, 2),
                                       'meta_vet': 0.0, 'faturado_vet': 0.0, 'a_faturar_vet': round(vet, 2)})
    tm = sum(v[0] for v in af.values()); tv = sum(v[1] for v in af.values())
    mes['afaturar_fonte'] = 'PDF'; mes['afaturar_data'] = data_pdf
    # vendas por dia: todos os pedidos (qualquer situação, inclusive B e já faturados), menos os da lista "fora".
    # Se o relatório veio com os faturados (situação F), ele cobre o mês inteiro: refaz todos os dias do mês até a data do PDF.
    # Se veio só com os pendentes, vale apenas para o dia do PDF.
    completo = any(p['sit'] == 'F' for p in peds)
    por_dia = {}
    for p in peds:
        if p['ped'] in fora:
            continue
        d = datetime.datetime.strptime(p['data'], '%d/%m/%Y').date().isoformat()
        if completo:
            if not (d[:7] == data_pdf[:7] and d <= data_pdf):
                continue
        elif d != data_pdf:
            continue
        k = VEND_PDF.get(p['vend'], (None, p['vend']))[1]
        vd = por_dia.setdefault(d, {})
        vd[k] = round(vd.get(k, 0.0) + (p['valor'] if p['valor'] is not None else p['soma_itens']), 2)
    por_dia.setdefault(data_pdf, {})
    if completo:  # dias do mês sem nenhum pedido ficam zerados
        for d in [d for d in historico if d[:7] == data_pdf[:7] and d <= data_pdf and d not in por_dia]:
            por_dia[d] = {}
    historico.update(por_dia)
    vd = por_dia[data_pdf]
    print(f"AFATURAR {data_pdf}: total={tm + tv:.2f} med={tm:.2f} vet={tv:.2f} pedidos={n_in} "
          f"fora={len(fora_lista) - sum(p['sit'] == 'F' for p in fora_lista)} vendas_dia={sum(vd.values()):.2f} "
          f"relatorio={'completo' if completo else 'pendentes'} dias_vendas={len(por_dia)}")


def juntar_historico(mes, historico):
    """Põe as vendas do dia lidas dos PDFs na aba Diaria do painel (o PDF vale mais que o lançamento manual)."""
    datas_mes = sorted(d for d in historico if d.startswith(mes['id']))
    if not datas_mes:
        return
    dd = mes.get('diaria') or {'datas': [], 'linhas': []}
    datas = sorted(set(dd['datas']) | set(datas_mes))
    idx = {d: i for i, d in enumerate(datas)}
    linhas = {l['consultor']: dict(zip(dd['datas'], l['dias'])) for l in dd['linhas']}
    ordem = [l['consultor'] for l in dd['linhas']]
    chave = {str(n).strip().upper().replace('É', 'E'): n for n in ordem}
    for d in datas_mes:
        for k, v in historico[d].items():
            n = chave.get(k)
            if n is None:
                n = k; chave[k] = k; ordem.append(k); linhas[k] = {}
            linhas[n][d] = v
        for k, n in chave.items():  # quem não teve pedido no dia fica com zero
            if k not in historico[d]:
                linhas[n][d] = 0.0
    mes['diaria'] = {'datas': datas, 'linhas': [{'consultor': n, 'dias': [linhas[n].get(d, 0.0) for d in datas]} for n in ordem]}


def descriptografar(env, senha):
    b = base64.b64decode
    chave = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=b(env['salt']), iterations=env['iter']).derive(senha.encode())
    return json.loads(AESGCM(chave).decrypt(b(env['iv']), b(env['ct']), None))


def criptografar(dados, senha):
    salt, iv = os.urandom(16), os.urandom(12)
    chave = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(senha.encode())
    ct = AESGCM(chave).encrypt(iv, json.dumps(dados, ensure_ascii=False).encode(), None)
    b = lambda x: base64.b64encode(x).decode()
    return {'v': 1, 'iter': ITER, 'salt': b(salt), 'iv': b(iv), 'ct': b(ct)}


if __name__ == '__main__':
    senha = os.environ.get('PAINEL_SENHA')
    args = sys.argv[1:]
    def opcao(nome):
        if nome in args:
            i = args.index(nome); v = args[i + 1]; del args[i:i + 2]; return v
        return None
    csv_bi = opcao('--faturado-bi')
    pdf_ped = opcao('--pedidos-pdf')
    data_pdf = opcao('--pedidos-data')  # AAAA-MM-DD (dia em que o PDF foi gerado, fuso de Fortaleza)
    if not senha or not args:
        raise SystemExit('Uso: PAINEL_SENHA=... python3 build.py [--faturado-bi faturado_bi.csv] '
                         '[--pedidos-pdf pedidos.pdf --pedidos-data AAAA-MM-DD] planilha1.xlsx [...]')
    # histórico das vendas do dia lidas dos PDFs: fica dentro do dados.json (criptografado)
    destino = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dados.json')
    historico = {}
    try:
        historico = descriptografar(json.load(open(destino)), senha).get('historico_vendas', {})
    except Exception as ex:
        print(f'AVISO: histórico anterior não lido ({type(ex).__name__}); começa vazio.')
    meses = {}
    for caminho in args:
        m = ler_planilha(caminho)
        if m['id'] in meses:
            raise SystemExit(f"Duas planilhas com o mesmo período {m['periodo']}: {meses[m['id']]['arquivo']} e {m['arquivo']}")
        meses[m['id']] = m
    agora = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-3)))  # Fortaleza
    if os.environ.get('PAINEL_AGORA'):  # só para testes: AAAA-MM-DDTHH:MM
        agora = datetime.datetime.fromisoformat(os.environ['PAINEL_AGORA'])
    mid = f'{agora.year}-{agora.month:02d}'
    if mid in meses:
        if csv_bi:  # o CSV é sempre do mês corrente
            aplicar_faturado_bi(meses[mid], csv_bi)
        aplicar_dias_auto(meses[mid], agora)
    if pdf_ped:
        mp = data_pdf[:7]
        if mp in meses:
            aplicar_pedidos_pdf(meses[mp], pdf_ped, data_pdf, historico)
        else:
            print(f'Sem planilha do mês {mp}; PDF de pedidos não aplicado.')
    for m in meses.values():
        juntar_historico(m, historico)
    if mid not in meses:
        print(f'Sem planilha do mês {mid}; faturado do BI e dias automáticos não aplicados.')
    dados = {
        'gerado_em': datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds'),
        'meses': [meses[k] for k in sorted(meses)],
        'historico_vendas': historico,
    }
    # Compatibilidade: versões antigas da página, ainda guardadas em algum celular,
    # leem os campos do mês direto na raiz. Repete o mês mais recente ali.
    ultimo = dados['meses'][-1]
    for k in ('periodo', 'dias_uteis_mes', 'dias_uteis_decorridos', 'consultores', 'arquivo'):
        dados[k] = ultimo[k]
    with open(destino, 'w') as f:
        json.dump(criptografar(dados, senha), f)
    for m in dados['meses']:
        print(f"{m['periodo']}: {len(m['consultores'])} consultores, "
              f"dias úteis {m['dias_uteis_decorridos']}/{m['dias_uteis_mes']} ({m['arquivo']})")
    c = ultimo['consultores']
    meta = sum(x['meta_med'] + x['meta_vet'] for x in c)
    total = sum(x['faturado_med'] + x['a_faturar_med'] + x['faturado_vet'] + x['a_faturar_vet'] for x in c)
    print(f"RESUMO {ultimo['periodo']}: meta={meta:.2f} total={total:.2f} "
          f"pct={(total / meta * 100 if meta else 0):.1f} falta={max(meta - total, 0):.2f} "
          f"faturado_fonte={ultimo.get('faturado_fonte', 'planilha')} "
          f"afaturar_fonte={ultimo.get('afaturar_fonte', 'planilha')} afaturar_data={ultimo.get('afaturar_data', '')}")
