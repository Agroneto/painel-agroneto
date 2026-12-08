"""Gera dados.json (criptografado) a partir das planilhas de metas, um mês por planilha.

Uso:  PAINEL_SENHA='...' python3 build.py "META NOVEMBRO.xlsx" "META DEZEMBRO.xlsx" ...

Lê a aba Lançamentos (meta, faturado e a faturar por consultor, nas linhas
Medicamentos e Vetfós) e os dias úteis da fórmula de projeção da aba
Resumo Geral. O resultado é criptografado com a senha (AES-GCM, chave
derivada por PBKDF2-SHA256), e só a página com a senha consegue ler.
"""
import base64, datetime, json, os, re, sys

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
        'arquivo': os.path.basename(caminho),
    }


def criptografar(dados, senha):
    salt, iv = os.urandom(16), os.urandom(12)
    chave = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(senha.encode())
    ct = AESGCM(chave).encrypt(iv, json.dumps(dados, ensure_ascii=False).encode(), None)
    b = lambda x: base64.b64encode(x).decode()
    return {'v': 1, 'iter': ITER, 'salt': b(salt), 'iv': b(iv), 'ct': b(ct)}


if __name__ == '__main__':
    senha = os.environ.get('PAINEL_SENHA')
    if not senha or len(sys.argv) < 2:
        raise SystemExit('Uso: PAINEL_SENHA=... python3 build.py planilha1.xlsx [planilha2.xlsx ...]')
    meses = {}
    for caminho in sys.argv[1:]:
        m = ler_planilha(caminho)
        if m['id'] in meses:
            raise SystemExit(f"Duas planilhas com o mesmo período {m['periodo']}: {meses[m['id']]['arquivo']} e {m['arquivo']}")
        meses[m['id']] = m
    dados = {
        'gerado_em': datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds'),
        'meses': [meses[k] for k in sorted(meses)],
    }
    # Compatibilidade: versões antigas da página, ainda guardadas em algum celular,
    # leem os campos do mês direto na raiz. Repete o mês mais recente ali.
    ultimo = dados['meses'][-1]
    for k in ('periodo', 'dias_uteis_mes', 'dias_uteis_decorridos', 'consultores', 'arquivo'):
        dados[k] = ultimo[k]
    destino = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dados.json')
    with open(destino, 'w') as f:
        json.dump(criptografar(dados, senha), f)
    for m in dados['meses']:
        print(f"{m['periodo']}: {len(m['consultores'])} consultores, "
              f"dias úteis {m['dias_uteis_decorridos']}/{m['dias_uteis_mes']} ({m['arquivo']})")
