"""Gera dados.json (criptografado) a partir da planilha de metas.

Uso:  PAINEL_SENHA='...' python3 build.py "caminho/META NOVEMBRO.xlsx"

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
    return {
        'periodo': str(ws['B3'].value or ''),
        'dias_uteis_mes': mes,
        'dias_uteis_decorridos': decorridos,
        'consultores': consultores,
        'arquivo': os.path.basename(caminho),
        'gerado_em': datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds'),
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
        raise SystemExit('Uso: PAINEL_SENHA=... python3 build.py planilha.xlsx')
    dados = ler_planilha(sys.argv[1])
    destino = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dados.json')
    with open(destino, 'w') as f:
        json.dump(criptografar(dados, senha), f)
    print(f"{dados['periodo']}: {len(dados['consultores'])} consultores, "
          f"dias úteis {dados['dias_uteis_decorridos']}/{dados['dias_uteis_mes']}")
