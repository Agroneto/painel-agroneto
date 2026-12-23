"""Lê a Listagem de Pedidos (PDF do sistema) e soma por vendedor e linha (Medicamentos / Vetfós)."""
import re, sys, json
import pdfplumber
num = lambda s: float(s.replace('.', '').replace(',', '.'))
N = r'(-?[\d.]+,\d+)'
NI = r'(-?[\d.]+(?:,\d+)?)'  # preço unitário às vezes vem sem decimais (ex.: "38")
def ler(caminho):
    txt = ''
    with pdfplumber.open(caminho) as pdf:
        for pg in pdf.pages: txt += (pg.extract_text() or '') + '\n'
    peds, cur, total_pdf = [], None, None
    for l in txt.splitlines():
        m = re.match(r'^(\d{4,})\s+0\s+([A-Z])?\s*(\d\d/\d\d/\d{4})\s+Venda\s+(.*)$', l)
        if m:
            rest = m.group(4)
            vm = re.search(r'\b([A-Z]{4,})\s*-?\s*(BOLETO|A VISTA|PIX|DINHEIRO|CARTAO|DEPOSITO|CARTEIRA)', rest)
            cli = re.split(r'\s?\d{3,6}\s+[A-Z]{4,}\s*-?\s*(BOLETO|A VISTA|CARTEIRA)', rest)[0].strip()
            cur = {'ped': m.group(1), 'sit': m.group(2), 'data': m.group(3), 'vend': vm.group(1) if vm else '?',
                   'cliente': cli, 'itens': [], 'valor': None}
            peds.append(cur); continue
        m = re.match(r'^Totais\s*:\s*([\d.]+,\d\d)', l)
        if m: total_pdf = num(m.group(1)); continue
        if cur is None: continue
        if re.match(r'^[A-Z]$', l.strip()) and not cur.get('sit'):
            cur['sit'] = l.strip(); continue
        m = re.match(r'^([\d.]+,\d\d)\s+([\d.]+,\d\d)\s+([\d.]+,\d\d)\s+Peso', l)
        if m: cur['valor'] = num(m.group(3)); continue
        m = re.match(r'^(\d{4})\s*(\D.*?)\s+' + r'\s+'.join([N, N, N, NI, N, N, N, N]) + r'\s*$', l)
        if m: cur['itens'].append({'cod': m.group(1), 'desc': m.group(2).strip(), 'total': num(m.group(7))})
    for p in peds:
        p['vet'] = round(sum(i['total'] for i in p['itens'] if i['desc'].upper().startswith('VETFOS')), 2)
        p['soma_itens'] = round(sum(i['total'] for i in p['itens']), 2)
        p['med'] = round(p['soma_itens'] - p['vet'], 2)
    return peds, total_pdf
if __name__ == '__main__':
    peds, tot = ler(sys.argv[1])
    json.dump({'pedidos': peds, 'total_pdf': tot}, sys.stdout, ensure_ascii=False, indent=1)
