#!/usr/bin/env python3
"""Gera pedido de documentos ou termo de diligência sobre o modelo tipográfico do perito.

Uso: python3 gerar_documento.py dados.json saida.docx [--modelo base.docx]
Todo o layout (cabeçalho, rodapé, margens, fontes, quadros, alíneas, assinatura) vem do
modelo; o script só clona parágrafos-protótipo e substitui o texto.
"""
import copy, datetime, json, re, sys, zipfile
from pathlib import Path
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
w = lambda t: '{%s}%s' % (W, t)
XS = '{http://www.w3.org/XML/1998/namespace}space'
AQUI = Path(__file__).resolve().parent.parent
MODELO = AQUI / 'modelo' / 'Modelo_de_pedido_de_documentos.docx'
PERITO = {'nome': 'Ivan Nery Seidel', 'crc': 'CRC/RS nº 101.732', 'fone': '(51) 9 8526-4166',
          'email': 'ivanneryseidel.perito@gmail.com'}  # e-mail conforme rodapé do modelo
MESES = 'janeiro fevereiro março abril maio junho julho agosto setembro outubro novembro dezembro'.split()
UN = 'zero um dois três quatro cinco seis sete oito nove dez onze doze treze quatorze quinze dezesseis dezessete dezoito dezenove'.split()
DZ = {2: 'vinte', 3: 'trinta', 4: 'quarenta', 5: 'cinquenta', 6: 'sessenta', 7: 'setenta', 8: 'oitenta', 9: 'noventa'}
PEND = '[A CONFIRMAR]'


def extenso(n):
    if n < 20: return UN[n]
    d, u = divmod(n, 10)
    return DZ[d] + (' e ' + UN[u] if u else '') if n < 100 else str(n)


def prazo_txt(d):
    p = d.get('prazo_dias')
    if p in (None, ''): return None
    return f'{int(p)} ({extenso(int(p))}) dias' if str(p).isdigit() else str(p)


def dativo(s):  # "o Executado" -> "ao Executado"
    for a, b in (('os ', 'aos '), ('as ', 'às '), ('o ', 'ao '), ('a ', 'à ')):
        if s.startswith(a): return b + s[len(a):]
    return 'a ' + s


def contrai(s):  # "o Executado" -> "do Executado"
    for a, b in (('os ', 'dos '), ('as ', 'das '), ('o ', 'do '), ('a ', 'da ')):
        if s.startswith(a): return b + s[len(a):]
    return 'de ' + s


def pontua(itens):
    itens = [re.sub(r'[\s;.,]+$', '', i.strip()) for i in itens if i and i.strip()]
    return [i + (';' if k < len(itens) - 1 else '.') for k, i in enumerate(itens)]


def fmt_item(i):
    """str ou {documento, periodo, quesito} -> texto da alínea (NBC TP 01 (R2), item 23, e)."""
    if isinstance(i, str): return i
    t = re.sub(r'[\s;.,]+$', '', i.get('documento', PEND))
    if i.get('periodo'): t += f" do período de {i['periodo']}"
    if i.get('quesito'): t += f" ({i['quesito']})"
    return t


def data_ext(s):
    if s and not re.fullmatch(r'\d{2}/\d{2}/\d{4}', s): return s  # marcador de campo
    dt = datetime.datetime.strptime(s, '%d/%m/%Y') if s else datetime.date.today()
    return f'{dt.day} de {MESES[dt.month - 1]} de {dt.year}'


# ---------- manipulação XML ----------
def eh_menu(sdt):
    pr = sdt.find(w('sdtPr'))
    return pr is not None and pr.find(w('dropDownList')) is not None


def unwrap_sdt(root, manter_menus=False):
    """Remove controles de conteúdo (vínculos às propriedades do arquivo); com manter_menus,
    preserva os menus suspensos de qualificação das partes."""
    for sdt in list(root.iter(w('sdt'))):
        if manter_menus and eh_menu(sdt): continue
        par, cont = sdt.getparent(), sdt.find(w('sdtContent'))
        i = par.index(sdt)
        for k, ch in enumerate(list(cont) if cont is not None else []):
            par.insert(i + k, ch)
        par.remove(sdt)
    for b in list(root.iter(w('bookmarkStart'), w('bookmarkEnd'))):
        b.getparent().remove(b)


def rprs(p):
    out = []
    for r in p.iter(w('r')):
        if ''.join(t.text or '' for t in r.iter(w('t'))).strip():
            rp = r.find(w('rPr'))
            out.append(copy.deepcopy(rp) if rp is not None else etree.Element(w('rPr')))
    if not out:
        pr = p.find(w('pPr') + '/' + w('rPr'))
        out.append(copy.deepcopy(pr) if pr is not None else etree.Element(w('rPr')))
    return out


def tabs_iniciais(p):
    n = 0
    for el in p.iter(w('t'), w('tab')):
        if el.getparent().tag == w('tabs'): continue
        if el.tag == w('t'):
            if (el.text or '').strip(): break
            continue
        n += 1
    return n


def set_text(p, segs, bold=None, tabs=True):
    """segs: str ou lista de (texto, rPr). Remove runs/campos e grava texto novo,
    preservando as tabulações iniciais do modelo (recuo de primeira linha)."""
    base = rprs(p)
    if isinstance(segs, str): segs = [(segs, base[0])]
    n = tabs_iniciais(p) if tabs else 0
    for el in list(p):
        if el.tag != w('pPr'): p.remove(el)
    if n:
        r = etree.SubElement(p, w('r')); r.append(copy.deepcopy(base[0]))
        for _ in range(n): etree.SubElement(r, w('tab'))
    for txt, rp in segs:
        rp = copy.deepcopy(rp)
        if bold is not None:
            for t in ('b', 'bCs'):
                e = rp.find(w(t))
                if bold and e is None: rp.append(etree.Element(w(t)))
                if not bold and e is not None: rp.remove(e)
        r = etree.SubElement(p, w('r')); r.append(rp)
        t = etree.SubElement(r, w('t')); t.text = txt; t.set(XS, 'preserve')
    return p


def set_jc(p, val):
    ppr = p.find(w('pPr'))
    jc = ppr.find(w('jc'))
    if jc is None:
        jc = etree.Element(w('jc')); rp = ppr.find(w('rPr'))
        (rp.addprevious(jc) if rp is not None else ppr.append(jc))
    jc.set(w('val'), val)


def set_num(p, num_id):
    n = p.find('.//' + w('numId')); n.set(w('val'), str(num_id))


def cell_text(tc, txt):
    ps = tc.findall(w('p'))
    for extra in ps[1:]: tc.remove(extra)
    set_text(ps[0], txt)


# ---------- geração ----------
def gerar(d, saida, modelo=MODELO):
    tipo = d.get('tipo', 'pedido')
    assert tipo in ('pedido', 'termo'), 'tipo deve ser "pedido" ou "termo"'
    z = zipfile.ZipFile(modelo)
    files = {n: z.read(n) for n in z.namelist()}
    doc = etree.fromstring(files['word/document.xml'])
    unwrap_sdt(doc, manter_menus=True)
    body = doc.find(w('body')); ch = list(body)
    P = lambda k: copy.deepcopy(ch[k])
    pend = []

    def v(chave, rotulo=None):
        x = d.get(chave)
        if x in (None, '', []):
            pend.append(rotulo or chave); return PEND
        return x

    # numeração: uma lista nova (a, b, c...) por grupo de documentos
    num = etree.fromstring(files['word/numbering.xml'])
    abs_id = num.find(f'.//{w("num")}[@{w("numId")}="4"]/{w("abstractNumId")}').get(w('val'))
    next_id = [max(int(n.get(w('numId'))) for n in num.findall(w('num'))) + 1]

    def nova_lista():
        n = etree.SubElement(num, w('num')); n.set(w('numId'), str(next_id[0]))
        etree.SubElement(n, w('abstractNumId')).set(w('val'), abs_id)
        o = etree.SubElement(n, w('lvlOverride')); o.set(w('ilvl'), '0')
        etree.SubElement(o, w('startOverride')).set(w('val'), '1')
        next_id[0] += 1; return next_id[0] - 1

    out = []
    # 1. Endereçamento / identificação do diligenciado (NBC TP 01 (R2), item 23, a)
    t0 = P(0); p0 = t0.find('.//' + w('p'))
    if tipo == 'pedido':
        linhas = [d.get('enderecamento') or f"Douto Juízo de Direito da {v('juizo')}"]
    else:
        linhas = d.get('destinatarios') or [f"{'À' if g else 'Ao'} {p['rotulo'].rstrip(':')} – {p['nome']}"
                                            for p, g in ((p, p['rotulo'].rstrip(':')[-1] == 'a') for p in d.get('partes', []))]
        linhas = linhas or [v('destinatarios')]
    set_text(p0, linhas[0])
    for ln in linhas[1:]:
        q = set_text(copy.deepcopy(p0), ln); p0.getparent().append(q)
    out += [t0, P(1), P(2), P(3), P(4)]

    # 2. Quadro Processo/Ação/(Juízo)/partes — partes 1 e 2 com menu de qualificação do modelo
    t5 = P(5); trs = t5.findall(w('tr'))
    tcs_ = lambda tr: tr.findall('.//' + w('tc'))
    cell_text(tcs_(trs[0])[1], v('processo'))
    linha_simples = copy.deepcopy(trs[1])            # "Ação:" (sem menu)
    linhas_menu = [tr for tr in trs if tr.find('.//' + w('dropDownList')) is not None]
    for tr in trs[1:]: t5.remove(tr)

    def linha(rot, nome, base):
        tr = copy.deepcopy(base); c = tcs_(tr)
        menu = tr.find('.//' + w('dropDownList'))
        if menu is not None and not any(li.get(w('value')) == rot for li in menu.findall(w('listItem'))):
            li = etree.SubElement(menu, w('listItem')); li.set(w('displayText'), rot); li.set(w('value'), rot)
        cell_text(c[0], rot); cell_text(c[1], nome); t5.append(tr)

    linha('Ação:', v('acao', 'acao (classe da ação)'), linha_simples)
    if tipo == 'termo':
        linha('Juízo:', v('juizo'), linha_simples)
    if not d.get('partes'): pend.append('partes')
    for k, pt in enumerate(d.get('partes') or [{'rotulo': PEND, 'nome': PEND}]):
        linha(pt['rotulo'], pt['nome'], linhas_menu[k] if k < len(linhas_menu) else linha_simples)
    out += [t5, P(6), P(7), P(8)]

    # 3. Título (termo)
    titulo = d.get('titulo') or ('TERMO DE DILIGÊNCIA' + (f" Nº {d['numero']}" if d.get('numero') else '')
                                 if tipo == 'termo' else '')
    if titulo:
        q = P(9); r = rprs(q)[0]; set_text(q, [(titulo, r)], bold=True, tabs=False); set_jc(q, 'center')
        out += [q, P(10)]

    # 4. Qualificação do perito (CPC 156; termo: item 23, c)
    q = P(9); r_nome, r_txt = rprs(q)[0], rprs(q)[-1]
    cnpc = f", Cadastro Nacional de Peritos Contábeis (CNPC) nº {d['cnpc']}" if d.get('cnpc') else ''
    email = d.get('email', PERITO['email'])
    if tipo == 'pedido':
        resto = (f", contador, {PERITO['crc']}{cnpc}, perito nomeado nos autos em epígrafe, nos termos do "
                 'art. 156 do CPC, vem, com o devido respeito e acatamento, à presença de V. Exa., '
                 'expor e requerer o que segue:')
    else:
        resto = (f", contador, {PERITO['crc']}{cnpc}, perito nomeado nos autos em epígrafe, nos termos do "
                 f"art. 156 do CPC, com contato pelo e-mail {email} e pelo telefone {PERITO['fone']}, "
                 'vem, por meio do presente Termo de Diligência, solicitar o que segue:')
    out += [set_text(q, [(PERITO['nome'], r_nome), (resto, r_txt)]), P(10)]

    corpo = []
    # 5. Introdução
    if tipo == 'pedido':
        ta = d.get('termo_anterior')
        if ta:  # NBC TP 01 (R2), itens 22 e 30: não atendimento comunicado a quem nomeou
            corpo.append(
                f"Por meio do Termo de Diligência encaminhado em {ta.get('data', PEND)}"
                f"{' (' + ta['referencia'] + ')' if ta.get('referencia') else ''}, este perito solicitou "
                f"{dativo(v('parte_intimada'))} os documentos abaixo relacionados, com prazo até "
                f"{ta.get('prazo_final', PEND)}, sem atendimento{' integral' if ta.get('parcial') else ''} "
                'até a presente data. O fato é comunicado a V. Exa. nos termos dos itens 22 e 30 da '
                'NBC TP 01 (R2).')
        alvo = d.get('destinatario_tipo', 'parte')
        pz = f", no prazo de {prazo_txt(d)}" if prazo_txt(d) else ', no prazo que V. Exa. fixar'
        if alvo == 'terceiro':
            req = (f"requer que V. Exa. determine a citação de {v('terceiro')} para que exiba{pz}, nos termos "
                   'dos arts. 380, II, 401 e 473, § 3º, do CPC, os seguintes documentos necessários à perícia contábil:')
        elif alvo == 'reparticao':
            req = (f"requer que V. Exa. requisite {v('reparticao')}{pz.replace('no prazo', 'para remessa no prazo')}, "
                   'nos termos dos arts. 438 e 473, § 3º, do CPC, os seguintes documentos necessários à perícia contábil:')
        else:
            req = (f"requer que V. Exa. determine a intimação {contrai(v('parte_intimada'))} para que exiba{pz}, "
                   'nos termos dos arts. 396 e 473, § 3º, do CPC, os seguintes documentos necessários à perícia contábil:')
        corpo.append(('Diante do exposto, ' if ta else
                      'Visando ao cumprimento do encargo pericial para o qual este perito foi nomeado, ') + req)
        grupos = [{'titulo': '', 'documentos': d.get('documentos') or [v('documentos')]}]
    else:
        reun = f", conforme deliberado na reunião técnica realizada em {d['reuniao_tecnica']}," if d.get('reuniao_tecnica') else ''
        corpo.append('Para a realização da prova pericial contábil deferida e a resposta aos quesitos formulados, '
                     'com fundamento no art. 473, § 3º, do CPC e em conformidade com a NBC TP 01 (R2) e a '
                     f'NBC PP 01 (R2), solicita-se{reun} a exibição dos livros, documentos e informações abaixo '
                     'discriminados, vinculados ao objeto da perícia:')
        grupos = d.get('grupos') or [{'titulo': PEND, 'documentos': [v('grupos')]}]
    for c in corpo[:-1]: out += [set_text(P(11), c), P(12)]
    out += [set_text(P(11), corpo[-1]), P(12)]

    # 6. Documentos (item 23, e: discriminação, período e quesito; alíneas por grupo)
    for g in grupos:
        if g.get('titulo'):
            out += [set_text(P(11), g['titulo'], bold=True, tabs=False), P(12)]
        nid = nova_lista()
        for k, item in enumerate(pontua([fmt_item(i) for i in g['documentos']])):
            it = set_text(P(14), item); set_num(it, nid)
            out += ([P(12)] if k else []) + [it]
        out.append(P(12))

    # 7. Parágrafos finais
    finais = list(d.get('paragrafos_extras', []))
    if tipo == 'pedido':
        if d.get('prorrogacao'):
            finais.append('Requer, ainda, a prorrogação do prazo para entrega do laudo pericial, nos termos do '
                          'art. 476 do CPC, em razão da pendência dos documentos acima relacionados, '
                          'indispensáveis à conclusão dos exames.')
    else:
        if d.get('prazo_data'):
            quando = f"até {d['prazo_data']}" + (f", às {d['prazo_hora']}" if d.get('prazo_hora') else '')
        else:
            quando = (f"no prazo de {prazo_txt(d)}, contado do recebimento deste termo" if prazo_txt(d)
                      else v('prazo_dias', 'prazo_dias ou prazo_data'))
        forma = d.get('forma') or (f'por meio eletrônico, para o e-mail {email}, ou mediante juntada aos autos'
                                   + (f", ou ainda no endereço {d['local']}" if d.get('local') else ''))
        finais += [  # item 23, f
            f'Os elementos solicitados deverão ser apresentados {quando}, {forma}, '
            'solicitando-se que o envio seja comunicado a este perito.',
            'Caso se mostrem necessários outros documentos ou informações no curso dos exames, estes serão '
            'solicitados em complemento ao presente termo. Eventuais dúvidas poderão ser esclarecidas '
            'diretamente com este perito, pelos contatos acima indicados.',
            'Na hipótese de recusa ou de não atendimento da solicitação no prazo assinalado, o fato será '
            'comunicado ao Juízo, com a respectiva comprovação, nos termos dos itens 22 e 30 da NBC TP 01 (R2).']
        if d.get('ciencia_assistentes', True):
            finais.append('Os assistentes técnicos indicados pelas partes ficam cientificados da presente '
                          'diligência e terão acesso aos elementos apresentados, nos termos do art. 466, § 2º, '
                          'do CPC e do item 25 da NBC TP 01 (R2).')
    for f in finais:
        out += [set_text(P(11), f), P(12)]

    # 8. Fecho, local/data e assinatura (item 23, g: nome, CRC, CNPC se houver, categoria)
    out += [P(17)]
    if tipo == 'pedido':
        out += [set_text(P(19), 'Nestes Termos,'), set_text(P(20), 'Pede e aguarda deferimento.')]
    else:
        out += [set_text(P(19), 'Atenciosamente,')]
    ass = P(27)
    if d.get('cnpc'):
        crc_p = [p for p in ass.iter(w('p')) if 'CRC' in ''.join(p.itertext())][0]
        crc_p.addnext(set_text(copy.deepcopy(crc_p), f"CNPC nº {d['cnpc']}"))
    out += [P(21), P(22), set_text(P(23), f"     {v('cidade')}, {data_ext(d.get('data'))}"),  # 7 tabs + 5 espaços, como no modelo
            P(24), P(25), P(26), ass, P(28), P(29)]

    for el in ch:
        if el.tag != w('sectPr'): body.remove(el)
    sect = body.find(w('sectPr'))
    for el in out: sect.addprevious(el)

    # 9. Metadados sem dados de outro processo
    core = files['docProps/core.xml'].decode()
    core = re.sub(r'<dc:title>.*?</dc:title>', f"<dc:title>{d.get('processo', '')}</dc:title>", core)
    core = re.sub(r'<dc:creator>.*?</dc:creator>', f"<dc:creator>{PERITO['nome']}</dc:creator>", core)
    app = files['docProps/app.xml'].decode()
    app = re.sub(r'<Manager>.*?</Manager>', '<Manager></Manager>', app)
    app = re.sub(r'<Company>.*?</Company>', f"<Company>{d.get('cidade', '')}</Company>", app)
    files.update({'word/document.xml': etree.tostring(doc, xml_declaration=True, encoding='UTF-8', standalone=True),
                  'word/numbering.xml': etree.tostring(num, xml_declaration=True, encoding='UTF-8', standalone=True),
                  'docProps/core.xml': core.encode(), 'docProps/app.xml': app.encode()})
    with zipfile.ZipFile(saida, 'w', zipfile.ZIP_DEFLATED) as zo:
        for n in z.namelist(): zo.writestr(n, files[n])
    texto = ''.join(doc.itertext())  # campos do modelo não substituídos
    pend += [m for m in re.findall(r'\[[^\]]{2,120}\]', texto) if m != PEND]
    return sorted(set(pend))


if __name__ == '__main__':
    a = sys.argv[1:]
    if len(a) < 2: sys.exit(__doc__)
    mod = Path(a[a.index('--modelo') + 1]) if '--modelo' in a else MODELO
    pend = gerar(json.load(open(a[0], encoding='utf-8')), a[1], mod)
    print('OK', a[1]); print('PENDÊNCIAS: ' + ', '.join(pend) if pend else 'Sem pendências.')
