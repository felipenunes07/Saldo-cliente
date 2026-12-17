"""Arquiva o IN e o OUT de uma planilha "Saldo cliente DD.MM.YY.xlsx" no Historico.xlsx.

Anexa direto no XML das abas HISTORICO (IN) e Hist Out (OUT). Nunca reescreve o arquivo com openpyxl.
Os outros componentes do .xlsx ficam identicos byte a byte.

Uso:
  python arquivar_historico.py "<...\\DD.MM\\Saldo  cliente DD.MM.YY.xlsx>" "<...\\2026\\Historico.xlsx>"            # grava
  python arquivar_historico.py "<origem>" "<Historico.xlsx>" --dry-run                                               # so mostra
  python arquivar_historico.py "<origem>" "<Historico.xlsx>" --aceitar-repetidos                                     # grava mesmo com linha repetida

Codigo de saida: 0 = arquivou (ou origem vazia), 2 = este dia ja estava arquivado (nada gravado), 1 = parou com erro.

O que faz, nesta ordem:
  1. recusa se o Historico ou a origem estiverem abertos no Excel (~$)
  2. guarda por chave exata, no IN e no OUT: tudo ja estava = dia ja arquivado (sai com 2);
     so uma parte ja estava = PARA e mostra as linhas (use --aceitar-repetidos se forem movimentos de verdade).
     Excecao: ate 3 linhas repetidas no IN, e no maximo 1% delas, passam com AVISO na tela (lancamento
     atrasado digitado no dia seguinte). No OUT a tolerancia e zero.
  3. monta as linhas novas com os MESMOS estilos das ultimas linhas de dados de cada aba (nunca indice fixo)
  4. confere: linhas antigas identicas, numeracao crescente sem duplicata, zip integro
  5. backup em <ano>\\_bkp, troca o arquivo e confere o MD5 no disco
"""
import datetime
import hashlib
import html
import os
import re
import shutil
import sys
import zipfile

EPOCH = datetime.datetime(1899, 12, 30)


def serial(v):
    if isinstance(v, datetime.datetime):
        return (v - EPOCH).total_seconds() / 86400
    if isinstance(v, datetime.date):
        return (datetime.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, datetime.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    return v


def txt(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _num(x):
    x = serial(x)
    if isinstance(x, bool):
        return txt(x)
    return round(float(x), 7) if isinstance(x, (int, float)) else (txt(x) if x is not None else None)


def _str(x):
    return txt(x) if x is not None else None


def chave_in(cliente, data, hora, banco, valor):
    return (_str(cliente), _num(data), _num(hora), _str(banco), _num(valor))


def chave_out(data, cliente, valor, status, motivo):
    return (_num(data), _str(cliente), _num(valor), _str(status), _str(motivo))


# Tolerancia de linha repetida no IN. O IN acumula varias datas e a usuaria digita
# lancamentos atrasados no dia seguinte, entao uma colisao isolada e movimento de
# verdade, nao lote repetido (medido em 08/12/2026: 1 linha em 1.034). Acima disso
# e um lote arquivado de novo e precisa parar. No OUT a tolerancia e ZERO: sao poucas
# linhas, de valor alto, e repetida ali e erro provavel.
TOLERA_IN_ABS = 3
TOLERA_IN_FRAC = 0.01


def decidir(n_in, dup_in, n_out, dup_out):
    if n_in + n_out == 0:
        return "vazio"
    if dup_in == n_in and dup_out == n_out:
        return "ja_arquivado"
    if dup_out:
        return "parcial"
    if dup_in:
        if dup_in <= TOLERA_IN_ABS and dup_in <= n_in * TOLERA_IN_FRAC:
            return "arquivar_com_aviso"
        return "parcial"
    return "arquivar"


def md5(path):
    with open(path, "rb") as f:
        return hashlib.md5(f.read()).hexdigest()


def lock_path(path):
    d, n = os.path.split(path)
    return os.path.join(d, "~$" + n)


def ler_origem(src):
    import openpyxl.reader.drawings as _drawings
    import openpyxl.reader.excel as _excel

    original = _drawings.find_images

    def safe(archive, path):
        try:
            return original(archive, path)
        except KeyError:  # a pasta de trabalho tem um desenho quebrado (xl/drawings/NULL)
            return [], []

    _drawings.find_images = safe
    _excel.find_images = safe
    import openpyxl

    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    inn = [r[:5] for r in wb["IN"].iter_rows(min_row=2, max_col=5, values_only=True) if any(v is not None for v in r[:5])]
    # OUT: so linha com CLIENT e OUT; as que so tem a data sao formulario vazio
    outs = [r[:5] for r in wb["OUT"].iter_rows(min_row=2, max_col=5, values_only=True) if r[1] is not None and r[2] is not None]
    wb.close()
    return inn, outs


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    dry = "--dry-run" in sys.argv
    aceitar = "--aceitar-repetidos" in sys.argv
    src, hist = args[0], args[1]
    for p in (src, hist):
        if os.path.exists(lock_path(p)):
            print(f"PARAR: arquivo aberto no Excel, feche antes: {p}")
            sys.exit(1)

    m = re.search(r"(\d{2})\.(\d{2})\.(\d{2})\.xlsx$", src)
    tag = f"{m.group(1)}.{m.group(2)}" if m else os.path.splitext(os.path.basename(src))[0]
    md5_hist_before = md5(hist)
    inn, outs = ler_origem(src)

    z = zipfile.ZipFile(hist)
    wbxml = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")

    def sheet_path(name):
        rid = re.search(r'<sheet name="%s" [^>]*r:id="(rId\d+)"' % re.escape(name), wbxml).group(1)
        tgt = re.search(r'<Relationship [^>]*Id="%s"[^>]*/>' % rid, rels).group(0)
        return "xl/" + re.search(r'Target="([^"]+)"', tgt).group(1).lstrip("/").replace("xl/", "", 1)

    p_in, p_out = sheet_path("HISTORICO"), sheet_path("Hist Out")
    ss = z.read("xl/sharedStrings.xml").decode("utf-8")
    strs = [html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", x, re.S))) for x in re.findall(r"<si>(.*?)</si>", ss, re.S)]
    index = {s: i for i, s in enumerate(strs)}
    added, refs = [], [0]

    def sidx(s):
        refs[0] += 1
        if s not in index:
            index[s] = len(strs) + len(added)
            added.append(s)
        return index[s]

    sh_in = z.read(p_in).decode("utf-8")
    sh_out = z.read(p_out).decode("utf-8")

    def cells_of(row):
        return dict(re.findall(r'<c r="([A-E])\d+"([^>]*/>|[^>]*>.*?</c>)', row, re.S))

    def value(c):
        mm = re.search(r"<v>(.*?)</v>", c, re.S)
        if not mm:
            return None
        raw = mm.group(1)
        if 't="s"' in c:
            return strs[int(raw)]
        if re.search(r't="(str|inlineStr|e|b)"', c):
            return html.unescape(raw)
        try:
            return float(raw)
        except ValueError:
            return html.unescape(raw)

    def style(c):
        mm = re.search(r' s="(\d+)"', c)
        return mm.group(1) if mm else None

    def ler_aba(xml):
        """chaves das linhas com dado e, por coluna, o estilo da ultima linha de dado que tem a celula"""
        chaves, estilos = [], {k: None for k in "ABCDE"}
        for row in re.findall(r"<row [^>]*>(.*?)</row>", xml, re.S):
            cs = cells_of(row)
            vals = [value(cs[k]) if k in cs else None for k in "ABCDE"]
            if any(v is not None for v in vals):
                chaves.append(vals)
                for k in "ABCDE":
                    if k in cs:
                        estilos[k] = style(cs[k])
        return chaves, estilos

    # --- 2. guarda por chave exata, no IN e no OUT, nunca por data
    hist_in, st = ler_aba(sh_in)
    hist_out, so = ler_aba(sh_out)
    exist_in = {chave_in(*v) for v in hist_in}
    exist_out = {chave_out(*v) for v in hist_out}
    rep_in = [r for r in inn if chave_in(*r) in exist_in]
    rep_out = [r for r in outs if chave_out(*r) in exist_out]
    print(f"IN a arquivar: {len(inn)}  (ja na HISTORICO: {len(rep_in)})   OUT a arquivar: {len(outs)}  (ja na Hist Out: {len(rep_out)})")
    decisao = decidir(len(inn), len(rep_in), len(outs), len(rep_out))
    if decisao == "vazio":
        print("Origem sem IN e sem OUT: nada a arquivar.")
        return
    if decisao == "ja_arquivado":
        print("JA ARQUIVADO: todas as linhas deste dia ja estao no Historico. Nada gravado.")
        sys.exit(2)
    if decisao == "arquivar_com_aviso" and not aceitar:
        print(f"AVISO: {len(rep_in)} linha(s) do IN ja estavam no Historico e vao ser gravadas de novo.")
        print("       Dentro da tolerancia (lancamento atrasado digitado no dia seguinte). Confira depois:")
        for r in rep_in:
            print("   ", [txt(serial(v)) if v is not None else "" for v in r])
    if decisao == "parcial" and not aceitar:
        print("PARAR: parte das linhas ja esta no Historico (arquivar de novo duplicaria). Exemplos:")
        for r in (rep_in[:5] + rep_out[:5]):
            print("   ", [txt(serial(v)) if v is not None else "" for v in r])
        print("Se forem movimentos de verdade, rode de novo com --aceitar-repetidos.")
        sys.exit(1)

    # --- 3. estilos das ultimas linhas de dados (o Excel renumera cellXfs quando poda)
    sattr = lambda s: f' s="{s}"' if s else ""
    row_attr_in = re.search(r'<row r="\d+"( [^>]*)>', sh_in).group(1)
    row_attr_in = re.sub(r' (ht|customHeight|customFormat|s)="[^"]*"', "", row_attr_in)

    def cell(ref, s, v):
        if v is None:
            return f'<c r="{ref}"{sattr(s)}/>'
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return f'<c r="{ref}"{sattr(s)}><v>{repr(float(v)) if isinstance(v, float) else v}</v></c>'
        return f'<c r="{ref}"{sattr(s)} t="s"><v>{sidx(txt(v))}</v></c>'

    r = max(int(x) for x in re.findall(r'<row r="(\d+)"', sh_in)) + 1
    first_in, rows_in = r, []
    for a, b, c, d, e in inn:
        vals = [txt(a) if a is not None else None, serial(b), serial(c), txt(d) if d is not None else None, e]
        rows_in.append(f'<row r="{r}"{row_attr_in}>' + "".join(cell(f"{k}{r}", st[k], v) for k, v in zip("ABCDE", vals)) + "</row>")
        r += 1
    last_data_in = r - 1
    for _ in range(2):  # 2 linhas de separacao entre lotes
        rows_in.append(f'<row r="{r}"{row_attr_in}>' + "".join(cell(f"{k}{r}", st[k], None) for k in "ABCDE") + "</row>")
        r += 1
    last_in_row = r - 1

    r = max(int(x) for x in re.findall(r'<row r="(\d+)"', sh_out)) + 1
    first_out, rows_out = r, []
    row_attr_out = re.sub(r' (ht|customHeight|customFormat|s)="[^"]*"', "", re.findall(r'<row r="\d+"( [^>]*)>', sh_out)[-1])
    for a, b, c, d, e in outs:
        bt = txt(b)  # cliente: numero quando e so digito (como a Hist Out ja guarda), texto quando tem letra (116A)
        bval = int(bt) if re.fullmatch(r"-?\d+", bt) else bt
        vals = [serial(a), bval, c, txt(d) if d is not None else None, txt(e) if e is not None else None]
        rows_out.append(f'<row r="{r}"{row_attr_out}>' + "".join(cell(f"{k}{r}", so[k], v) for k, v in zip("ABCDE", vals)) + "</row>")
        r += 1
    last_out_row = r - 1

    new_in = sh_in.replace("</sheetData>", "".join(rows_in) + "</sheetData>", 1)
    new_in = re.sub(r'<dimension ref="A1:([A-Z]+)\d+"/>', lambda mm: f'<dimension ref="A1:{mm.group(1)}{last_in_row}"/>', new_in, 1)
    new_in, n_cf = re.subn(r'sqref="D1:D\d+"', f'sqref="D1:D{last_data_in}"', new_in)  # cores dos bancos
    new_out = sh_out.replace("</sheetData>", "".join(rows_out) + "</sheetData>", 1)
    new_out = re.sub(r'<dimension ref="A1:([A-Z]+)\d+"/>', lambda mm: f'<dimension ref="A1:{mm.group(1)}{last_out_row}"/>', new_out, 1)
    mm = re.search(r'<sst([^>]*) count="(\d+)" uniqueCount="(\d+)">', ss)
    new_ss = ss.replace(mm.group(0), f'<sst{mm.group(1)} count="{int(mm.group(2)) + refs[0]}" uniqueCount="{int(mm.group(3)) + len(added)}">', 1)
    new_ss = new_ss.replace("</sst>", "".join(f"<si><t>{html.escape(s, quote=False)}</t></si>" for s in added) + "</sst>", 1)

    # --- 4. conferencias
    for name, old, new in (("HISTORICO", sh_in, new_in), ("Hist Out", sh_out, new_out)):
        old_rows = re.findall(r"<row .*?</row>", old, re.S)
        assert re.findall(r"<row .*?</row>", new, re.S)[: len(old_rows)] == old_rows, f"{name}: linhas antigas mudaram"
        nums = [int(x) for x in re.findall(r'<row r="(\d+)"', new)]
        assert nums == sorted(set(nums)), f"{name}: numeracao de linha duplicada ou fora de ordem"
    print(f"HISTORICO: linhas {first_in}-{last_data_in} ({last_data_in - first_in + 1}) + 2 separadoras; estilos {st}; regras de cor estendidas: {n_cf}")
    print(f"Hist Out : linhas {first_out}-{last_out_row} ({last_out_row - first_out + 1}); estilos {so}")
    print(f"Soma IN: {sum(r[4] for r in inn if isinstance(r[4], (int, float)))}   Soma OUT: {sum(r[2] for r in outs if isinstance(r[2], (int, float)))}")
    print(f"Strings novas no sharedStrings: {added}")
    if dry:
        print("--dry-run: nada gravado.")
        return

    stamp = datetime.datetime.now().strftime("%Y-%m-%d %H%M%S")
    tmp = os.path.join(os.path.dirname(hist), f"Historico.novo-{stamp}.tmp")
    rep = {p_in: new_in, p_out: new_out, "xl/sharedStrings.xml": new_ss}
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in z.infolist():
            zi = zipfile.ZipInfo(it.filename, it.date_time)  # ZipInfo novo: reusar o antigo da "Bad CRC-32"
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = it.external_attr
            zo.writestr(zi, rep[it.filename].encode("utf-8") if it.filename in rep else z.read(it.filename))
    z.close()
    with zipfile.ZipFile(tmp) as zc, zipfile.ZipFile(hist) as zh:
        assert zc.testzip() is None, "zip novo corrompido"
        same = sum(1 for n in zh.namelist() if n not in rep and zh.read(n) == zc.read(n))
        print(f"Componentes identicos: {same} de {len(zh.namelist())}")

    # --- 5. backup, troca e MD5 no disco
    if os.path.exists(lock_path(hist)) or md5(hist) != md5_hist_before:
        os.remove(tmp)
        print("PARAR: o Historico foi aberto ou mudou durante a montagem. Nada gravado.")
        sys.exit(1)
    bkp_dir = os.path.join(os.path.dirname(hist), "_bkp")
    os.makedirs(bkp_dir, exist_ok=True)
    bkp = os.path.join(bkp_dir, f"Historico {stamp} antes-arquivo-{tag}.xlsx")  # hora no nome: nunca sobrescreve backup
    shutil.copyfile(hist, bkp)  # sem copiar a data: a limpeza dos 10 mais recentes usa a hora do backup
    built = md5(tmp)
    os.replace(tmp, hist)
    assert md5(hist) == built, "o arquivo no disco nao e o que foi montado"
    olds = sorted((os.path.join(bkp_dir, f) for f in os.listdir(bkp_dir) if f.startswith("Historico ")), key=os.path.getmtime)
    for f in olds[:-10]:  # guarda os 10 mais recentes
        os.remove(f)
    print(f"Gravado: {hist} ({os.path.getsize(hist):,} bytes, MD5 {built})")
    print(f"Backup : {bkp}")


if __name__ == "__main__":
    main()
