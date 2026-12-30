"""Controlador de jogos da Mega-Sena, baseado no controlador da Lotofacil.

Use um arquivo ``Mega-Sena.xlsx`` com as colunas Concurso, Data do Sorteio
e Bola 01 ... Bola 06. O programa cria/atualiza ``Controle_Mega_Sena.xlsx``.
"""

from contextlib import closing, contextmanager
from datetime import date, datetime
from hashlib import sha256
from pathlib import Path
from random import sample
from shutil import copyfile
from tempfile import NamedTemporaryFile
from unicodedata import normalize
from uuid import uuid4
import os
import re

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PASTA = Path.cwd()
FONTE = PASTA / "Mega-Sena.xlsx"
CONTROLE = PASTA / "Controle_Mega_Sena.xlsx"
TOTAL = 4
QUANTIDADE = 6
UNIVERSO = 60
DESCARTAR = 4                 # quadra ou melhor
MAX_HISTORICO = 3             # novos jogos nunca fizeram quadra no historico
MAX_TENTATIVAS = 500000
ABAS = ["Jogos ativos", "Jogos descartados"]
ABA_HIST = "Historico de resultados"
CAMPOS_HIST = ["ID", "Concurso", "Data do sorteio", "Acertos"]
CAMPOS = ["ID", "Dezenas", "Criado apos", "Concurso", "Data do sorteio", "Acertos", "Situacao"]


def chave(valor):
    return "".join(c for c in normalize("NFKD", str(valor).lower()) if c.isalnum())


def inteiro(valor):
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    if isinstance(valor, bool) or not str(valor).strip().isdecimal():
        raise ValueError(f"Esperava um numero inteiro. Recebi {valor!r}.")
    return int(valor)


def mascara(valores):
    valores = list(map(inteiro, valores))
    nums = set(valores)
    if len(valores) != QUANTIDADE or len(nums) != QUANTIDADE or min(nums) < 1 or max(nums) > UNIVERSO:
        raise ValueError(f"Sao necessarias {QUANTIDADE} dezenas distintas entre 1 e {UNIVERSO}.")
    return sum(1 << (n - 1) for n in nums)


def ler_historico():
    if not FONTE.exists():
        raise FileNotFoundError(f"Coloque Mega-Sena.xlsx em {PASTA.resolve()}")

    procuradas = ["concurso", "data"] + [f"bola{i}" for i in range(1, QUANTIDADE + 1)]
    dados, pistas = {}, []

    def campo(valor):
        k = chave(valor)
        if k in {"concurso", "nconcurso", "noconcurso", "numeroconcurso", "numerodoconcurso", "conc", "numconcurso"}:
            return "concurso"
        if k in {"data", "datasorteio", "datadosorteio", "dataconcurso", "datadoconcurso", "dtsorteio"}:
            return "data"
        m = re.fullmatch(r"(?:bola|dezena|dez|d|b|numero|num)0*(\d{1,2})", k)
        if not m:
            m = re.fullmatch(r"0*(\d{1,2})[ao]?(?:bola|dezena|numero)", k)
        return f"bola{int(m[1])}" if m else k

    with closing(load_workbook(FONTE, read_only=True, data_only=True)) as livro:
        for aba in livro:
            aba.reset_dimensions()
            linhas = aba.values
            melhor, amostra = -1, "sem linhas preenchidas"
            cabecalho = None
            for i, linha in enumerate(linhas):
                nomes = [campo(x) for x in linha]
                pontos = sum(k in nomes for k in procuradas)
                if pontos > melhor and any(x is not None for x in linha):
                    melhor = pontos
                    amostra = f"linha {i + 1}: " + " | ".join(str(x)[:35] for x in linha[:18] if x is not None)
                if pontos == len(procuradas):
                    cabecalho = (i, nomes)
                    break
                if i >= 199:
                    break
            if cabecalho is None:
                pistas.append(f"{aba.title}: {amostra}")
                continue
            i, nomes = cabecalho
            if any(nomes.count(k) != 1 for k in procuradas):
                raise ValueError(f"Cabecalhos duplicados na aba {aba.title}, linha {i + 1}.")
            indices = [nomes.index(k) for k in procuradas]
            for pos, linha in enumerate(linhas, i + 2):
                valores = [linha[j] if j < len(linha) else None for j in indices]
                if all(v is None for v in valores):
                    continue
                c, d, *bolas = valores
                try:
                    c = inteiro(c)
                    if isinstance(d, datetime):
                        d = d.date()
                    if not isinstance(d, date):
                        d = datetime.strptime(str(d).strip(), "%d/%m/%Y").date()
                    if c in dados or c < 1:
                        raise ValueError("Concurso repetido ou invalido.")
                    dados[c] = (d, mascara(bolas))
                except ValueError as erro:
                    raise ValueError(f"Confira a linha {pos} de {aba.title}. {erro}") from erro
            if dados:
                break
    if not dados:
        raise ValueError("Nao encontrei o historico. Confira as colunas detectadas.\n" + "\n".join(pistas))
    if len(dados) != max(dados):
        raise ValueError("Use o historico completo desde o concurso 1, sem lacunas.")
    return dados


def data_normalizada(valor):
    return valor.date() if isinstance(valor, datetime) else valor


def assinatura(dados, ultimo):
    texto = "\n".join(f"{c}:{d.isoformat()}:{m}" for c, (d, m) in sorted(dados.items()) if c <= ultimo)
    return sha256(texto.encode()).hexdigest()


def ler_controle(caminho):
    with closing(load_workbook(caminho, read_only=True)) as livro:
        if livro.sheetnames not in [ABAS, ABAS + [ABA_HIST]]:
            raise ValueError("Abas inesperadas. Confira o arquivo de controle.")
        grupos = []
        for nome in ABAS:
            aba = livro[nome]
            if list(next(aba.iter_rows(min_row=5, max_row=5, min_col=2, max_col=8, values_only=True))) != CAMPOS:
                raise ValueError("Cabecalhos do controle alterados.")
            grupos.append([list(r) for r in aba.iter_rows(min_row=6, min_col=2, max_col=8, values_only=True) if any(x is not None for x in r)])
        ultimo = inteiro(livro[ABAS[0]]["E3"].value)
        if ultimo != inteiro(livro[ABAS[1]]["E3"].value) or ultimo < 1:
            raise ValueError("Concursos de controle inconsistentes.")
        hist = digest = None
        if ABA_HIST in livro:
            aba = livro[ABA_HIST]
            if list(next(aba.iter_rows(min_row=5, max_row=5, min_col=2, max_col=5, values_only=True))) != CAMPOS_HIST:
                raise ValueError("Cabecalhos do historico alterados.")
            hist = [(i, c, data_normalizada(d), p) for i, c, d, p in aba.iter_rows(min_row=6, min_col=2, max_col=5, values_only=True) if i is not None or c is not None or d is not None or p is not None]
            digest = aba["E3"].value
            if not isinstance(digest, str) or len(digest) != 64:
                raise ValueError("Assinatura de integridade ausente.")
    ativos, antigos = grupos
    todos = ativos + antigos
    ids = [inteiro(r[0]) for r in todos]
    if len(ativos) != TOTAL or any(i < 1 for i in ids) or sorted(ids) != list(range(1, len(ids) + 1)) or len({mascara(r[1].split()) for r in todos}) != len(todos):
        raise ValueError("Controle incompleto ou com jogos/IDs repetidos.")
    for r in todos:
        r[0], r[2] = inteiro(r[0]), inteiro(r[2])
        r[4] = data_normalizada(r[4])
        if not 1 <= r[2] <= ultimo:
            raise ValueError(f"Criacao invalida no jogo {r[0]}.")
        if r in ativos:
            esperado = "Novo" if r[2] == ultimo else "Mantido"
            if r[6] != esperado or (esperado == "Novo" and any(x is not None for x in r[3:6])) or (esperado == "Mantido" and (r[3] != ultimo or not isinstance(r[5], int) or not 0 <= r[5] < DESCARTAR)):
                raise ValueError(f"Estado invalido no jogo ativo {r[0]}.")
        elif r[6] != "Descartado" or not isinstance(r[3], int) or not r[2] < r[3] <= ultimo or not isinstance(r[5], int) or not DESCARTAR <= r[5] <= QUANTIDADE:
            raise ValueError(f"Estado invalido no descarte {r[0]}.")
    return ultimo, ativos, antigos, hist, digest


def reconstruir(dados, ultimo, ativos, antigos):
    resultados = []
    for r in ativos + antigos:
        fim = r[3] if r[6] == "Descartado" else ultimo
        m = mascara(r[1].split())
        for c in range(r[2] + 1, fim + 1):
            dia, sorteio = dados[c]
            pontos = (m & sorteio).bit_count()
            deve_descartar = r[6] == "Descartado" and c == fim
            if (pontos >= DESCARTAR) != deve_descartar:
                raise ValueError(f"Historico incompativel com o jogo {r[0]}, concurso {c}.")
            if c == fim and (r[3], r[4], r[5]) != (c, dia, pontos):
                raise ValueError(f"Ultimo resultado incompativel no jogo {r[0]}.")
            resultados.append((r[0], c, dia, pontos))
    return sorted(resultados, key=lambda r: (r[1], r[0]))


@contextmanager
def bloqueio():
    caminho = PASTA / ".mega_sena.lock"
    try:
        fd = os.open(caminho, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError as erro:
        raise RuntimeError("Controle em uso. Confirme se nao ha outra execucao aberta antes de remover .mega_sena.lock.") from erro
    try:
        os.close(fd)
        yield
    finally:
        caminho.unlink(missing_ok=True)


def backup(ultimo):
    pasta = PASTA / "backups_mega_sena"
    pasta.mkdir(exist_ok=True)
    destino = pasta / f"Controle_Mega_Sena_{ultimo}_{uuid4().hex}.xlsx"
    temp = destino.with_suffix(".tmp")
    try:
        copyfile(CONTROLE, temp)
        if temp.read_bytes() != CONTROLE.read_bytes():
            raise IOError("Falha ao verificar backup.")
        temp.replace(destino)
    finally:
        temp.unlink(missing_ok=True)


def salvar(ultimo, ativos, antigos, resultados, digest, anterior):
    livro = Workbook()
    livro.remove(livro.active)
    for nome, registros, titulo in zip(ABAS, [ativos, antigos[::-1]], ["Mega-Sena - Jogos para o proximo concurso", "Mega-Sena - Historico de descartes"]):
        aba = livro.create_sheet(nome)
        aba.sheet_view.showGridLines = False
        aba.freeze_panes = "D6"
        aba.merge_cells("B2:H2")
        aba["B2"] = titulo
        aba["B2"].font = Font(name="Calibri", size=14, bold=True, color="15364B")
        aba["B3"], aba["C3"], aba["E3"] = nome, "Resultados conferidos ate o concurso", ultimo
        for i, largura in enumerate([2, 23, 40, 17, 15, 21, 13, 19], 1):
            aba.column_dimensions[get_column_letter(i)].width = largura
        for i, linha in enumerate([CAMPOS] + registros, 5):
            for j, valor in enumerate(linha, 2):
                cel = aba.cell(i, j, valor)
                cel.font = Font(name="Calibri", size=10, bold=i == 5 or j == 7, color="15364B")
                cel.fill = PatternFill("solid", fgColor="D9E4EC" if i == 5 else ("EFF5F8" if i % 2 == 0 else "FFFFFF"))
                cel.alignment = Alignment(horizontal="center", vertical="center")
                if j == 6 and i > 5:
                    cel.number_format = "dd/mm/yyyy"
                if j == 2 and i > 5:
                    cel.number_format = "000"
        aba.auto_filter.ref = f"B5:H{5 + len(registros)}"
    aba = livro.create_sheet(ABA_HIST)
    aba["B2"], aba["B3"], aba["E3"] = "Resultados calculados por concurso", "SHA-256 do historico", digest
    for i, linha in enumerate([CAMPOS_HIST] + resultados, 5):
        for j, valor in enumerate(linha, 2):
            aba.cell(i, j, valor)
            aba.cell(i, j).fill = PatternFill("solid", fgColor="D9E4EC" if i == 5 else ("EFF5F8" if i % 2 == 0 else "FFFFFF"))
            if j == 4 and i > 5:
                aba.cell(i, j).number_format = "dd/mm/yyyy"
    with NamedTemporaryFile(dir=PASTA, suffix=".xlsx", delete=False) as f:
        temp = Path(f.name)
    try:
        livro.save(temp)
        u, a, b, h, d = ler_controle(temp)
        if u != ultimo or a != ativos or b != antigos[::-1] or h != resultados or d != digest:
            raise IOError("Falha na verificacao do arquivo temporario.")
        if CONTROLE.exists():
            backup(anterior)
        temp.replace(CONTROLE)
    finally:
        temp.unlink(missing_ok=True)


def _atualizar():
    dados = ler_historico()
    atual = max(dados)
    existe = CONTROLE.exists()
    if existe:
        ultimo, ativos, antigos, hist, digest = ler_controle(CONTROLE)
        antigos.sort(key=lambda r: (r[3], r[0]))
        if atual < ultimo:
            raise ValueError("Historico desatualizado. O controle foi preservado.")
        if digest is not None and digest != assinatura(dados, ultimo):
            raise ValueError("A Caixa alterou resultados anteriores. Controle preservado.")
        esperado = reconstruir(dados, ultimo, ativos, antigos)
        if hist is not None and hist != esperado:
            raise ValueError("Historico de resultados alterado. Controle preservado.")
    else:
        if (PASTA / "backups_mega_sena").exists() and any((PASTA / "backups_mega_sena").glob("Controle_Mega_Sena_*.xlsx")):
            raise FileNotFoundError("Controle ausente. Restaure o backup mais recente antes de executar.")
        ultimo, ativos, antigos, hist = atual, [], [], None
    removidos = []
    for c in range(ultimo + 1, atual + 1):
        dia, sorteio = dados[c]
        for r in ativos.copy():
            pontos = (mascara(r[1].split()) & sorteio).bit_count()
            r[3:] = [c, dia, pontos, "Mantido"]
            if pontos >= DESCARTAR:
                r[6] = "Descartado"
                ativos.remove(r)
                antigos.append(r)
                removidos.append(r)
    usados = {mascara(r[1].split()) for r in ativos + antigos}
    sorteios = [m for _, m in dados.values()]
    novos = TOTAL - len(ativos)
    proximo_id = max((r[0] for r in ativos + antigos), default=0) + 1
    for _ in range(MAX_TENTATIVAS):
        if len(ativos) == TOTAL:
            break
        nums = sorted(sample(range(1, UNIVERSO + 1), QUANTIDADE))
        m = mascara(nums)
        if m in usados or any((m & s).bit_count() >= DESCARTAR for s in sorteios):
            continue
        usados.add(m)
        ativos.append([proximo_id, " ".join(f"{n:02}" for n in nums), atual, None, None, None, "Novo"])
        proximo_id += 1
    if len(ativos) != TOTAL:
        raise RuntimeError("Nao encontrei substitutos suficientes. Nada foi alterado.")
    if not existe or atual > ultimo or hist is None:
        resultados = reconstruir(dados, atual, ativos, antigos)
        salvar(atual, ativos, antigos, resultados, assinatura(dados, atual), ultimo)
    else:
        print("Sem concursos novos. Controle mantido.")
    print(f"Ate o concurso {atual} - {len(removidos)} descartados - {novos} gerados")
    for r in ativos:
        print(f"{r[0]:03}   {r[1]}   {r[6]}")


def atualizar():
    with bloqueio():
        _atualizar()


if __name__ == "__main__":
    atualizar()
