from pathlib import Path
from hashlib import sha256
from shutil import copyfile
from uuid import uuid4
from contextlib import contextmanager
import os
from tempfile import NamedTemporaryFile
from random import sample
from datetime import datetime, date
from unicodedata import normalize
from contextlib import closing
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

PASTA = Path.cwd()  # Se necessário, use Path(r"C:\Lotofacil")
FONTE = PASTA / "Lotofácil.xlsx"
CONTROLE = PASTA / "Controle_Jogos.xlsx"
TOTAL = 4
DESCARTAR = 10
MAX_HISTORICO = 12
MAX_TENTATIVAS = 500000
ABAS = ["Jogos ativos", "Jogos descartados"]
ABA_HIST = "Histórico de resultados"
CAMPOS_HIST = ["ID", "Concurso", "Data do sorteio", "Acertos"]
CAMPOS = ["ID", "Dezenas", "Criado após", "Concurso", "Data do sorteio", "Acertos", "Situação"]

def chave(valor):
    return "".join(c for c in normalize("NFKD", str(valor).lower()) if c.isalnum())

def inteiro(x):
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    if isinstance(x, bool) or not str(x).strip().isdecimal():
        raise ValueError(f"Esperava um número inteiro. Recebi {x!r}.")
    return int(x)

def mascara(valores):
    valores = list(map(inteiro, valores))
    nums = set(valores)
    if len(valores) != 15 or len(nums) != 15 or min(nums) < 1 or max(nums) > 25:
        raise ValueError("São necessárias 15 dezenas distintas entre 1 e 25.")
    return sum(1 << (n-1) for n in nums)

def ler_historico():
    arquivo = FONTE if FONTE.exists() else PASTA / "Lotofacil.xlsx"
    if not arquivo.exists():
        raise FileNotFoundError(f"Coloque Lotofácil.xlsx em {PASTA.resolve()}")
    import re
    def campo(x):
        k = chave(x)
        if k in {"concurso","nconcurso","noconcurso","numeroconcurso","numerodoconcurso","ndoconcurso","conc","numconcurso"}:
            return "concurso"
        if k in {"data","datasorteio","datadosorteio","dataconcurso","datadoconcurso","dtsorteio"}:
            return "data"
        m = re.fullmatch(r"(?:bola|dezena|dez|d|b|numero|num)0*(\d{1,2})", k)
        if not m:
            m = re.fullmatch(r"0*(\d{1,2})[ao]?(?:bola|dezena|numero)", k)
        return f"bola{int(m[1])}" if m else k

    procuradas = ["concurso", "data"] + [f"bola{i}" for i in range(1,16)]
    dados, pistas = {}, []
    print("Lendo", arquivo.resolve())
    with closing(load_workbook(arquivo, read_only=True, data_only=True)) as livro:
        for aba in livro:
            # Alguns arquivos informam apenas A1 como área usada.
            aba.reset_dimensions()
            linhas = aba.values
            melhor, amostra = -1, "sem linhas preenchidas"
            for i, linha in enumerate(linhas):
                nomes = [campo(x) for x in linha]
                if "concurso" in nomes and "data" in nomes and not any(k in nomes for k in procuradas[2:]):
                    for inicio in range(len(nomes)-14):
                        if nomes[inicio:inicio+15] == [str(j) for j in range(1,16)] or nomes[inicio:inicio+15] == [f"{j:02}" for j in range(1,16)]:
                            nomes[inicio:inicio+15] = procuradas[2:]
                            break
                pontos = sum(k in nomes for k in procuradas)
                if pontos > melhor and any(x is not None for x in linha):
                    melhor = pontos
                    amostra = f"linha {i+1} • " + " | ".join(str(x)[:45] for x in linha[:24] if x is not None)
                if pontos == len(procuradas):
                    break
                if i >= 199:
                    break
            if melhor != len(procuradas):
                pistas.append(f"{aba.title} • {amostra}")
                continue
            if any(nomes.count(k) != 1 for k in procuradas):
                raise ValueError(f"Cabeçalhos duplicados na aba {aba.title}, linha {i+1}.")
            indices = [nomes.index(k) for k in procuradas]
            print(f"Aba {aba.title} • cabeçalho na linha {i+1}")
            for pos, linha in enumerate(linhas, i+2):
                c, d, *bolas = [linha[j] if j < len(linha) else None for j in indices]
                if all(v is None for v in [c,d,*bolas]):
                    continue
                try:
                    c = inteiro(c)
                    if isinstance(d, datetime):
                        d = d.date()
                    if not isinstance(d, date):
                        d = datetime.strptime(str(d).strip(), "%d/%m/%Y").date()
                    if c in dados or c < 1:
                        raise ValueError("Concurso repetido ou inválido.")
                    dados[c] = (d, mascara(bolas))
                except ValueError as erro:
                    raise ValueError(f"Confira a linha {pos} de {aba.title}. {erro}") from erro
            if dados:
                break
            pistas.append(f"{aba.title} • cabeçalho sem resultados")
    if not dados:
        raise ValueError("Não encontrei o histórico. Confira o arquivo e as colunas detectadas.\n" + "\n".join(pistas))
    if len(dados) != max(dados):
        raise ValueError("Use o histórico completo desde o concurso 1, sem lacunas.")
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
                raise ValueError("Cabeçalhos do controle alterados.")
            grupos.append([list(r) for r in aba.iter_rows(min_row=6, min_col=2, max_col=8, values_only=True) if any(x is not None for x in r)])
        ultimo = inteiro(livro[ABAS[0]]["E3"].value)
        if ultimo != inteiro(livro[ABAS[1]]["E3"].value) or ultimo < 1:
            raise ValueError("Concursos de controle inconsistentes.")
        hist, digest = None, None
        if ABA_HIST in livro:
            aba = livro[ABA_HIST]
            if list(next(aba.iter_rows(min_row=5, max_row=5, min_col=2, max_col=5, values_only=True))) != CAMPOS_HIST:
                raise ValueError("Cabeçalhos do histórico alterados.")
            hist = [(i,c,data_normalizada(d),p) for i,c,d,p in aba.iter_rows(min_row=6,min_col=2,max_col=5,values_only=True) if i is not None or c is not None or d is not None or p is not None]
            digest = aba["E3"].value
            if not isinstance(digest, str) or len(digest) != 64:
                raise ValueError("Assinatura de integridade ausente.")
    ativos, antigos = grupos
    todos = ativos + antigos
    ids = [inteiro(r[0]) for r in todos]
    if (len(ativos) != TOTAL or any(i < 1 for i in ids) or sorted(ids) != list(range(1, len(ids)+1))
        or len({mascara(r[1].split()) for r in todos}) != len(todos)):
        raise ValueError("Controle incompleto ou com jogos/IDs repetidos.")
    for r in todos:
        r[0], r[2] = inteiro(r[0]), inteiro(r[2])
        r[4] = data_normalizada(r[4])
        if not 1 <= r[2] <= ultimo:
            raise ValueError(f"Criação inválida no jogo {r[0]}.")
        if r in ativos:
            esperado = "Novo" if r[2] == ultimo else "Mantido"
            if r[6] != esperado or (esperado == "Novo" and any(x is not None for x in r[3:6])) or (esperado == "Mantido" and (r[3] != ultimo or not isinstance(r[5], int) or not 5 <= r[5] < DESCARTAR)):
                raise ValueError(f"Estado inválido no jogo ativo {r[0]}.")
        elif r[6] != "Descartado" or not isinstance(r[3], int) or not r[2] < r[3] <= ultimo or not isinstance(r[5], int) or not DESCARTAR <= r[5] <= 15:
            raise ValueError(f"Estado inválido no descarte {r[0]}.")
    return ultimo, ativos, antigos, hist, digest


def reconstruir(dados, ultimo, ativos, antigos):
    """Calcula apenas concursos após a criação e até o primeiro descarte."""
    resultados = []
    for r in ativos + antigos:
        fim = r[3] if r[6] == "Descartado" else ultimo
        m = mascara(r[1].split())
        for c in range(r[2]+1, fim+1):
            dia, sorteio = dados[c]
            pontos = (m & sorteio).bit_count()
            deve_descartar = r[6] == "Descartado" and c == fim
            if (pontos >= DESCARTAR) != deve_descartar:
                raise ValueError(f"Histórico incompatível com o jogo {r[0]}, concurso {c}. Controle preservado.")
            if c == fim and (r[3], r[4], r[5]) != (c, dia, pontos):
                raise ValueError(f"Último resultado incompatível no jogo {r[0]}. Controle preservado.")
            resultados.append((r[0], c, dia, pontos))
    return sorted(resultados, key=lambda r: (r[1],r[0]))


def backup(ultimo):
    pasta = PASTA / "backups"
    pasta.mkdir(exist_ok=True)
    destino = pasta / f"Controle_Jogos_{ultimo}_{uuid4().hex}.xlsx"
    temp = destino.with_suffix(".tmp")
    try:
        copyfile(CONTROLE, temp)
        if temp.read_bytes() != CONTROLE.read_bytes():
            raise IOError("Falha ao verificar backup.")
        temp.replace(destino)
    finally:
        temp.unlink(missing_ok=True)


@contextmanager
def bloqueio():
    caminho = PASTA / ".controle.lock"
    try:
        fd = os.open(caminho, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError as erro:
        raise RuntimeError("Controle em uso. Se uma execução foi interrompida, confirme que não há outra aberta antes de remover .controle.lock.") from erro
    try:
        os.close(fd)
        yield
    finally:
        caminho.unlink(missing_ok=True)


def salvar(ultimo, ativos, antigos, resultados, digest, anterior):
    livro = Workbook()
    livro.remove(livro.active)
    for nome, registros, titulo in zip(ABAS, [ativos, antigos[::-1]],
            ["Lotofácil • Jogos para o próximo concurso", "Lotofácil • Histórico de descartes"]):
        aba = livro.create_sheet(nome)
        aba.sheet_view.showGridLines = False
        aba.freeze_panes = "D6"
        aba.merge_cells("B2:H2")
        aba["B2"] = titulo
        aba["B2"].font = Font(name="Helvetica Neue", size=14, bold=True, color="15364B")
        aba.row_dimensions[2].height = 25
        aba["B3"], aba["C3"], aba["E3"] = nome, "Resultados conferidos até o concurso", ultimo
        for i, largura in enumerate([2,23,56,17,15,21,13,19],1):
            aba.column_dimensions[get_column_letter(i)].width = largura
        for i, linha in enumerate([CAMPOS] + registros,5):
            aba.row_dimensions[i].height = 21
            for j, valor in enumerate(linha,2):
                cel = aba.cell(i,j,valor)
                cel.font = Font(name="Helvetica Neue", size=10, bold=i==5 or j==7, color="15364B")
                cor = "D9E4EC" if i==5 else ("EFF5F8" if i%2==0 else "FFFFFF")
                if j==8 and i>5:
                    cor = {"Novo":"DCEBFF","Mantido":"D9F4E9","Descartado":"FFE7D9"}[valor]
                cel.fill = PatternFill("solid", fgColor=cor)
                cel.alignment = Alignment(horizontal="center", vertical="center")
                if j==6 and i>5:
                    cel.number_format = "dd/mm/yyyy"
                if j==2 and i>5:
                    cel.number_format = "000"
        aba.auto_filter.ref = f"B5:H{5+len(registros)}"
    aba = livro.create_sheet(ABA_HIST)
    aba.sheet_view.showGridLines = False
    aba.freeze_panes = "D6"
    aba.merge_cells("B2:E2")
    aba["B2"] = "Resultados calculados por concurso"
    aba["B2"].font = Font(name="Helvetica Neue", size=14, bold=True, color="15364B")
    aba["B3"] = "SHA-256 do histórico"
    aba["E3"] = digest
    aba["E3"].font = Font(size=10, color="657786")
    for i, largura in enumerate([2,23,16,21,18],1):
        aba.column_dimensions[get_column_letter(i)].width = largura
    for i, linha in enumerate([CAMPOS_HIST]+resultados,5):
        for j, valor in enumerate(linha,2):
            cel = aba.cell(i,j,valor)
            cel.font = Font(name="Helvetica Neue", size=10, bold=i==5)
            cel.fill = PatternFill("solid", fgColor="D9E4EC" if i==5 else ("EFF5F8" if i%2==0 else "FFFFFF"))
            if j==4 and i>5:
                cel.number_format = "dd/mm/yyyy"
            if j==2 and i>5:
                cel.number_format = "000"
    aba.auto_filter.ref = f"B5:E{5+len(resultados)}"
    with NamedTemporaryFile(dir=PASTA, suffix=".xlsx", delete=False) as f:
        temp = Path(f.name)
    try:
        livro.save(temp)
        u, a, b, h, d = ler_controle(temp)
        if u != ultimo or a != ativos or b != antigos[::-1] or h != resultados or d != digest:
            raise IOError("Falha na verificação do arquivo temporário.")
        if CONTROLE.exists():
            backup(anterior)
        temp.replace(CONTROLE)
    except PermissionError as erro:
        raise PermissionError("Feche Controle_Jogos.xlsx no Excel e execute novamente.") from erro
    finally:
        temp.unlink(missing_ok=True)

def _atualizar():
    dados = ler_historico()
    atual = max(dados)
    existe = CONTROLE.exists()
    if existe:
        ultimo, ativos, antigos, hist, digest = ler_controle(CONTROLE)
        antigos.sort(key=lambda r:(r[3],r[0]))
        if atual < ultimo:
            raise ValueError("Histórico desatualizado. O controle foi preservado.")
        if digest is not None and digest != assinatura(dados, ultimo):
            raise ValueError("A Caixa alterou resultados anteriores. Controle preservado; confira o histórico.")
        esperado = reconstruir(dados, ultimo, ativos, antigos)
        if hist is not None and hist != esperado:
            raise ValueError("Histórico de resultados alterado. Controle preservado.")
    else:
        if (PASTA / "backups").exists() and any((PASTA / "backups").glob("Controle_Jogos_*.xlsx")):
            raise FileNotFoundError("Controle ausente. Restaure o backup mais recente antes de executar.")
        ultimo, ativos, antigos = atual, [], []
        hist = None
    removidos = []
    for c in range(ultimo+1, atual+1):
        dia, sorteio = dados[c]
        for r in ativos.copy():
            pontos = (mascara(r[1].split()) & sorteio).bit_count()
            r[3:] = [c, dia, pontos, "Mantido"]
            if pontos >= DESCARTAR:
                r[6] = "Descartado"
                ativos.remove(r)
                antigos.append(r)
                removidos.append(r)
    # Só repõe depois do último resultado disponível. Nada é pontuado retroativamente.
    usados = {mascara(r[1].split()) for r in ativos + antigos}
    sorteios = [m for d,m in dados.values()]
    novos = TOTAL - len(ativos)
    proximo_id = max((r[0] for r in ativos + antigos), default=0) + 1
    for tentativa in range(MAX_TENTATIVAS):
        if len(ativos) == TOTAL:
            break
        nums = sorted(sample(range(1,26),15))
        m = mascara(nums)
        if m in usados or any((m & s).bit_count() > MAX_HISTORICO for s in sorteios):
            continue
        usados.add(m)
        ativos.append([proximo_id, " ".join(f"{n:02}" for n in nums), atual, None, None, None, "Novo"])
        proximo_id += 1
    if len(ativos) != TOTAL:
        raise RuntimeError("Não encontrei substitutos suficientes. Nada foi alterado. Tente novamente.")
    if not existe or atual > ultimo or hist is None:
        resultados = reconstruir(dados, atual, ativos, antigos)
        salvar(atual, ativos, antigos, resultados, assinatura(dados, atual), ultimo)
    else:
        print("Sem concursos novos. Controle mantido.")
    print(f"Até o concurso {atual} • {len(removidos)} descartados • {novos} gerados")
    for r in removidos:
        print(f"Jogo {r[0]:03} saiu no concurso {r[3]} com {r[5]} acertos.")
    print("\nJogos ativos")
    for r in ativos:
        print(f"{r[0]:03}   {r[1]}   {r[6]}")
    print(CONTROLE.resolve())

def atualizar():
    with bloqueio():
        _atualizar()


if __name__ == "__main__":
    atualizar()

