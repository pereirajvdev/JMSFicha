"""Contrato de entrada e saída do JMSFicha, igual ao do AutoFicha (chamado pelo AutoArquivo).

Entrada (linha de comando)::

    python main.py --servidores "<dir>" --registros "<json>" [--pasta "<dir>"] [--retorno "<arquivo.json>"]

``--registros``: ``[{"matricula":"1234","inicio":2007,"fim":2008}, ...]`` (anos).
``--pasta`` é opcional e vale para qualquer forma de entrada (planilha, ``--mat`` ou ``--registros``).

Saída: em ``--retorno`` o script grava (de forma atômica) o JSON lido pelo painel::

    {"sucesso": true, "status": "sucesso_total",
     "pastas_processadas": ["C:/.../Servidor A"],
     "total_pastas": 1, "total_fichas_solicitadas": 2, "total_fichas_salvas": 2,
     "falhas": [], "erro": ""}

Campos que já existiam (``sucesso``, ``pastas_processadas``, ``total_pastas``,
``total_fichas_salvas``, ``falhas``, ``erro``) mantêm o significado; ``status`` e
``total_fichas_solicitadas`` foram acrescentados. ``status`` é ``sucesso_total``,
``sucesso_parcial`` ou ``falha``; ``sucesso`` só é ``true`` em ``sucesso_total``.

Sem dependências do Windows: pode ser testado em qualquer sistema.
"""

from __future__ import annotations

import argparse
import json
import os
import re
from pathlib import Path


def adicionar_argumentos(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--servidores", help="Pasta Servidores (cada servidor ganha uma subpasta).")
    parser.add_argument("--registros", help="JSON com matrícula, ano inicial e ano final.")
    parser.add_argument("--pasta", help="Pasta de destino (opcional, vale para qualquer entrada): todos os PDFs são salvos direto nela, sem subpasta por servidor.")
    parser.add_argument("--retorno", help="Arquivo JSON onde o resultado é gravado (status, pastas realmente usadas, falhas).")


def pasta_existente(parser: argparse.ArgumentParser, valor: str | None, nome: str) -> Path | None:
    if not valor:
        return None
    pasta = Path(valor)
    if not pasta.is_dir():
        parser.error(f"{nome}: pasta não encontrada: {pasta}")
    return pasta.resolve()


ANO_MINIMO_PERIODO = 2001


def parse_periodo(texto: str, ano_minimo: int = ANO_MINIMO_PERIODO) -> tuple[int, int]:
    """Converte ``AAAA-AAAA`` em ``(ano_inicial, ano_final)``; levanta ValueError se inválido."""
    resultado = re.fullmatch(r"\s*(\d{4})\s*-\s*(\d{4})\s*", str(texto))
    if not resultado:
        raise ValueError(
            "Período inválido. Use o formato ANO_INICIAL-ANO_FINAL, "
            "por exemplo: 2001-2005."
        )
    inicial, final = int(resultado.group(1)), int(resultado.group(2))
    if inicial > final:
        raise ValueError("O ano inicial não pode ser maior que o ano final.")
    if inicial < ano_minimo:
        raise ValueError(f"O ano inicial não pode ser menor que {ano_minimo}.")
    return inicial, final


def registros_para_dados(texto: str, parser: argparse.ArgumentParser) -> list[tuple[str, list[int]]]:
    """Converte o JSON de ``--registros`` no formato interno ``[(matricula, [anos...]), ...]``.

    Registros da mesma matrícula são somados sem repetir anos; a ordem das matrículas é mantida.
    """
    try:
        itens = json.loads(texto)
    except ValueError as exc:
        parser.error(f"--registros não é um JSON válido: {exc}")
    if not isinstance(itens, list) or not itens:
        parser.error("--registros deve ser uma lista não vazia.")

    anos_por_matricula: dict[str, set[int]] = {}
    for n, item in enumerate(itens, start=1):
        ok = isinstance(item, dict)
        mat = str(item.get("matricula", "")).strip() if ok else ""
        ini, fim = (item.get("inicio"), item.get("fim")) if ok else (None, None)
        if (not mat.isdigit() or isinstance(ini, bool) or isinstance(fim, bool)
                or not isinstance(ini, int) or not isinstance(fim, int) or ini > fim):
            parser.error(f"--registros: item {n} inválido ({item!r}).")
        anos_por_matricula.setdefault(mat, set()).update(range(ini, fim + 1))
    return [(mat, sorted(anos)) for mat, anos in anos_por_matricula.items()]


class Retorno:
    """Acumula o resultado da execução e grava o JSON de ``--retorno`` (se informado).

    ``ficha_salva`` é o ÚNICO ponto de registro de destinos: só deve ser chamado
    depois que o PDF foi confirmado no destino final; as pastas são exatamente as
    usadas ao salvar (sem duplicatas).
    """

    def __init__(self, caminho: str | os.PathLike | None) -> None:
        self.caminho = Path(caminho) if caminho else None
        self.pastas: list[str] = []
        self.total_fichas = 0
        self.total_solicitadas = 0
        self.falhas: list[dict] = []

    def definir_total(self, total: int) -> None:
        """Quantidade de combinações matrícula/ano solicitadas."""
        self.total_solicitadas = int(total)

    def ficha_salva(self, pasta: Path) -> None:
        texto = str(Path(pasta).resolve())  # o painel exige caminho absoluto
        if all(os.path.normcase(texto) != os.path.normcase(p) for p in self.pastas):
            self.pastas.append(texto)
        self.total_fichas += 1

    def falha(self, mensagem: str, matricula: str | None = None, ano: int | None = None) -> None:
        item: dict = {"mensagem": mensagem}
        if matricula is not None:
            item["matricula"] = str(matricula)
        if ano is not None:
            item["ano"] = int(ano)
        self.falhas.append(item)

    def status(self, erro: str = "") -> str:
        """``falha`` (nenhum PDF), ``sucesso_parcial`` (algum PDF + alguma falha) ou ``sucesso_total``."""
        if self.total_fichas == 0:
            return "falha"
        if erro or self.falhas or self.total_fichas < self.total_solicitadas:
            return "sucesso_parcial"
        return "sucesso_total"

    def gravar(self, sucesso: bool | None = None, erro: str = "") -> str:
        """Grava o JSON (se houver ``--retorno``) e devolve o status.

        ``sucesso`` só vale ``True`` quando o status é ``sucesso_total``: uma execução
        sem PDFs, ou com falhas, nunca é sucesso, mesmo que o chamador passe ``True``.
        """
        status = self.status(erro)
        if self.caminho is None:
            return status
        dados = {
            "sucesso": status == "sucesso_total" and sucesso is not False,
            "status": status,
            "pastas_processadas": self.pastas,
            "total_pastas": len(self.pastas),
            "total_fichas_solicitadas": self.total_solicitadas,
            "total_fichas_salvas": self.total_fichas,
            "falhas": self.falhas,
            "erro": erro,
        }
        tmp = self.caminho.with_name(self.caminho.name + ".tmp")
        tmp.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, self.caminho)  # troca atômica: o painel nunca lê um arquivo pela metade
        return status
