"""1. DOCX Parser — abre o pacote e identifica parágrafos, tabelas, células,
cabeçalhos e rodapés. Não altera nada: apenas lê e constrói o modelo."""
from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Iterable, Optional

from lxml import etree

from .model import Part

TEXT_PART_RE = re.compile(
    r"^word/(?:document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$"
)

_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True, remove_blank_text=False)


class DocxError(RuntimeError):
    pass


class DocxPackage:
    """Um ficheiro .docx carregado em memória.

    Guarda os bytes originais de todas as partes; só as partes que forem
    editadas são re-serializadas pelo exportador (as restantes saem
    byte-a-byte iguais: imagens, fontes embebidas, estilos, temas...).
    """

    def __init__(self, path: str | Path):
        self.path = Path(path)
        if not self.path.is_file():
            raise DocxError(f"Ficheiro não encontrado: {self.path}")
        try:
            with zipfile.ZipFile(self.path) as zf:
                self.infos: list[zipfile.ZipInfo] = [i for i in zf.infolist() if not i.is_dir()]
                self.blobs: dict[str, bytes] = {i.filename: zf.read(i.filename) for i in self.infos}
        except zipfile.BadZipFile as exc:
            raise DocxError(f"{self.path.name} não é um DOCX válido") from exc
        if "word/document.xml" not in self.blobs:
            raise DocxError(f"{self.path.name} não contém word/document.xml")
        self._parts: dict[str, Part] = {}

    # -- partes ------------------------------------------------------------
    def text_part_names(self) -> list[str]:
        names = [n for n in self.blobs if TEXT_PART_RE.match(n)]
        names.sort(key=lambda n: (n != "word/document.xml", self._natural(n)))
        return names

    @staticmethod
    def _natural(name: str) -> list:
        return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", name)]

    def part(self, name: str) -> Part:
        if name not in self._parts:
            if name not in self.blobs:
                raise DocxError(f"Parte inexistente no pacote: {name}")
            try:
                root = etree.fromstring(self.blobs[name], _PARSER)
            except etree.XMLSyntaxError as exc:
                raise DocxError(f"XML inválido em {name}: {exc}") from exc
            self._parts[name] = Part(name, root)
        return self._parts[name]

    def parts(self, kinds: Optional[Iterable[str]] = None) -> list[Part]:
        wanted = None if kinds is None else set(kinds)
        out = []
        for name in self.text_part_names():
            part = self.part(name)
            if wanted is None or "all" in wanted or part.kind in wanted:
                out.append(part)
        return out

    def put(self, name: str, data: bytes) -> None:
        """Substitui (ou acrescenta) uma parte do pacote pelos bytes dados."""
        if name not in self.blobs:
            info = zipfile.ZipInfo(name, date_time=(2020, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            self.infos.append(info)
        self.blobs[name] = data
        self._parts.pop(name, None)

    def clone(self) -> "DocxPackage":
        """Cópia independente (com as edições já feitas) para simulações."""
        other = object.__new__(DocxPackage)
        other.path, other.infos = self.path, self.infos
        other.blobs = dict(self.blobs)
        for name, part in self._parts.items():
            if part.dirty:
                other.blobs[name] = part.serialize()
        other._parts = {}
        return other

    @property
    def dirty_parts(self) -> list[Part]:
        return [p for p in self._parts.values() if p.dirty]


class DocxParser:
    """Fachada de leitura: abre um DOCX e devolve o pacote já analisado."""

    @staticmethod
    def open(path: str | Path) -> DocxPackage:
        package = DocxPackage(path)
        package.parts()  # analisa todas as partes de texto (falha cedo se houver XML inválido)
        return package
