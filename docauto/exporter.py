"""4. DOCX Exporter — gera o documento atualizado preservando a formatação.

Política de segurança: o exportador escreve **sempre num ficheiro novo** (a
"cópia"). Só sobrescreve o próprio modelo se ``in_place=True`` for pedido
explicitamente. As partes não editadas são copiadas byte-a-byte.
"""
from __future__ import annotations

import os
import shutil
import tempfile
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from lxml import etree

from .model import RPR, R, T, w
from .parser import DocxPackage, DocxError


class ExportError(DocxError):
    pass


class DocxExporter:
    def __init__(self, package: DocxPackage):
        self.package = package

    def export(self, destination: str | Path, *, overwrite: bool = False, in_place: bool = False) -> Path:
        dest = Path(destination)
        src = self.package.path
        same = dest.exists() and src.exists() and dest.resolve() == src.resolve()
        if same and not in_place:
            raise ExportError(
                "O destino é o próprio modelo. Exporte para uma cópia (ex.: work/…) "
                "ou passe in_place=True se quiser mesmo alterar o modelo."
            )
        if dest.exists() and not same and not overwrite:
            raise ExportError(f"{dest} já existe (use overwrite=True)")
        dest.parent.mkdir(parents=True, exist_ok=True)

        replaced = {p.name: p.serialize() for p in self.package.dirty_parts}
        fd, tmp_name = tempfile.mkstemp(suffix=".docx", dir=str(dest.parent))
        os.close(fd)
        tmp = Path(tmp_name)
        try:
            with zipfile.ZipFile(tmp, "w") as out:
                for info in self.package.infos:
                    data = replaced.get(info.filename, self.package.blobs[info.filename])
                    zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    zi.compress_type = info.compress_type
                    zi.external_attr = info.external_attr
                    out.writestr(zi, data)
            self._validate(tmp)
            shutil.move(str(tmp), str(dest))
        except Exception:
            tmp.unlink(missing_ok=True)
            raise
        return dest

    @staticmethod
    def _validate(path: Path) -> None:
        with zipfile.ZipFile(path) as zf:
            bad = zf.testzip()
            if bad:
                raise ExportError(f"Entrada corrompida no ZIP: {bad}")
            for name in zf.namelist():
                if name.endswith((".xml", ".rels")):
                    etree.fromstring(zf.read(name))  # levanta se o XML ficou inválido


def make_working_copy(template: str | Path, workdir: str | Path, name: Optional[str] = None) -> Path:
    """O "Ctrl+C / Ctrl+V": copia o modelo para a pasta de trabalho."""
    template = Path(template)
    workdir = Path(workdir)
    workdir.mkdir(parents=True, exist_ok=True)
    target = workdir / (name or template.name)
    shutil.copy2(template, target)
    return target


# ---------------------------------------------------------------------------
# Auditoria: a formatação foi preservada?
# ---------------------------------------------------------------------------
@dataclass
class AuditResult:
    new_fonts: Counter = field(default_factory=Counter)
    changed_paragraph_props: list[str] = field(default_factory=list)
    changed_parts: list[str] = field(default_factory=list)
    untouched_parts_identical: bool = True

    @property
    def ok(self) -> bool:
        return not self.new_fonts and not self.changed_paragraph_props and self.untouched_parts_identical


def _ppr_fingerprint(ppr: Optional[etree._Element], frame_geometry: bool = True) -> bytes:
    """c14n do pPr sem ``sectPr`` (as referências de cabeçalho vivem lá e podem ser acrescentadas)."""
    if ppr is None:
        return b""
    clone = etree.fromstring(etree.tostring(ppr))
    for sect in clone.findall(w("sectPr")):
        clone.remove(sect)
    if not frame_geometry:  # x/largura do frame: posição do campo, não estilo de letra
        for fr in clone.findall(w("framePr")):
            for attr in ("x", "w"):
                fr.attrib.pop(w(attr), None)
    return etree.tostring(clone, method="c14n")


def _fingerprint(run: etree._Element) -> tuple:
    rpr = run.find(RPR)
    return etree.tostring(rpr, method="c14n") if rpr is not None else b""


def audit_formatting(original: str | Path, result: str | Path, *, allow_new_parts: tuple[str, ...] = (),
                     ignore_text: str = "", frame_geometry: bool = True) -> AuditResult:
    """Compara original e resultado.

    Verifica que (1) todo o texto novo usa apenas combinações de formatação de
    run (``rPr``) que já existiam no modelo, (2) nenhum ``pPr`` foi alterado
    nos parágrafos que já tinham texto no modelo (``sectPr`` à parte), e (3) as partes não-texto
    (imagens, fontes, estilos, temas) são idênticas byte-a-byte.
    """
    ignore_text = ignore_text.upper()
    a, b = DocxPackage(original), DocxPackage(result)
    res = AuditResult()
    for name in a.blobs:
        if name not in b.blobs:
            res.untouched_parts_identical = False
        elif a.blobs[name] != b.blobs[name]:
            res.changed_parts.append(name)
    for name in b.blobs:
        if name not in a.blobs and name not in allow_new_parts:
            res.changed_parts.append(name + " (nova)")

    allowed_text_parts = set(a.text_part_names()) | set(b.text_part_names())
    for name in res.changed_parts:
        if name.split(" ")[0] not in allowed_text_parts and name != "[Content_Types].xml" \
                and not name.startswith("word/_rels/"):
            res.untouched_parts_identical = False

    for name in a.text_part_names():
        if name not in b.blobs:
            continue
        pa, pb = a.part(name), b.part(name)
        orig_fp = Counter(_fingerprint(r) for r in pa.root.iter(R))
        for run in pb.root.iter(R):
            if any(c.tag == T and (c.text or "").strip() for c in run):
                if ignore_text and any(ignore_text in (c.text or "").upper() for c in run if c.tag == T):
                    continue
                fp = _fingerprint(run)
                if fp not in orig_fp:
                    res.new_fonts[(name, fp.decode("utf-8", "replace")[:160])] += 1
        if len(pa.raw_paragraphs) == len(pb.raw_paragraphs):
            for x, y in zip(pa.raw_paragraphs, pb.raw_paragraphs):
                if not x.t_text.strip():
                    continue  # parágrafo vazio no modelo: pode receber o pPr da coluna ao ser preenchido
                px, py = x.el.find(w("pPr")), y.el.find(w("pPr"))
                if _ppr_fingerprint(px, frame_geometry) != _ppr_fingerprint(py, frame_geometry):
                    res.changed_paragraph_props.append(f"{name}#{x.raw_index}")
    return res
