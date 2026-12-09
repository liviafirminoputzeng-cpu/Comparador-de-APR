"""Portable, user-controlled checkpoints for the APR/HAZOP BowTie screen."""

from io import BytesIO
import hashlib
import json
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile


VERSION = 1
FILES = {"apr": "APR.pdf", "hazop": "HAZOP.pdf", "elements": "ELEMENTOS.xlsx", "output": "RESULTADOS.zip"}
MAX_UPLOAD = 200 * 1024 * 1024
MAX_UNPACKED = 450 * 1024 * 1024


def make_checkpoint(apr, hazop, elements, project, links, output=None, issues=None, output_signature=None):
    """Include originals, analyst decisions, and the last valid generated result."""
    payloads = {"apr": apr, "hazop": hazop}
    if elements is not None:
        payloads["elements"] = elements
    if output is not None:
        payloads["output"] = output
    manifest = {
        "version": VERSION,
        "project": project,
        "links": links,
        "issues": issues if output is not None else [],
        "output_signature": output_signature if output is not None else None,
        "sha256": {key: hashlib.sha256(value).hexdigest() for key, value in payloads.items()},
    }
    if sum(map(len, payloads.values())) > MAX_UNPACKED:
        raise ValueError("O projeto excede o limite de 450 MB para salvar o progresso.")
    buffer = BytesIO()
    with ZipFile(buffer, "w", ZIP_DEFLATED, compresslevel=4) as archive:
        archive.writestr("projeto.json", json.dumps(manifest, ensure_ascii=False).encode("utf-8"))
        for key, payload in payloads.items():
            archive.writestr(FILES[key], payload)
    result = buffer.getvalue()
    if len(result) > MAX_UPLOAD:
        raise ValueError("O arquivo de progresso excede 200 MB. Baixe os resultados separadamente.")
    return result


def read_checkpoint(data):
    """Validate the complete archive before any part changes the running session."""
    if len(data) > MAX_UPLOAD:
        raise ValueError("O arquivo de progresso excede 200 MB.")
    try:
        with ZipFile(BytesIO(data)) as archive:
            names = archive.namelist()
            if len(names) != len(set(names)) or set(names) - {"projeto.json", *FILES.values()}:
                raise ValueError("O arquivo contém entradas desconhecidas ou duplicadas.")
            if "projeto.json" not in names or sum(entry.file_size for entry in archive.infolist()) > MAX_UNPACKED:
                raise ValueError("O arquivo de progresso está incompleto ou é grande demais.")
            if archive.getinfo("projeto.json").file_size > 100_000:
                raise ValueError("Metadados do projeto excedem o limite permitido.")
            manifest = json.loads(archive.read("projeto.json"))
            if manifest.get("version") != VERSION:
                raise ValueError("Versão do arquivo de progresso incompatível.")
            links = manifest.get("links")
            if not isinstance(links, dict) or any(
                not isinstance(key, str) or not isinstance(value, list)
                or any(not isinstance(item, str) for item in value)
                for key, value in links.items()
            ):
                raise ValueError("As correlações salvas não são válidas.")
            if not isinstance(manifest.get("project"), str):
                raise ValueError("A identificação do projeto está inválida.")
            checksums = manifest.get("sha256")
            if not isinstance(checksums, dict) or not {"apr", "hazop"} <= checksums.keys():
                raise ValueError("Faltam os PDFs do projeto.")
            if set(checksums) - set(FILES) or set(names) != {"projeto.json", *(FILES[k] for k in checksums)}:
                raise ValueError("Arquivos e metadados do projeto não conferem.")
            payloads = {key: archive.read(FILES[key]) for key in checksums}
            if any(hashlib.sha256(payloads[key]).hexdigest() != checksums[key] for key in payloads):
                raise ValueError("Um arquivo do projeto foi alterado ou corrompido.")
            if not payloads["apr"].startswith(b"%PDF-") or not payloads["hazop"].startswith(b"%PDF-"):
                raise ValueError("Os documentos salvos não são PDFs válidos.")
            if "elements" in payloads and not payloads["elements"].startswith(b"PK"):
                raise ValueError("A lista de elementos não é um XLSX válido.")
            issues = manifest.get("issues", [])
            if not isinstance(issues, list) or any(not isinstance(x, str) for x in issues):
                raise ValueError("As pendências salvas estão inválidas.")
            return {"project": manifest["project"], "links": links, "issues": issues,
                    "output_signature": manifest.get("output_signature"), **payloads}
    except (BadZipFile, KeyError, json.JSONDecodeError) as error:
        raise ValueError("Arquivo de progresso inválido ou danificado.") from error
