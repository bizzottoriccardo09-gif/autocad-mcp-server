"""Server MCP per controllare AutoCAD su Windows tramite automazione COM."""

from __future__ import annotations

import os
from array import array
from typing import Callable, TypeVar

from mcp.server.fastmcp import FastMCP

server = FastMCP("autocad")
Result = TypeVar("Result")


def _with_document(operation: Callable[[object], Result]) -> Result:
    """Si connette ad AutoCAD e passa il documento attivo all'operazione."""
    if os.name != "nt":
        raise RuntimeError("Il server AutoCAD è supportato solo su Windows.")

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    try:
        try:
            app = win32com.client.GetActiveObject("AutoCAD.Application")
        except Exception:
            app = win32com.client.Dispatch("AutoCAD.Application")
        app.Visible = True

        document = app.ActiveDocument if app.Documents.Count else app.Documents.Add()
        return operation(document)
    finally:
        pythoncom.CoUninitialize()


@server.tool()
def autocad_status() -> str:
    """Restituisce lo stato del documento AutoCAD attivo."""
    return _with_document(
        lambda doc: f"Documento: {doc.Name or 'senza nome'}; percorso: {doc.Path or 'non salvato'}"
    )


@server.tool()
def add_line(x1: float, y1: float, x2: float, y2: float, z: float = 0.0) -> str:
    """Crea una linea tra due punti, usando coordinate in unità di disegno."""
    def create(doc: object) -> str:
        doc.ModelSpace.AddLine(array("d", [x1, y1, z]), array("d", [x2, y2, z]))
        return f"Linea creata da ({x1}, {y1}, {z}) a ({x2}, {y2}, {z})."

    return _with_document(create)


@server.tool()
def add_circle(x: float, y: float, radius: float, z: float = 0.0) -> str:
    """Crea un cerchio con centro (x, y, z) e raggio positivo."""
    if radius <= 0:
        raise ValueError("Il raggio deve essere maggiore di zero.")

    def create(doc: object) -> str:
        doc.ModelSpace.AddCircle(array("d", [x, y, z]), radius)
        return f"Cerchio creato in ({x}, {y}, {z}), raggio {radius}."

    return _with_document(create)


@server.tool()
def add_text(text: str, x: float, y: float, height: float, z: float = 0.0) -> str:
    """Inserisce testo nel disegno all'altezza indicata."""
    if not text.strip():
        raise ValueError("Il testo non può essere vuoto.")
    if height <= 0:
        raise ValueError("L'altezza deve essere maggiore di zero.")

    def create(doc: object) -> str:
        doc.ModelSpace.AddText(text, array("d", [x, y, z]), height)
        return f"Testo inserito in ({x}, {y}, {z})."

    return _with_document(create)


@server.tool()
def save_drawing(path: str = "") -> str:
    """Salva il documento attivo, eventualmente in un nuovo percorso."""
    def save(doc: object) -> str:
        if path.strip():
            destination = os.path.abspath(os.path.expandvars(os.path.expanduser(path)))
            doc.SaveAs(destination)
            return f"Disegno salvato in {destination}."
        doc.Save()
        return f"Disegno salvato: {doc.Name}."

    return _with_document(save)


if __name__ == "__main__":
    server.run()