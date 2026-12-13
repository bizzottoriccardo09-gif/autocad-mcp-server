import win32com.client
import pythoncom
from mcp.server.fastmcp import FastMCP

# Inizializza il server MCP
mcp = FastMCP("AutoCAD-Connector")


def get_acad():
    """Si collega all'istanza attiva di AutoCAD o ne avvia una nuova."""
    pythoncom.CoInitialize()
    try:
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
    except Exception:
        acad = win32com.client.Dispatch("AutoCAD.Application")
        acad.Visible = True
    return acad


def to_variant_point(x: float, y: float, z: float = 0.0):
    """Converte coordinate Python nel formato Variant richiesto da AutoCAD COM."""
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (x, y, z))


@mcp.tool()
def draw_line(x1: float, y1: float, x2: float, y2: float) -> str:
    """Disegna una linea 2D nel disegno attivo di AutoCAD."""
    try:
        acad = get_acad()
        doc = acad.ActiveDocument
        p1 = to_variant_point(x1, y1)
        p2 = to_variant_point(x2, y2)
        doc.ModelSpace.AddLine(p1, p2)
        doc.Regen(1)
        return f"Linea disegnata da ({x1}, {y1}) a ({x2}, {y2})."
    except Exception as e:
        return f"Errore durante il disegno della linea: {str(e)}"


@mcp.tool()
def draw_circle(x: float, y: float, radius: float) -> str:
    """Disegna un cerchio 2D nel disegno attivo di AutoCAD."""
    try:
        acad = get_acad()
        doc = acad.ActiveDocument
        center = to_variant_point(x, y)
        doc.ModelSpace.AddCircle(center, radius)
        doc.Regen(1)
        return f"Cerchio disegnato in ({x}, {y}) con raggio {radius}."
    except Exception as e:
        return f"Errore durante il disegno del cerchio: {str(e)}"


@mcp.tool()
def add_text(text: str, x: float, y: float, height: float = 2.5) -> str:
    """Inserisce una riga di testo nel disegno attivo di AutoCAD."""
    try:
        acad = get_acad()
        doc = acad.ActiveDocument
        insertion_point = to_variant_point(x, y)
        doc.ModelSpace.AddText(text, insertion_point, height)
        doc.Regen(1)
        return f"Testo '{text}' inserito in ({x}, {y})."
    except Exception as e:
        return f"Errore durante l'inserimento del testo: {str(e)}"


@mcp.tool()
def send_autocad_command(command: str) -> str:
    """Invia una stringa di comando diretta alla riga di comando di AutoCAD."""
    try:
        acad = get_acad()
        doc = acad.ActiveDocument
        # Aggiunge uno spazio finale per simulare la pressione del tasto Invio
        doc.SendCommand(f"{command} ")
        return f"Comando '{command}' inviato ad AutoCAD."
    except Exception as e:
        return f"Errore nell'invio del comando: {str(e)}"


if __name__ == "__main__":
    mcp.run()
