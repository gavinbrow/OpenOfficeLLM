from mcp.server.mcpserver import MCPServer, Image
from mcp.server.mcpserver.exceptions import ToolError
from rdkit import Chem
from rdkit.Chem import Descriptors, rdMolDescriptors
from rdkit.Chem.Draw import rdMolDraw2D

MIN_SIZE = 100
MAX_SIZE = 2000

server = MCPServer(name="molecule-draw")


def clamp_size(name: str, value: int) -> tuple[int, str | None]:
    clamped = max(MIN_SIZE, min(MAX_SIZE, value))
    if clamped == value:
        return clamped, None
    return clamped, f"{name} clamped to {clamped} px (allowed range {MIN_SIZE}-{MAX_SIZE})"


@server.tool()
def draw_molecule(
    smiles: str, width: int = 700, height: int = 500, legend: str = ""
) -> list[str | Image]:
    """Render a molecule given as a SMILES string and return it as a PNG image.

    The result also lists the canonical SMILES, the molecular formula and the
    molecular weight. Call this when the user asks to see or insert the
    structure of a molecule.
    """
    mol = Chem.MolFromSmiles(smiles)
    if mol is None or mol.GetNumAtoms() == 0:
        raise ToolError(f"Invalid SMILES: {smiles!r} could not be parsed as a molecule")

    width, width_note = clamp_size("width", width)
    height, height_note = clamp_size("height", height)

    lines = (
        f"Canonical SMILES: {Chem.MolToSmiles(mol)}",
        f"Formula: {rdMolDescriptors.CalcMolFormula(mol)}",
        f"Molecular weight: {Descriptors.MolWt(mol):.2f}",
        width_note,
        height_note,
    )
    text = "\n".join(line for line in lines if line is not None)

    mol = rdMolDraw2D.PrepareMolForDrawing(mol)
    drawer = rdMolDraw2D.MolDraw2DCairo(width, height)
    if legend:
        drawer.DrawMolecule(mol, legend=legend)
    else:
        drawer.DrawMolecule(mol)
    drawer.FinishDrawing()

    return [text, Image(data=drawer.GetDrawingText(), format="png")]


if __name__ == "__main__":
    server.run(transport="stdio")
