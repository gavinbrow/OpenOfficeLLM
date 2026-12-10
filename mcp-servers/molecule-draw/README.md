# molecule-draw

A local MCP server that draws chemical structures. It takes a SMILES string, renders the
2D structure with [RDKit](https://github.com/rdkit/rdkit), and returns the picture as a
PNG so the OpenOfficeLLM assistant can put molecule images in front of the user.

## The tool

The server exposes one tool:

```
draw_molecule(smiles: string, width = 700, height = 500, legend = "")
```

A call returns two content blocks:

- **text**: the canonical SMILES, the molecular formula and the molecular weight, one per
  line
- **image**: the structure diagram as `image/png`

`width` and `height` are in pixels and are clamped to the range 100–2000; when a value is
clamped, the text block says so. `legend` is drawn under the structure when given. A
SMILES string that RDKit cannot parse produces a tool error (`isError: true`) whose
message contains `Invalid SMILES`.

## Setup

You need Python 3.10 or newer. Keep the two dependencies in their own virtual environment:

```powershell
python -m venv "$env:LOCALAPPDATA\OpenOfficeLLM\mcp-venv"
& "$env:LOCALAPPDATA\OpenOfficeLLM\mcp-venv\Scripts\python.exe" -m pip install -r mcp-servers/molecule-draw/requirements.txt
```

## Running

The server speaks MCP over stdio: JSON-RPC in on stdin, JSON-RPC out on stdout, logs on
stderr. It is launched by an MCP client, with this command line:

```powershell
& "$env:LOCALAPPDATA\OpenOfficeLLM\mcp-venv\Scripts\python.exe" "C:\path\to\OpenOfficeLLM\mcp-servers\molecule-draw\server.py"
```

## OpenOfficeLLM configuration

In the assistant, open **Settings → MCP servers → Add server**, pick **Local command**,
and fill in the name, command and arguments from the command line above. Tools from MCP
servers are off by default, so tick `draw_molecule` once the server is listed. The same
server can be written straight into the `settings.mcpServers` array of
`%APPDATA%\OpenOfficeLLM\config.json`:

```json
{
  "id": "molecule-draw",
  "name": "molecule-draw",
  "transport": "stdio",
  "command": "C:\\Users\\<you>\\AppData\\Local\\OpenOfficeLLM\\mcp-venv\\Scripts\\python.exe",
  "args": ["C:\\Users\\<you>\\Projects\\OpenOfficeLLM\\mcp-servers\\molecule-draw\\server.py"],
  "enabled": true
}
```

`id` becomes part of the tool name the model sees, so it has to stay lowercase with
dashes.

## Status

OpenOfficeLLM's MCP client currently forwards only the text block of a tool result to the
model (`packages/host/src/mcp/client.ts`). The assistant can already read the SMILES,
formula and molecular weight; getting the PNG into a document needs a host-side change to
pass image content through.
