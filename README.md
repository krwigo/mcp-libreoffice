# LibreOffice MCP Server

MCP server to manipulate LibreOffice via uno.

Tested with `OpenAI Codex (v0.63.0)`, `Python 3.14.0`, and `LibreOffice 25.8.2.1`.

# LibreOffice

```
"C:\Program Files\LibreOffice\program\soffice" --headless --accept="socket,host=0.0.0.0,port=2002;urp;" --nologo --nodefault --norestore --nofirststartwizard
```

# MCP

```
"C:\Program Files\LibreOffice\program\python" -m pip install -r requirements.txt
"C:\Program Files\LibreOffice\program\python" main.py --bind 0.0.0.0 --port 8765
```

# Codex

```
codex mcp add libreoffice --url http://192.168.2.20:8765/
```

# Claude

```
claude mcp add --transport http libreoffice http://192.168.2.20:8765/
```

# Chocolatey

```
choco install python3 libreoffice-still
```

# Apt

```
apt install python3 python3-uno libreoffice
```

# Media

![codex](media/codex.png)
![mcp](media/mcp.png)
