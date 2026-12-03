# PDF to Editable Word (.docx) — Web App

Online web interface for the PDFtoDOCX converter, reusing `converter.py` directly so converted `.docx` output matches the desktop `.exe` (including `C:\Windows\Fonts` resolution and offline Windows WinRT OCR).

## Usage

1. Double-click `start.bat` (or run `powershell -ExecutionPolicy Bypass -File start.ps1`).
2. Wait a few seconds for the terminal to print the public `https://*.trycloudflare.com` URL (also written to `public_url.txt`).
3. Open that URL from any browser to upload PDFs and download `.docx` files.
4. Keep the window open while using the web app; press `Ctrl+C` (or close the window) to stop the server and tunnel.

To run locally only without a tunnel:

```powershell
python server.py --host 127.0.0.1 --port 8765 --retention-hours 6
```

## How Large PDFs Work

Cloudflare Quick Tunnels enforce a 100 MB per-request body limit. The web app slices every PDF in the browser into 2 MiB chunks (`PUT /api/uploads/<id>?offset=...`) with automatic retry and offset resync, so PDFs have no fixed upload size cap beyond available disk space and RAM.

## Important Caveats

- **PC must stay on**: The server and tunnel run on this Windows machine. Closing `start.bat` or putting the PC to sleep takes the link offline.
- **URL changes on restart**: Cloudflare Quick Tunnels generate a new random `https://*.trycloudflare.com` URL every time `start.bat` is restarted. For a permanent URL, create a free Cloudflare account and configure a named tunnel (`cloudflared tunnel create ...`).
- **No password protection**: Anyone who has the active link can upload PDFs and use this PC to convert them.
- **Memory & disk**: Size is limited only by this PC's disk space and 12 GB RAM. Large PDFs at `300 DPI` consume substantial memory; selecting `150 DPI (Smallest File)` reduces RAM and output size.
- **Retention**: Uploaded PDFs and generated `.docx` files are stored under `jobs/` and automatically deleted after 6 hours of inactivity (and `jobs/` is wiped on server startup).
