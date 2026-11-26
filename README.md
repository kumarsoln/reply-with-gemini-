# Reply with Gemini — Outlook Add-in (macOS & Web)

Draft and insert email replies inside Microsoft Outlook using the Google Gemini API.

## Files Included
- `manifest.xml` — Outlook Add-in manifest (Read & Compose modes)
- `taskpane.html`, `taskpane.css`, `taskpane.js` — Add-in UI & Gemini REST integration
- `server.py` / `start.command` — Local HTTPS server using built-in Python 3 & OpenSSL (no Node.js required)
- `assets/` — Add-in icons

## Setup on macOS

1. **Unzip** this folder anywhere on your Mac (for example, `~/Documents/gemini-outlook-addin`).
2. **Start the local HTTPS server** by double-clicking `start.command` (or running `python3 server.py` in Terminal).
3. **Trust the local certificate (one-time)** when `server.py` creates `localhost.crt`:
   ```bash
   sudo security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain /path/to/localhost.crt
   ```
   *(Outlook's WebView blocks untrusted `https://localhost` certificates and shows "Add-in Error" if this step is skipped.)*
4. **Sideload `manifest.xml` into Outlook**:
   - Open `https://aka.ms/olksideload` in your browser (per [Microsoft's sideloading guide](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing)).
   - In the **Add-Ins for Outlook** dialog, go to **My add-ins** -> **Custom Addins** -> **Add a custom add-in** -> **Add from File...**
   - Select `manifest.xml` and click **Install**.
5. **Use in Outlook for Mac**:
   - Open any email (like in your Reading Pane) and click **Apps** (or `...`) -> **Reply with Gemini**.
   - Click the gear icon (`⚙`), paste your [Google AI Studio API key](https://aistudio.google.com/apikey), and click **Save Settings**.
   - Choose a tone/intent (or type custom instructions), click **Generate Reply**, and click **Open Reply with Draft**.
