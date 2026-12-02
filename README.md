# Event Manager

Event Manager is a standalone workspace for building and editing checkout profiles from addresses, retail accounts, and cards. For optional AI editing, enter your API key in Settings.

## Run locally

Use Python 3.9 or newer. From this folder on macOS or Linux:

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python server.py
```

On Windows:

```powershell
py -3 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe server.py
```

Open [Event Manager](http://127.0.0.1:8789). Press Ctrl+C in the terminal to stop it.

The server listens on the computer running it. Use `--port 8770` if the default port is busy, or `--data-dir <folder>` to choose where it saves. Your encrypted workspace database and its key are saved together in `.event-manager` under your home folder by default. Keep both files together when backing up or moving the workspace.

## Build and export profiles

- In **Coordinator**, choose your address and card groups, then set the number of profiles to build. Use saved retail accounts or open **Custom list** to paste one email per line. It also accepts `email:password` and discards the password.
- In **Cleanup Crew**, create an event and list, then paste checkout emails under **Checkout accounts**. **Bulk** distributes selected addresses and card groups across the accounts up to the address limit. **Individual** lets you choose the address and card group for each account. Enter a nickname prefix to number the profiles using your own name.
- Custom emails and their profile settings are cached in this browser so you can reopen them. The workspace database stores your events and saved settings.
- In **People & addresses**, select **Placeholder** to import a CSV pool of temporary shipping addresses. Choose Placeholder in a list to distribute profiles across that pool. In **Cards**, the import dialog lets you choose a destination group and add a numbered label prefix when the CSV has no label column.
- Export from the **Profile sheet** in CSV, Excel, or AYCD JSON. Files save through your browser. Exported profile names are unique within each file, generated names use H or W for Home and Work, and Shikari exports format United States as `US`.
