# OneTap Calendar Reminder MCP

A stateless, zero-database, zero-configuration **Model Context Protocol (MCP)** server built with [FastMCP](https://github.com/jlowin/fastmcp). It transforms any meeting, reminder, or unstructured text schedule into universal **RFC 5545 `.ics` calendar files** along with **1-click Google Calendar and Outlook Web quick-add links**.

Designed for free public cloud deployment and seamless integration as a **Claude Custom Connector**, it works across **Android, iOS, macOS, Windows, and Linux** without requiring user OAuth, calendar API keys, or `.env` secrets.

---

## Key Features

- **Zero Setup & Stateless:** No database, API keys, or environment secrets required.
- **Automatic Device Timezone (`LOCAL` Default):** Uses RFC 5545 floating timestamps by default so events open in the recipient device's local timezone automatically, while also supporting explicit IANA zones (`Asia/Kolkata`, `America/New_York`, `Europe/London`, `UTC`) and common shortcuts (`IST`, `EST`, `PST`, `GST`).
- **Universal `.ics` + 1-Click Web Links:** Every generated event returns a downloadable `.ics` payload (compatible with Apple Calendar, Google Calendar, Outlook, Samsung Calendar, and Thunderbird) plus direct Google Calendar and Outlook Web URLs.
  > **Note on Reminders:** Opening the downloaded `.ics` file imports all custom alert reminders (`VALARM`) directly into your calendar app, whereas 1-click browser links use your calendar's default notification setting.
- **Multi-Event Schedule Bundling:** Pack an entire exam datesheet, multi-day trip itinerary, or conference agenda into a single `.ics` file for one-tap import.
- **Full Recurrence (`RRULE`) & Multi-Reminder Support:** Create `DAILY`, `WEEKLY`, `MONTHLY`, or `YEARLY` reminders with custom weekday filters (`MO`, `WE`, `FR`), occurrence counts, end dates, and multiple `VALARM` alerts.

---

## Project Structure

```text
One-Tap-Calendar-Reminder-MCP-Server/
├── .github/                                     # GitHub workflows and repository configs
├── src/
│   └── fastmcp_server_calendar_reminder_mcp/
│       └── __init__.py                          # Package initializer
├── .gitignore                                   # Git ignore rules
├── .python-version                              # Pinned Python version for uv
├── main.py                                      # FastMCP server entrypoint (tools, resource, prompt)
├── pyproject.toml                               # Project metadata and uv dependencies
├── requirements.txt                             # Standard dependencies for cloud deployment
└── README.md                                    # Project documentation
```

---

## Free Cloud Deployment (FastMCP Cloud / Horizon)

You can deploy this MCP server for free in under two minutes using **FastMCP Cloud (Prefect Horizon)**:

1. Push or fork this repository to your GitHub account (`https://github.com/Amaan7040/One-Tap-Calendar-Reminder-MCP-Server`).
2. Go to **[https://horizon.prefect.io/](https://horizon.prefect.io/)** and sign in with GitHub.
3. Click **Deploy Server** and select your repository.
4. Fill in the deployment settings:

| Setting | Value |
| :--- | :--- |
| **Server name** | `onetap-calendar-reminder` *(or any unique slug)* |
| **Entrypoint** | `main.py` |
| **Environment Variables** | Leave blank *(none required)* |

5. Click **Deploy Server**. Once deployed, your live MCP endpoint will be:
   ```text
   https://<your-server-name>.fastmcp.app/mcp
   ```
6. **Enable Public Access (Important):** Open your server's **Settings / Access** section in Horizon and switch visibility from **Private** to **Public** (unauthenticated access) so Claude can connect without triggering a `401 Unauthorized` sign-in error.

*(Alternative Hosting: You can also deploy this repo on **Render**, **Railway**, or **Google Cloud Run** using `pip install -r requirements.txt` as the build command and `python main.py` as the start command—the `PORT` variable is detected automatically.)*

---

## Connecting to Claude Desktop App (Custom Connector)

Once your server is live on `https://horizon.prefect.io/`, connect it to the **Claude Desktop** app:

1. Open the **Claude Desktop** app on Windows or macOS.
2. Go to **Settings → Connectors** *(or click **Plugins** in the left sidebar)*.
3. Click **Add Custom Connector**.
4. Enter the connector details:
   - **Name:** `OneTap Calendar Reminder`
   - **Remote MCP Server URL:**
     ```text
     https://<your-server-name>.fastmcp.app/mcp
     ```
5. Leave the OAuth / authentication fields blank and click **Add** (click **Connect** if it appears under *Not active*).
6. Open any chat, enable **OneTap Calendar Reminder** from the **Tools / Connectors** menu, and ask Claude to set reminders or generate calendar invites.

---

## Local Setup & Testing

### 1. Prerequisites
- Python **3.10+**
- [`uv`](https://docs.astral.sh/uv/) (recommended) or `pip`

### 2. Clone & Install Dependencies
```bash
git clone [https://github.com/Amaan7040/One-Tap-Calendar-Reminder-MCP-Server.git](https://github.com/Amaan7040/One-Tap-Calendar-Reminder-MCP-Server.git)
cd One-Tap-Calendar-Reminder-MCP-Server
uv add fastmcp tzdata
```
*(Or with `pip`: `pip install -r requirements.txt`)*

### 3. Run the MCP Server (HTTP Mode)
```bash
uv run python main.py
```
By default, the HTTP MCP server starts at `http://0.0.0.0:8000/mcp`.

To run on a custom port (e.g., `9000`):
```powershell
# PowerShell (Windows)
$env:PORT=9000; uv run python main.py
```
```bash
# Bash (Linux / macOS)
PORT=9000 uv run python main.py
```

### 4. Test with FastMCP Inspector
```bash
uv run fastmcp dev inspector main.py
```

---

## MCP Capabilities Reference

### Tools (`@mcp.tool`)

| Tool Name | Purpose | Key Parameters |
| :--- | :--- | :--- |
| `create_single_event` | Generates an `.ics` invite and Google/Outlook links for one event or reminder. | `title`, `start_datetime`, `end_datetime`, `duration_minutes`, `timezone_name`, `all_day`, `description`, `location`, `meeting_url`, `reminders_minutes`, `attendees`, `category`, `busy_status` |
| `create_multi_event_schedule` | Bundles multiple `ScheduleEventItem` entries into a single `.ics` file. | `schedule_name`, `events` (list of event objects), `timezone_name` |
| `create_recurring_event` | Creates repeating reminders/events using RFC 5545 `RRULE` rules. | `title`, `start_datetime`, `frequency` (`DAILY`/`WEEKLY`/`MONTHLY`/`YEARLY`), `interval`, `days_of_week`, `count`, `until_date`, `reminders_minutes` |
| `inspect_ics_content` | Validates raw `.ics` content and returns a structured event summary. | `ics_text` |

### Resource (`@mcp.resource`)

- **`calendar://presets`**: Exposes a JSON reference of supported timezone modes (`LOCAL`), shortcuts (`IST`, `EST`, `PST`, `UTC`, etc.), reminder offset presets (`0`, `10`, `15`, `30`, `60`, `1440` minutes), and valid weekday codes (`MO`–`SU`).

### Prompt (`@mcp.prompt`)

- **`text_to_calendar_schedule`**: A ready-to-use prompt template that extracts dates, times, and locations from unstructured text (such as exam timetables, emails, or trip plans) and generates a downloadable `.ics` file.

---

## Example Prompts to Use in Claude

- **Single Reminder / Meeting:**
  > *"Set a calendar reminder for a Project Demo tomorrow from 4:00 PM to 4:45 PM with alerts 15 minutes and 1 hour before, plus Google Meet link `https://meet.google.com/abc-defg-hij`."*
- **Multi-Event Datesheet / Trip Plan:**
  > *"Turn this exam schedule into a single calendar file: Operating Systems on 2026-12-20 at 10:00 AM (3 hours), Computer Networks on 2026-12-23 at 10:00 AM (3 hours), and AI Lab Viva on 2026-12-26 at 2:00 PM (2 hours)."*
- **Recurring Routine:**
  > *"Create a recurring calendar reminder for Team Standup every Monday, Wednesday, and Friday at 9:30 AM for 30 minutes, repeating for 12 sessions."*
- **Cross-Timezone Call:**
  > *"Create a calendar invite for a client call on 2026-12-22 at 6:00 PM EST for 45 minutes."*

---