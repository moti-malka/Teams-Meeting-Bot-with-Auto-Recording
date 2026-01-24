# Teams Meeting Bot with Auto-Recording

A Microsoft Teams bot that creates meetings with automatic recording, joins them as a participant, and automatically exits when alone.

## 🌟 Features

- **Admin Dashboard**: Modern web UI for managing meetings and bot operations
- **Create Teams Meetings**: Programmatically create meetings with automatic recording
- **Auto-Join & Auto-Exit**: Bot joins meetings and exits automatically when left alone (60-second grace period)
- **Meeting Management**: View, manage, and exit from active meetings via dashboard
- **Cleanup Tools**: Discover and exit from stuck meetings using Microsoft Graph API
- **REST API**: Full REST API for meeting and call operations

## 🏗️ Tech Stack

- **Backend**: Python 3.10 + FastAPI
- **Authentication**: MSAL Client Credentials Flow
- **APIs**: Microsoft Graph v1.0 (Online Meetings & Cloud Communications)
- **Bot Service**: Azure Bot Service
- **Frontend**: Modern responsive admin dashboard

## 📋 Prerequisites

- Microsoft 365 tenant with Teams
- Azure subscription
- Admin permissions for app registration
- Python 3.10+
- ngrok (for local development)

---

## 🚀 Quick Start

### 1. Install Dependencies

```bash
cd mobillay
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

### 2. Azure Configuration

#### Create App Registration

1. Go to [Azure Portal](https://portal.azure.com) → **Microsoft Entra ID** → **App registrations**
2. **New registration** → Name: `Teams-Meeting-Bot`
3. **Account type**: "Accounts in this organizational directory only" (Single tenant)
4. Save: **Application (client) ID** and **Directory (tenant) ID**

#### Create Client Secret

1. **Certificates & secrets** → **New client secret**
2. Copy the **Value** immediately (you can't see it again!)

#### Add Permissions

1. **API permissions** → **Add a permission** → **Microsoft Graph** → **Application permissions**
2. Add these permissions:
   - `Calls.JoinGroupCall.All`
   - `Calls.Initiate.All`
   - `Calls.InitiateGroupCall.All`
   - `OnlineMeetings.ReadWrite.All`
3. **Grant admin consent**

#### Create Azure Bot

1. Create **Azure Bot** resource
2. Use existing app registration (enter your Client ID and Tenant ID)
3. Configure endpoints:
   - Messaging: `https://your-ngrok-url/api/messages`
   - Calling webhook: `https://your-ngrok-url/api/graph/calls/callback`
4. Enable **Teams** channel

#### Application Access Policy

```powershell
Install-Module -Name ExchangeOnlineManagement
Connect-ExchangeOnline

New-CsApplicationAccessPolicy -Identity "Teams-Bot-Policy" `
  -AppIds "YOUR_CLIENT_ID" `
  -Description "Allow bot to create meetings"

Grant-CsApplicationAccessPolicy -PolicyName "Teams-Bot-Policy" `
  -Identity "user@yourdomain.com"
```

### 3. Get Organizer User ID

```bash
az ad user show --id "user@yourdomain.com" --query id -o tsv
```

### 4. Configure Environment

Create `.env` file:

```bash
AZURE_TENANT_ID=your-tenant-id
AZURE_CLIENT_ID=your-client-id
AZURE_CLIENT_SECRET=your-secret
BOT_APP_ID=your-client-id
BOT_APP_PASSWORD=your-secret
DEFAULT_ORGANIZER_USER_ID=organizer-object-id
APP_BASE_URL=https://your-ngrok-url.ngrok-free.app
```

### 5. Run

```bash
# Terminal 1: Start ngrok
ngrok http 8000

# Terminal 2: Start bot
python main.py

# Access dashboard
# Open http://localhost:8000
```

---

## 🎯 Admin Dashboard

Access the dashboard at **http://localhost:8000**

### Features

**📊 Dashboard**
- Live statistics (active calls, established, establishing)
- Bot status monitoring
- Active meetings overview table

**📞 Active Meetings**
- Full meeting details table
- Per-meeting actions (View, Exit)
- Exit all meetings at once
- Join meeting links

**➕ Create Meeting**
- Create new Teams meetings with auto-recording
- Set subject, start/end times
- Get join URL instantly

**🔗 Join Meeting**
- Join existing meetings by URL
- Bot automatically joins as participant

**🧹 Cleanup Tools**
- **Discover Calls**: Query Microsoft Graph for active calls
- **Join & Exit**: Clean up stuck meetings from previous sessions
- **Manual Exit**: Force exit by call ID
- **Discover & Exit All**: Find and exit all stuck meetings

### Auto-Exit Feature

The bot automatically exits meetings when left alone:
1. Detects when only system bots remain (excludes TeamsRecorder, etc.)
2. Starts 60-second grace period timer
3. If someone joins during grace period, timer is cancelled
4. If still alone after 60 seconds, bot exits automatically

---

## 📡 API Reference

### Create Meeting

```bash
POST /api/meetings
Content-Type: application/json

{
  "subject": "Team Sync",
  "start_datetime": "2026-01-24T15:00:00Z",
  "end_datetime": "2026-01-24T16:00:00Z"
}
```

### Join Meeting

```bash
POST /api/join
Content-Type: application/json

{
  "join_web_url": "https://teams.microsoft.com/l/meetup-join/..."
}
```

### List Active Calls

```bash
GET /api/calls
```

### Get Call Status

```bash
GET /api/calls/{call_id}
```

### Exit Call

```bash
DELETE /api/calls/{call_id}
```

### Exit All Calls

```bash
POST /api/calls/exit-all
```

### Discover Active Calls

```bash
GET /api/calls/discover
```

### Join and Immediately Exit

```bash
POST /api/join-and-exit
Content-Type: application/json

{
  "join_web_url": "https://teams.microsoft.com/meet/..."
}
```

---

## 🔧 Environment Variables

| Variable | Description |
|----------|-------------|
| `AZURE_TENANT_ID` | Microsoft Entra tenant ID |
| `AZURE_CLIENT_ID` | App registration client ID |
| `AZURE_CLIENT_SECRET` | App secret value |
| `BOT_APP_ID` | Same as AZURE_CLIENT_ID |
| `BOT_APP_PASSWORD` | Same as AZURE_CLIENT_SECRET |
| `DEFAULT_ORGANIZER_USER_ID` | Azure AD Object ID of meeting organizer |
| `APP_BASE_URL` | Public HTTPS URL (ngrok or App Service) |

---

## 🔍 Troubleshooting

**Authentication errors (401)**
- Verify client ID, secret, and tenant ID in `.env`
- Check secret hasn't expired

**Failed to create meeting (403)**
- Ensure Application Access Policy is configured
- Verify user has Teams license

**Bot won't join meeting**
- Check app is single-tenant (not multi-tenant)
- Verify permissions are granted
- Check ngrok URL is in bot configuration

**Callbacks not working**
- Ensure ngrok URL is HTTPS
- Update bot endpoints in Azure portal
- Test callback endpoint accessibility

**Bot stuck in old meetings**
- Use "Join & Exit" feature in Cleanup Tools
- Paste the Teams meeting join URL
- Bot will join and immediately exit

---

## 📚 Logs

Bot logs to `/tmp/bot.log`:

```bash
# View logs
tail -f /tmp/bot.log

# Check specific events
tail -f /tmp/bot.log | grep -E "(established|Recording|alone|exit)"
```

---

## 🚀 Production Deployment

### Azure App Service

```bash
# Deploy
az webapp up --name teams-meeting-bot --runtime PYTHON:3.10

# Configure environment
az webapp config appsettings set \
  --name teams-meeting-bot \
  --settings @.env

# Update bot endpoints with App Service URL
```

**Remember to**:
- Update `APP_BASE_URL` in configuration
- Update bot endpoints in Azure portal
- Use Azure Key Vault for secrets in production

---

## 📝 Notes

- **Recording**: Uses Teams native cloud recording (`recordAutomatically: true`)
- **Media**: Service-hosted media (Microsoft handles audio/video)
- **Single-tenant only**: Cloud Communications API requires single-tenant apps
- **Auto-exit**: 60-second grace period before exiting when alone
- **Cleanup tools**: Use for meetings where bot is stuck from previous sessions

---

## 📖 Resources

- [Microsoft Graph Cloud Communications](https://learn.microsoft.com/graph/cloud-communications-concept-overview)
- [Teams Bots Overview](https://learn.microsoft.com/microsoftteams/platform/bots/calls-and-meetings/calls-meetings-bots-overview)
- [Application Access Policy](https://learn.microsoft.com/graph/cloud-communication-online-meeting-application-access-policy)

---

## 📝 License

MIT
