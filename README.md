# Teams Meeting Bot with Auto-Recording

A Microsoft Teams bot that creates meetings with automatic recording and joins them as a participant using Microsoft Graph Cloud Communications API.

## 🌟 Features

- **Create Teams Meetings**: Programmatically create Microsoft Teams meetings with automatic recording
- **Auto-Recording**: Meetings are automatically recorded when created (using `recordAutomatically: true`)
- **Bot Joins Meetings**: Bot can join meetings as a participant using Graph Cloud Communications
- **Call Lifecycle Management**: Track call states (establishing, established, terminated)
- **REST API**: Full REST API for meeting and call operations
- **Real-time Notifications**: Receive call lifecycle notifications from Microsoft Graph

## 🏗️ Architecture

- **Backend**: Python 3.10 + FastAPI
- **Authentication**: MSAL (Microsoft Authentication Library) - Client Credentials Flow
- **APIs**: Microsoft Graph v1.0 (Online Meetings & Cloud Communications)
- **Bot Service**: Azure Bot Service (registration-only, no Bot SDK required)
- **Deployment**: Local development with ngrok or Azure App Service

## 📋 Prerequisites

- Microsoft 365 tenant with Teams
- Azure subscription  
- Admin permissions (for app registration and consent)
- Python 3.10+
- A public HTTPS endpoint (ngrok for development, App Service for production)

---

## 🚀 Setup Guide

### Step 1: Clone and Install

```bash
git clone <your-repo>
cd mobillay
python3 -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
pip install -r requirements.txt
```

### Step 2: Azure Setup

#### A. Create App Registration (Microsoft Entra ID)

1. Go to [Azure Portal](https://portal.azure.com) → **Microsoft Entra ID** → **App registrations**
2. Click **New registration**
3. Name: `Teams-Meeting-Bot`
4. **Supported account types**: Select **"Accounts in this organizational directory only (Single tenant)"**
   - ⚠️ **Critical**: Must be single-tenant for Cloud Communications API
5. Click **Register**
6. **Save these values**:
   - `Application (client) ID` → Your `AZURE_CLIENT_ID`
   - `Directory (tenant) ID` → Your `AZURE_TENANT_ID`

#### B. Create Client Secret

1. In your app registration → **Certificates & secrets**
2. Click **New client secret**
3. Description: `Bot Secret`, choose expiration
4. Click **Add**
5. **Copy the Value immediately** → Your `AZURE_CLIENT_SECRET`
   - ⚠️ You cannot see this again!

#### C. Add Microsoft Graph Permissions

1. In your app registration → **API permissions**
2. Click **Add a permission** → **Microsoft Graph** → **Application permissions**
3. Add these permissions:
   - `Calls.JoinGroupCall.All`
   - `Calls.Initiate.All`
   - `Calls.InitiateGroupCall.All`
   - `OnlineMeetings.ReadWrite.All`
4. Click **Grant admin consent for [Your Tenant]**
5. Verify all show "Granted" status

#### D. Create Azure Bot Service

1. Azure Portal → **Create a resource** → **Azure Bot**
2. **Bot handle**: `teams-meeting-bot` (must be globally unique)
3. **Microsoft App ID**: Select **"Use existing app registration"**
4. **App ID**: Enter your `AZURE_CLIENT_ID`
5. **App tenant ID**: Enter your `AZURE_TENANT_ID`
6. Click **Create**

#### E. Configure Bot Endpoints

1. In Azure Bot → **Configuration**
2. **Messaging endpoint**: `https://your-ngrok-url.ngrok-free.app/api/messages`
3. **Calling webhook**: `https://your-ngrok-url.ngrok-free.app/api/graph/calls/callback`
4. Click **Apply**

#### F. Enable Teams Channel

1. In Azure Bot → **Channels**
2. Click **Microsoft Teams** icon
3. Click **Save**

#### G. Configure Application Access Policy

Allows your app to create meetings on behalf of users.

```powershell
# Connect to Exchange Online
Install-Module -Name ExchangeOnlineManagement
Connect-ExchangeOnline

# Create policy
New-CsApplicationAccessPolicy -Identity "Teams-Bot-Policy" `
  -AppIds "YOUR_CLIENT_ID" `
  -Description "Allow bot to create meetings"

# Grant to organizer user
Grant-CsApplicationAccessPolicy -PolicyName "Teams-Bot-Policy" `
  -Identity "user@yourdomain.com"

# Verify
Get-CsApplicationAccessPolicy -Identity "Teams-Bot-Policy"
```

### Step 3: Get Meeting Organizer User ID

Get the Azure AD Object ID of the meeting organizer:

```bash
# Using Azure CLI
az ad user show --id "user@yourdomain.com" --query id -o tsv
```

Or from Azure Portal: **Microsoft Entra ID → Users → [User] → Object ID**

### Step 4: Configure Environment

Create `.env` file with your values:

```bash
# Azure App Registration
AZURE_TENANT_ID=7405fd8c-xxxx-xxxx-xxxx-xxxxxxxxxxxx
AZURE_CLIENT_ID=ea917d17-xxxx-xxxx-xxxx-xxxxxxxxxxxx
AZURE_CLIENT_SECRET=your-secret-value-here

# Bot Configuration (same as above)
BOT_APP_ID=ea917d17-xxxx-xxxx-xxxx-xxxxxxxxxxxx
BOT_APP_PASSWORD=your-secret-value-here

# Meeting Organizer (Azure AD Object ID, not email)
DEFAULT_ORGANIZER_USER_ID=18d8b7a6-xxxx-xxxx-xxxx-xxxxxxxxxxxx

# Public URL for callbacks
APP_BASE_URL=https://your-ngrok-url.ngrok-free.app
```

### Step 5: Run with ngrok (Local Development)

```bash
# Terminal 1: Start ngrok
ngrok http 8000

# Copy the HTTPS URL (e.g., https://abc123.ngrok-free.app)
# Update .env with APP_BASE_URL
# Update Azure Bot endpoints with ngrok URL

# Terminal 2: Start bot
python main.py
```

Bot logs to `/tmp/bot.log`:
```bash
tail -f /tmp/bot.log
```

---

## 🎯 API Usage

### Create Meeting with Auto-Recording

```bash
curl -X POST http://localhost:8000/api/meetings \
  -H "Content-Type: application/json" \
  -d '{
    "subject": "Team Sync",
    "start_datetime": "2026-01-23T15:00:00Z",
    "end_datetime": "2026-01-23T16:00:00Z"
  }'
```

Response:
```json
{
  "meeting_id": "MSoxOGQ4YjdhNi0wOTNkLTQyMjYt...",
  "join_web_url": "https://teams.microsoft.com/l/meetup-join/...",
  "subject": "Team Sync",
  "start_datetime": "2026-01-23T15:00:00Z",
  "end_datetime": "2026-01-23T16:00:00Z",
  "organizer": "18d8b7a6-093d-4226-b5e2-0e4f1404e264"
}
```

### Join Meeting

```bash
curl -X POST http://localhost:8000/api/join \
  -H "Content-Type: application/json" \
  -d '{
    "join_web_url": "https://teams.microsoft.com/l/meetup-join/..."
  }'
```

Response:
```json
{
  "call_id": "21004080-b601-4bed-81b6-72f7b9de93c9",
  "call_state": "establishing",
  "meeting_url": "...",
  "created_at": "2026-01-23T00:53:32.424173"
}
```

### Check Call Status

```bash
curl http://localhost:8000/api/calls/21004080-b601-4bed-81b6-72f7b9de93c9
```

### List All Calls

```bash
curl http://localhost:8000/api/calls
```

---

## 🔧 Configuration Reference

### Environment Variables

| Variable | Description | Example |
|----------|-------------|---------|
| `AZURE_TENANT_ID` | Microsoft Entra tenant ID | `7405fd8c-9db5-...` |
| `AZURE_CLIENT_ID` | App registration client ID | `ea917d17-7e9f-...` |
| `AZURE_CLIENT_SECRET` | App secret value | `abc~123...` |
| `BOT_APP_ID` | Same as `AZURE_CLIENT_ID` | `ea917d17-7e9f-...` |
| `BOT_APP_PASSWORD` | Same as `AZURE_CLIENT_SECRET` | `abc~123...` |
| `DEFAULT_ORGANIZER_USER_ID` | Azure AD Object ID | `18d8b7a6-093d-...` |
| `APP_BASE_URL` | Public HTTPS URL | `https://abc.ngrok-free.app` |

### Required Permissions

All are **Application permissions** (admin consent required):

| Permission | Purpose |
|------------|---------|
| `Calls.JoinGroupCall.All` | Join group calls and meetings |
| `Calls.Initiate.All` | Initiate outgoing calls |
| `Calls.InitiateGroupCall.All` | Initiate group calls |
| `OnlineMeetings.ReadWrite.All` | Create and manage meetings |

---

## 📖 How It Works

### Recording Implementation

This bot uses **Teams native cloud recording**:

1. **Create meeting** with `recordAutomatically: true`
2. **Teams automatically starts recording** when meeting begins
3. **Recording managed by Teams cloud** (not by the bot)
4. **Saved to OneDrive/SharePoint** of organizer after meeting ends

**Note**: The `updateRecordingStatus` API is only for **Compliance Recording bots** which require:
- Special permissions (`Calls.AccessMedia.All`)
- Real-time media processing infrastructure
- Different bot architecture

Our bot uses the simpler native Teams recording approach.

### Call Lifecycle

1. **Create** → Bot calls Graph API with `recordAutomatically: true`
2. **Join** → Bot calls `/communications/calls` to join meeting
3. **States**:
   - `establishing` → Connecting
   - `established` → Joined successfully (recording auto-starts)
   - `terminated` → Call ended
4. **Notifications** → Graph sends webhooks to `/api/graph/calls/callback`

Expected logs when bot joins:
```
✅ Call established - Teams will auto-record (recordAutomatically=true)
📹 Call 21004080-... - Recording managed by Teams
```

---

## 🧪 Testing

### Complete Test Flow

```bash
# 1. Start bot
python main.py

# 2. Create meeting
curl -X POST http://localhost:8000/api/meetings \
  -H "Content-Type: application/json" \
  -d '{
    "subject": "Test",
    "start_datetime": "2026-01-23T15:00:00Z",
    "end_datetime": "2026-01-23T16:00:00Z"
  }' | jq

# 3. Copy join_web_url and join
curl -X POST http://localhost:8000/api/join \
  -H "Content-Type: application/json" \
  -d '{"join_web_url": "PASTE_URL_HERE"}' | jq

# 4. Monitor logs
tail -f /tmp/bot.log | grep -E "(established|Recording|📹|✅)"

# 5. Check status
curl http://localhost:8000/api/calls | jq
```

---

## 🔍 Troubleshooting

### ❌ Authentication Failed

**Symptoms**: 401, invalid client, tenant errors

**Fix**:
- Verify `.env` values match Azure portal exactly
- Check client secret hasn't expired
- Ensure using secret **value**, not ID

### ❌ Failed to Create Meeting (403)

**Causes**:
- Application access policy not configured
- Organizer lacks Teams license
- Permissions not granted

**Fix**:
```powershell
# Verify policy
Get-CsApplicationAccessPolicy -Identity "Teams-Bot-Policy"

# Check user assignment
Get-CsOnlineUser -Identity "user@domain.com" | 
  Select-Object ApplicationAccessPolicy

# Re-grant if needed
Grant-CsApplicationAccessPolicy -PolicyName "Teams-Bot-Policy" `
  -Identity "user@domain.com"
```

### ❌ Failed to Join Meeting (403 Tenant Mismatch)

**Cause**: App configured as multi-tenant

**Fix**:
```bash
# Check app type
az ad app show --id YOUR_CLIENT_ID --query signInAudience

# Should be "AzureADMyOrg", if not:
az ad app update --id YOUR_CLIENT_ID --sign-in-audience AzureADMyOrg
```

### ❌ No Graph Callbacks

**Causes**:
- Callback URL not accessible
- Not HTTPS
- Wrong URL in bot config

**Fix**:
```bash
# Test accessibility
curl https://your-ngrok-url.ngrok-free.app/

# Test callback endpoint
curl -X POST https://your-ngrok-url.ngrok-free.app/api/graph/calls/callback \
  -H "Content-Type: application/json" \
  -d '{"test": true}'
```

Verify in Azure Bot Configuration:
- Messaging endpoint: `https://your-url/api/messages`
- Calling webhook: `https://your-url/api/graph/calls/callback`

### ❌ Recording Not Working

**Check**:
- Tenant allows recording (Teams admin center)
- User has recording permissions
- Meeting created with `recordAutomatically: true` (automatic in this bot)
- Recordings appear in OneDrive/SharePoint after meeting ends (not live)

### Setup Checklist

- [ ] App Registration created (single-tenant)
- [ ] Client secret generated and saved
- [ ] All 4 Graph permissions added and consented
- [ ] Azure Bot Service created
- [ ] Bot endpoints configured (messaging + calling webhook)
- [ ] Teams channel enabled
- [ ] Application access policy created and granted
- [ ] Organizer user Object ID obtained
- [ ] `.env` file created with all variables
- [ ] ngrok running (local) or App Service deployed
- [ ] Bot running (`python main.py`)

---

## 🐳 Docker

```bash
# Build
docker build -t teams-meeting-bot .

# Run
docker run -d -p 8000:8000 --env-file .env --name meeting-bot teams-meeting-bot

# Logs
docker logs -f meeting-bot
```

---

## ☁️ Azure Deployment

### Deploy to App Service

```bash
# Create App Service
az webapp up --name teams-meeting-bot --runtime PYTHON:3.10

# Configure environment variables
az webapp config appsettings set \
  --name teams-meeting-bot \
  --settings @.env

# View logs
az webapp log tail --name teams-meeting-bot
```

**Update after deployment**:
1. Get App Service URL: `https://teams-meeting-bot.azurewebsites.net`
2. Update Bot Configuration endpoints with App Service URL
3. Update `.env` `APP_BASE_URL`

---

## 📚 Resources

- [Microsoft Graph Cloud Communications](https://learn.microsoft.com/graph/cloud-communications-concept-overview)
- [Teams Calling & Meeting Bots](https://learn.microsoft.com/microsoftteams/platform/bots/calls-and-meetings/calls-meetings-bots-overview)
- [Create Call API](https://learn.microsoft.com/graph/api/application-post-calls)
- [Create Online Meeting](https://learn.microsoft.com/graph/api/application-post-onlinemeetings)
- [Application Access Policy](https://learn.microsoft.com/graph/cloud-communication-online-meeting-application-access-policy)

---

## 💡 Notes

- **Media**: Uses service-hosted media (Microsoft handles audio/video). For application-hosted media (bot processes streams), different setup required.
- **Production**: Implement Azure Key Vault for secrets, Application Insights for monitoring.
- **Costs**: Review pricing for Bot Service, App Service, and Graph API usage.
- **Single-tenant only**: Cloud Communications API requires single-tenant apps.

---

## 📝 License

MIT
