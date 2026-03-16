# Meeting Availability Finder

A web application that integrates with Microsoft 365 (Outlook / Teams) calendars to find common available meeting times across team members. Select participants, choose a meeting duration, and get copy-paste ready time slots grouped by date.

## Features

- **Microsoft 365 Integration** — Connects to Outlook/Teams calendars via Microsoft Graph API
- **Multi-participant Scheduling** — Search and select multiple team members to check their availability
- **Flexible Duration** — Choose from 15, 30, 60, or 120 minute meeting slots
- **Configurable Work Hours** — Set custom working hours and timezone
- **Copy-Paste Output** — Results formatted as "Day of Week, Date" followed by available time slots, ready to paste into emails or chats
- **Visual + Text Views** — Toggle between a visual card view and plain text output

## Prerequisites

- Python 3.10+
- A Microsoft 365 organization account (work/school)
- An Azure AD App Registration (see below)

## Azure AD App Setup

1. Go to [Azure Portal](https://portal.azure.com) > **Azure Active Directory** > **App registrations** > **New registration**

2. Configure the registration:
   - **Name**: `Meeting Availability Finder` (or your preferred name)
   - **Supported account types**: Accounts in this organizational directory only (Single tenant)
   - **Redirect URI**: Web — `http://localhost:5000/auth/callback`

3. After creation, note the **Application (client) ID** and **Directory (tenant) ID**

4. Go to **Certificates & secrets** > **New client secret** — save the secret value

5. Go to **API permissions** > **Add a permission** > **Microsoft Graph** > **Delegated permissions**, and add:
   - `User.Read`
   - `User.ReadBasic.All`
   - `Calendars.Read`
   - `Calendars.Read.Shared`

6. Click **Grant admin consent** (requires admin privileges)

## Installation

```bash
# Clone the repository
git clone <your-repo-url>
cd aiaranslam

# Create a virtual environment
python3 -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate

# Install dependencies
pip install -r requirements.txt

# Copy and configure environment variables
cp .env.example .env
# Edit .env with your Azure AD credentials
```

## Configuration

Edit the `.env` file with your Azure AD app registration values:

```
AZURE_CLIENT_ID=<your-application-client-id>
AZURE_CLIENT_SECRET=<your-client-secret>
AZURE_TENANT_ID=<your-directory-tenant-id>
FLASK_SECRET_KEY=<a-random-secret-string>
```

## Usage

```bash
# Start the application
python app.py
```

Open your browser to [http://localhost:5000](http://localhost:5000).

### Workflow

1. **Sign in** with your Microsoft 365 account
2. **Select meeting duration** — 15, 30, 60, or 120 minutes
3. **Search and add team members** — type a name or email to find colleagues
4. **Set date range and work hours** — defaults to today through next week, 9 AM - 5 PM
5. **Click "Find Available Times"** — the app checks all selected calendars
6. **View results** — switch between Visual View and Copy-Paste Text
7. **Copy to clipboard** — click the button or select the text to copy

### Output Format

The copy-paste output looks like:

```
Monday, March 16, 2026
  9:00 AM - 10:30 AM
  1:00 PM - 2:00 PM
  3:30 PM - 5:00 PM

Tuesday, March 17, 2026
  9:00 AM - 11:00 AM
  2:00 PM - 4:30 PM
```

## Production Deployment

For production use, run with gunicorn:

```bash
gunicorn app:app --bind 0.0.0.0:5000 --workers 4
```

Update your Azure AD app redirect URI to match your production domain.

## Technical Details

- **Backend**: Python / Flask
- **Authentication**: MSAL (Microsoft Authentication Library)
- **Calendar API**: Microsoft Graph `getSchedule` endpoint
- **Frontend**: Vanilla HTML/CSS/JavaScript (no build step required)
- **Availability Logic**: Checks free/busy data at 15-minute granularity, merges consecutive free slots, filters to working hours and weekdays only
