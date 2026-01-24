"""Configuration - using simple approach for settings."""
import os
from dotenv import load_dotenv

load_dotenv()

# Azure Entra ID
AZURE_TENANT_ID = os.getenv("AZURE_TENANT_ID", "")
AZURE_CLIENT_ID = os.getenv("AZURE_CLIENT_ID", "")
AZURE_CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET", "")

# Azure Bot Framework
BOT_APP_ID = os.getenv("BOT_APP_ID", "")
BOT_APP_PASSWORD = os.getenv("BOT_APP_PASSWORD", "")

# Application
APP_BASE_URL = os.getenv("APP_BASE_URL", "http://localhost:8000")
PORT = int(os.getenv("PORT", "8000"))

# Default organizer
DEFAULT_ORGANIZER_USER_ID = os.getenv("DEFAULT_ORGANIZER_USER_ID", "")

# Logging
LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO")

# Graph API
GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
GRAPH_AUTHORITY = f"https://login.microsoftonline.com/{AZURE_TENANT_ID}"
GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]
