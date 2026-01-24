"""Authentication and Microsoft Graph client."""
import logging
from typing import Optional
import msal
import requests
import config_simple as config

logger = logging.getLogger(__name__)


class GraphAuthClient:
    """Handles Microsoft Graph authentication using MSAL."""
    
    def __init__(self):
        """Initialize the auth client."""
        self.tenant_id = config.AZURE_TENANT_ID
        self.client_id = config.AZURE_CLIENT_ID
        self.client_secret = config.AZURE_CLIENT_SECRET
        self.authority = config.GRAPH_AUTHORITY
        self.scope = config.GRAPH_SCOPE
        
        self._token_cache = None
        self._token_expiry = None
        
    def _get_msal_app(self) -> msal.ConfidentialClientApplication:
        """Create MSAL confidential client application."""
        return msal.ConfidentialClientApplication(
            self.client_id,
            authority=self.authority,
            client_credential=self.client_secret,
        )
    
    def get_access_token(self) -> str:
        """
        Get access token using client credentials flow.
        Caches token and reuses until expiry.
        """
        # Check if we have a valid cached token
        if self._token_cache and self._token_expiry:
            import time
            if time.time() < self._token_expiry:
                logger.debug("Using cached access token")
                return self._token_cache
        
        # Acquire new token
        app = self._get_msal_app()
        
        # Try to get token from cache first
        result = app.acquire_token_silent(self.scope, account=None)
        
        if not result:
            logger.info("No cached token found, acquiring new token")
            result = app.acquire_token_for_client(scopes=self.scope)
        
        if "access_token" in result:
            self._token_cache = result["access_token"]
            # Cache for slightly less than expires_in to be safe
            import time
            self._token_expiry = time.time() + result.get("expires_in", 3600) - 60
            logger.info("Successfully acquired access token")
            return result["access_token"]
        else:
            error = result.get("error")
            error_description = result.get("error_description")
            logger.error(f"Failed to acquire token: {error} - {error_description}")
            raise Exception(f"Failed to acquire token: {error}")


class GraphClient:
    """Microsoft Graph API client."""
    
    def __init__(self):
        """Initialize Graph client."""
        self.base_url = config.GRAPH_BASE_URL
        self.auth_client = GraphAuthClient()
    
    def _get_headers(self) -> dict:
        """Get authorization headers with access token."""
        token = self.auth_client.get_access_token()
        return {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        }
    
    def make_request(
        self,
        method: str,
        endpoint: str,
        data: Optional[dict] = None,
        params: Optional[dict] = None,
    ) -> dict:
        """
        Make a request to Microsoft Graph API.
        
        Args:
            method: HTTP method (GET, POST, etc.)
            endpoint: API endpoint (without base URL)
            data: Request body data
            params: Query parameters
            
        Returns:
            Response JSON
        """
        url = f"{self.base_url}/{endpoint.lstrip('/')}"
        headers = self._get_headers()
        
        logger.info(f"Making {method} request to {url}")
        
        response = requests.request(
            method=method,
            url=url,
            headers=headers,
            json=data,
            params=params,
        )
        
        if response.status_code >= 400:
            logger.error(f"Graph API error: {response.status_code} - {response.text}")
            response.raise_for_status()
        
        return response.json() if response.content else {}
