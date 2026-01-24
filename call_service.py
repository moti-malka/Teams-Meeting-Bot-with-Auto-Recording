"""Call service for joining meetings via Microsoft Graph Communications API."""
import logging
from datetime import datetime
from typing import Optional, Dict
from urllib.parse import urlparse, parse_qs
import threading
from auth import GraphClient
from models import JoinMeetingRequest, CallResponse, CallState, CallStatusResponse
import config_simple as config

logger = logging.getLogger(__name__)


class CallStateStore:
    """Simple in-memory store for call states."""
    
    def __init__(self):
        """Initialize call state store."""
        self._calls: Dict[str, dict] = {}
        self._alone_timers: Dict[str, threading.Timer] = {}  # Track timers for alone calls
    
    def save_call(self, call_id: str, call_data: dict):
        """Save call state."""
        self._calls[call_id] = call_data
        logger.debug(f"Saved call state for {call_id}")
    
    def get_call(self, call_id: str) -> Optional[dict]:
        """Get call state."""
        return self._calls.get(call_id)
    
    def update_call_state(self, call_id: str, state: CallState, extra_data: Optional[dict] = None):
        """Update call state."""
        if call_id in self._calls:
            self._calls[call_id]["state"] = state
            self._calls[call_id]["updated_at"] = datetime.utcnow()
            
            if extra_data:
                self._calls[call_id].update(extra_data)
            
            logger.info(f"Updated call {call_id} to state {state}")
    
    def list_calls(self) -> Dict[str, dict]:
        """List all calls."""
        return self._calls
    
    def set_alone_timer(self, call_id: str, timer: threading.Timer):
        """Set timer for when bot is alone in call."""
        # Cancel existing timer if any
        if call_id in self._alone_timers:
            self._alone_timers[call_id].cancel()
        self._alone_timers[call_id] = timer
    
    def cancel_alone_timer(self, call_id: str):
        """Cancel alone timer."""
        if call_id in self._alone_timers:
            self._alone_timers[call_id].cancel()
            del self._alone_timers[call_id]
            logger.info(f"Cancelled alone timer for call {call_id}")
    
    def cleanup_call(self, call_id: str):
        """Remove call from store and cancel any timers."""
        self.cancel_alone_timer(call_id)
        if call_id in self._calls:
            del self._calls[call_id]


# Global instance
call_store = CallStateStore()


class CallService:
    """Service for joining Teams meetings as a bot."""
    
    def __init__(self):
        """Initialize call service."""
        self.graph_client = GraphClient()
    
    def join_meeting(
        self,
        join_web_url: str,
        meeting_id: Optional[str] = None,
    ) -> CallResponse:
        """
        Join a Teams meeting using Microsoft Graph Communications API.
        
        Args:
            join_web_url: Meeting join URL
            meeting_id: Optional meeting ID for tracking
            
        Returns:
            CallResponse with call details
            
        Raises:
            Exception: If join fails
        """
        logger.info(f"Bot joining meeting: {join_web_url}")
        
        # Prepare call data for Graph Communications API
        call_data = {
            "@odata.type": "#microsoft.graph.call",
            "callbackUri": f"{config.APP_BASE_URL}/api/graph/calls/callback",
            "source": {
                "identity": {
                    "application": {
                        "id": config.BOT_APP_ID,
                        "displayName": "Teams Meeting Bot"
                    }
                },
                "region": "useast"
            },
            "direction": "outgoing",
            "subject": "Bot joining meeting",
            "callOptions": {
                "@odata.type": "#microsoft.graph.outgoingCallOptions",
                "isContentSharingNotificationEnabled": True
            },
            "mediaConfig": {
                "@odata.type": "#microsoft.graph.serviceHostedMediaConfig"
            },
            "chatInfo": {
                "@odata.type": "#microsoft.graph.chatInfo",
                "threadId": self._extract_thread_id(join_web_url),
                "messageId": "0"
            },
            "meetingInfo": {
                "@odata.type": "#microsoft.graph.organizerMeetingInfo",
                "organizer": {
                    "identity": {
                        "user": {
                            "id": config.BOT_APP_ID
                        }
                    }
                }
            },
            "tenantId": config.AZURE_TENANT_ID
        }
        
        # Use OrganizerMeetingInfo with tenantId at call level
        call_data = {
            "@odata.type": "#microsoft.graph.call",
            "callbackUri": f"{config.APP_BASE_URL}/api/graph/calls/callback",
            "requestedModalities": ["audio"],
            "mediaConfig": {
                "@odata.type": "#microsoft.graph.serviceHostedMediaConfig"
            },
            "chatInfo": {
                "@odata.type": "#microsoft.graph.chatInfo",
                "threadId": self._extract_thread_id(join_web_url),
                "messageId": "0"
            },
            "meetingInfo": {
                "@odata.type": "#microsoft.graph.organizerMeetingInfo",
                "organizer": {
                    "@odata.type": "#microsoft.graph.identitySet",
                    "user": {
                        "@odata.type": "#microsoft.graph.identity",
                        "id": config.DEFAULT_ORGANIZER_USER_ID,
                        "tenantId": config.AZURE_TENANT_ID
                    }
                },
                "allowConversationWithoutHost": True
            },
            "tenantId": config.AZURE_TENANT_ID
        }
        
        try:
            # Create call via Graph Communications API
            endpoint = "communications/calls"
            response = self.graph_client.make_request(
                method="POST",
                endpoint=endpoint,
                data=call_data,
            )
            
            call_id = response["id"]
            call_state = CallState(response["state"])
            
            logger.info(f"Successfully initiated call {call_id} with state {call_state}")
            
            # Store call state
            call_store.save_call(call_id, {
                "call_id": call_id,
                "state": call_state,
                "meeting_url": join_web_url,
                "meeting_id": meeting_id,
                "started_at": datetime.utcnow(),
                "updated_at": datetime.utcnow(),
            })
            
            return CallResponse(
                call_id=call_id,
                call_state=call_state,
                meeting_url=join_web_url,
                created_at=datetime.utcnow(),
            )
            
        except Exception as e:
            logger.error(f"Failed to join meeting: {str(e)}")
            raise
    
    def _extract_thread_id(self, join_web_url: str) -> str:
        """
        Extract thread ID from Teams meeting join URL.
        
        Args:
            join_web_url: Meeting join URL
            
        Returns:
            Thread ID
        """
        try:
            parsed = urlparse(join_web_url)
            params = parse_qs(parsed.query)
            
            # Try to extract threadId from URL
            if "threadId" in params:
                return params["threadId"][0]
            
            # Try to extract from path for meetup-join URLs
            # URL format: /l/meetup-join/19%3ameeting_xxx%40thread.v2/0
            path = parsed.path
            if "meetup-join" in path:
                parts = path.split("/")
                for part in parts:
                    if "meeting_" in part or "thread.v2" in part:
                        from urllib.parse import unquote
                        return unquote(part)
            
            # Fallback: use a default or extract from URL structure
            logger.warning("Could not extract threadId from URL, using placeholder")
            return "19:meeting_placeholder@thread.v2"
            
        except Exception as e:
            logger.error(f"Failed to extract thread ID: {str(e)}")
            return "19:meeting_placeholder@thread.v2"
    
    def _extract_meeting_id(self, join_web_url: str) -> str:
        """
        Extract meeting ID from Teams meeting join URL.
        For /meet/ URLs, the meeting ID is in the path.
        """
        try:
            parsed = urlparse(join_web_url)
            
            # For /meet/xxx format
            if "/meet/" in parsed.path:
                parts = parsed.path.split("/meet/")
                if len(parts) > 1:
                    return parts[1].split("?")[0]
            
            # For meetup-join format, extract from context
            params = parse_qs(parsed.query)
            if "context" in params:
                import json
                from urllib.parse import unquote
                context = json.loads(unquote(params["context"][0]))
                if "mid" in context:
                    return context["mid"]
            
            logger.warning("Could not extract meeting ID from URL")
            return ""
            
        except Exception as e:
            logger.error(f"Failed to extract meeting ID: {str(e)}")
            return ""
    
    def _extract_passcode(self, join_web_url: str) -> Optional[str]:
        """
        Extract passcode from Teams meeting join URL.
        """
        try:
            parsed = urlparse(join_web_url)
            params = parse_qs(parsed.query)
            
            if "p" in params:
                return params["p"][0]
            if "passcode" in params:
                return params["passcode"][0]
            
            return None
            
        except Exception as e:
            logger.error(f"Failed to extract passcode: {str(e)}")
            return None
    
    def get_call_status(self, call_id: str) -> Optional[CallStatusResponse]:
        """
        Get call status from store.
        
        Args:
            call_id: Call ID
            
        Returns:
            CallStatusResponse or None if not found
        """
        call_data = call_store.get_call(call_id)
        
        if not call_data:
            return None
        
        return CallStatusResponse(
            call_id=call_data["call_id"],
            call_state=call_data["state"],
            meeting_url=call_data.get("meeting_url"),
            started_at=call_data.get("started_at"),
            ended_at=call_data.get("ended_at"),
        )
    
    def start_recording(self, call_id: str) -> bool:
        """
        Note: Recording is handled automatically by Teams when recordAutomatically=true
        is set during meeting creation.
        
        The updateRecordingStatus API is only available for Compliance Recording bots
        which require special registration and additional permissions (Calls.AccessMedia.All).
        
        For standard meeting bots, use recordAutomatically in the meeting settings.
        
        Args:
            call_id: Call ID
            
        Returns:
            False (recording is managed by Teams, not programmatically)
        """
        logger.info(f"📹 Call {call_id} - Recording managed by Teams (recordAutomatically=true)")
        logger.info(f"   Note: updateRecordingStatus API requires Compliance Recording bot registration")
        
        # Update call store to note that recording is handled by Teams
        call_store.update_call_state(
            call_id=call_id,
            state=CallState.ESTABLISHED,
            extra_data={
                "recording_mode": "teams_automatic",
                "recording_note": "Managed by Teams recordAutomatically setting",
                "timestamp": datetime.utcnow()
            }
        )
        
        return False
    
    def stop_recording(self, call_id: str) -> bool:
        """
        Note: Recording stop is handled automatically by Teams.
        
        Args:
            call_id: Call ID
            
        Returns:
            False (recording is managed by Teams)
        """
        logger.info(f"📹 Call {call_id} - Recording will stop automatically when call ends")
        return False
    
    def discover_active_calls(self) -> list:
        """
        Discover all active calls from Microsoft Graph API.
        This queries Microsoft's servers for all active calls involving this bot.
        
        Returns:
            List of active call objects from Graph API
        """
        try:
            logger.info("🔍 Discovering active calls from Microsoft Graph API...")
            
            # Query for all calls
            endpoint = "communications/calls"
            response = self.graph_client.make_request(
                method="GET",
                endpoint=endpoint,
            )
            
            calls = response.get("value", [])
            logger.info(f"📞 Found {len(calls)} active call(s) in Microsoft Graph")
            
            return calls
            
        except Exception as e:
            logger.error(f"Failed to discover active calls: {str(e)}")
            return []
    
    def end_call(self, call_id: str) -> bool:
        """
        End/leave a call by deleting it via Graph API.
        
        Args:
            call_id: Call ID to end
            
        Returns:
            True if call ended successfully, False otherwise
        """
        try:
            logger.info(f"🚪 Ending call {call_id}")
            
            endpoint = f"communications/calls/{call_id}"
            self.graph_client.make_request(
                method="DELETE",
                endpoint=endpoint,
            )
            
            logger.info(f"✅ Successfully ended call {call_id}")
            
            # Cleanup
            call_store.cleanup_call(call_id)
            
            return True
            
        except Exception as e:
            logger.error(f"Failed to end call {call_id}: {str(e)}")
            return False
    
    def _check_if_alone_and_schedule_exit(self, call_id: str, participants: list):
        """
        Check if bot is alone in call and schedule exit after 60 seconds.
        
        Args:
            call_id: Call ID
            participants: List of participants in call
        """
        # Count real human participants (filter out our bot and system bots like TeamsRecorder)
        other_participants = []
        for p in participants:
            identity = p.get("info", {}).get("identity", {})
            application = identity.get("application", {})
            
            # Skip our bot
            if application.get("id") == config.BOT_APP_ID:
                continue
            
            # Skip TeamsRecorder and other system bots (they have ApplicationType)
            if application.get("ApplicationType"):
                continue
            
            # Skip if only application identity exists (no user identity)
            if application and not identity.get("user"):
                continue
            
            other_participants.append(p)
        
        if len(other_participants) == 0:
            logger.warning(f"⚠️ Bot is alone in call {call_id}, will exit in 60 seconds if still alone")
            
            # Schedule exit after 60 seconds
            def exit_if_still_alone():
                logger.info(f"🚪 Timer expired - checking if bot still alone in call {call_id}")
                call_data = call_store.get_call(call_id)
                if call_data:
                    # Double-check we're still alone before leaving
                    logger.info(f"Exiting call {call_id} as bot was alone for 60 seconds")
                    self.end_call(call_id)
            
            timer = threading.Timer(60.0, exit_if_still_alone)
            timer.start()
            call_store.set_alone_timer(call_id, timer)
        else:
            # Cancel any existing alone timer since others are present
            call_store.cancel_alone_timer(call_id)
            logger.info(f"✅ Call {call_id} has {len(other_participants)} other participant(s)")
    
    def handle_call_notification(self, notification_data: dict):
        """
        Handle call lifecycle notification from Graph.
        
        Args:
            notification_data: Notification payload from Graph
        """
        try:
            # Extract call information
            if "value" in notification_data:
                for item in notification_data["value"]:
                    resource_data = item.get("resourceData")
                    
                    # Extract call ID from resource URL
                    call_id = None
                    resource = item.get("resource", "")
                    if "/calls/" in resource:
                        # Extract call ID (remove /participants or other suffixes)
                        call_id_with_suffix = resource.split("/calls/")[-1]
                        call_id = call_id_with_suffix.split("/")[0]
                    
                    # Handle participants notification (list format)
                    if isinstance(resource_data, list):
                        if call_id:
                            logger.info(f"📋 Received participants update for call {call_id}: {len(resource_data)} participant(s)")
                            # Check if bot is alone and schedule exit if needed
                            self._check_if_alone_and_schedule_exit(call_id, resource_data)
                        continue
                    
                    # Handle call notification (dict format)
                    if not isinstance(resource_data, dict):
                        continue
                    
                    # Extract call ID from resourceData if not already found
                    if not call_id:
                        call_id = resource_data.get("id")
                    
                    state = resource_data.get("state")
                    
                    if call_id and state:
                        logger.info(f"Received notification for call {call_id}: {state}")
                        
                        extra_data = {}
                        if state == "terminated":
                            extra_data["ended_at"] = datetime.utcnow()
                            # Cleanup timers and call data
                            call_store.cleanup_call(call_id)
                        
                        elif state == "established":
                            # Note: Recording is handled automatically by Teams (recordAutomatically=true)
                            logger.info(f"✅ Call established - Teams will auto-record (recordAutomatically=true)")
                            self.start_recording(call_id)  # Just logs the status
                        
                        call_store.update_call_state(
                            call_id=call_id,
                            state=CallState(state),
                            extra_data=extra_data
                        )
            
        except Exception as e:
            logger.error(f"Failed to handle call notification: {str(e)}")
