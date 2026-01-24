"""Meeting creation service using Microsoft Graph API."""
import logging
from datetime import datetime
from typing import Optional, List
from auth import GraphClient
from models import CreateMeetingRequest, MeetingResponse, MeetingAttendee
import config_simple as config

logger = logging.getLogger(__name__)


class MeetingService:
    """Service for creating and managing Teams meetings."""
    
    def __init__(self):
        """Initialize meeting service."""
        self.graph_client = GraphClient()
    
    def create_meeting(
        self,
        subject: str,
        start_datetime: datetime,
        end_datetime: datetime,
        organizer_user_id: Optional[str] = None,
        attendees: Optional[List[MeetingAttendee]] = None,
    ) -> MeetingResponse:
        """
        Create a Teams meeting using Microsoft Graph API.
        
        Args:
            subject: Meeting subject/title
            start_datetime: Start time (UTC)
            end_datetime: End time (UTC)
            organizer_user_id: User ID of the organizer (email or UPN)
            attendees: Optional list of attendees
            
        Returns:
            MeetingResponse with meeting details including join URL
            
        Raises:
            Exception: If meeting creation fails
        """
        organizer = organizer_user_id or config.DEFAULT_ORGANIZER_USER_ID
        
        if not organizer:
            raise ValueError("Organizer user ID is required")
        
        logger.info(f"Creating meeting '{subject}' for organizer {organizer}")
        
        # Prepare meeting data
        meeting_data = {
            "subject": subject,
            "startDateTime": start_datetime.isoformat(),
            "endDateTime": end_datetime.isoformat(),
            "recordAutomatically": True,  # Auto-record the meeting
        }
        
        # Add participants if provided
        if attendees:
            meeting_data["participants"] = {
            "attendees": [
                {
                "upn": attendee.email,
                "role": "attendee"
                }
                for attendee in attendees
            ]
            }
        else:
            meeting_data["participants"] = {
            "attendees": []
            }
        
        # Always add moti@cotrade.ai as an attendee
        meeting_data["participants"]["attendees"].append({
            "upn": "moti@cotrade.ai",
            "role": "attendee"
        })
        
        # Call Graph API to create online meeting
        endpoint = f"users/{organizer}/onlineMeetings"
        
        try:
            response = self.graph_client.make_request(
                method="POST",
                endpoint=endpoint,
                data=meeting_data,
            )
            
            logger.info(f"Successfully created meeting with ID: {response['id']}")
            
            return MeetingResponse(
                meeting_id=response["id"],
                join_web_url=response["joinWebUrl"],
                subject=response["subject"],
                start_datetime=datetime.fromisoformat(
                    response["startDateTime"].replace("Z", "+00:00")
                ),
                end_datetime=datetime.fromisoformat(
                    response["endDateTime"].replace("Z", "+00:00")
                ),
                organizer=organizer,
            )
            
        except Exception as e:
            logger.error(f"Failed to create meeting: {str(e)}")
            raise
    
    def get_meeting(self, organizer_user_id: str, meeting_id: str) -> dict:
        """
        Get meeting details.
        
        Args:
            organizer_user_id: User ID of the organizer
            meeting_id: Meeting ID
            
        Returns:
            Meeting details from Graph API
        """
        endpoint = f"users/{organizer_user_id}/onlineMeetings/{meeting_id}"
        
        try:
            response = self.graph_client.make_request(
                method="GET",
                endpoint=endpoint,
            )
            return response
        except Exception as e:
            logger.error(f"Failed to get meeting: {str(e)}")
            raise
