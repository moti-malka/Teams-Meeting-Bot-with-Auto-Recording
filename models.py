"""Data models for meetings and calls."""
from datetime import datetime
from typing import Optional, List
from pydantic import BaseModel, Field
from enum import Enum


class CallState(str, Enum):
    """Possible call states."""
    INCOMING = "incoming"
    ESTABLISHING = "establishing"
    ESTABLISHED = "established"
    TERMINATING = "terminating"
    TERMINATED = "terminated"


class MeetingAttendee(BaseModel):
    """Meeting attendee information."""
    email: str
    name: Optional[str] = None


class CreateMeetingRequest(BaseModel):
    """Request to create a new meeting."""
    subject: str
    start_datetime: datetime
    end_datetime: datetime
    organizer_user_id: Optional[str] = None
    attendees: Optional[List[MeetingAttendee]] = []


class MeetingResponse(BaseModel):
    """Response with meeting details."""
    meeting_id: str
    join_web_url: str
    subject: str
    start_datetime: datetime
    end_datetime: datetime
    organizer: str


class JoinMeetingRequest(BaseModel):
    """Request to join a meeting."""
    join_web_url: str
    meeting_id: Optional[str] = None


class CallResponse(BaseModel):
    """Response with call details."""
    call_id: str
    call_state: CallState
    meeting_url: str
    created_at: datetime


class CallStatusResponse(BaseModel):
    """Call status information."""
    call_id: str
    call_state: CallState
    meeting_url: Optional[str] = None
    started_at: Optional[datetime] = None
    ended_at: Optional[datetime] = None


class BotCommandRequest(BaseModel):
    """Bot command from Teams message."""
    command: str
    parameters: Optional[dict] = {}
