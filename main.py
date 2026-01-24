"""Main FastAPI application for Teams Meeting Bot."""
import logging
from datetime import datetime
from typing import Optional
import os
from fastapi import FastAPI, HTTPException, Request, Response
from fastapi.responses import JSONResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from botbuilder.core import BotFrameworkAdapter, BotFrameworkAdapterSettings, TurnContext
from botbuilder.schema import Activity

from models import (
    CreateMeetingRequest,
    MeetingResponse,
    JoinMeetingRequest,
    CallResponse,
    CallStatusResponse,
)
from meeting_service import MeetingService
from call_service import CallService, call_store
import config_simple as config

# Configure logging
logging.basicConfig(
    level=getattr(logging, config.LOG_LEVEL),
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
)
logger = logging.getLogger(__name__)

# Initialize FastAPI app
app = FastAPI(
    title="Teams Meeting Join Bot",
    description="Bot that creates and joins Microsoft Teams meetings",
    version="1.0.0",
)

# Mount static files for UI
static_dir = os.path.join(os.path.dirname(__file__), "static")
if os.path.exists(static_dir):
    app.mount("/static", StaticFiles(directory=static_dir), name="static")

# Initialize services
meeting_service = MeetingService()
call_service = CallService()

# Bot Framework adapter (for Teams messaging)
bot_settings = BotFrameworkAdapterSettings(
    app_id=config.BOT_APP_ID,
    app_password=config.BOT_APP_PASSWORD,
)
bot_adapter = BotFrameworkAdapter(bot_settings)


# Error handler
async def on_error(context: TurnContext, error: Exception):
    """Handle bot errors."""
    logger.error(f"Bot error: {str(error)}", exc_info=True)
    await context.send_activity("Sorry, an error occurred.")


bot_adapter.on_turn_error = on_error


@app.get("/", response_class=HTMLResponse)
async def root():
    """Serve the UI or return API status."""
    # Try to serve the HTML UI
    html_path = os.path.join(os.path.dirname(__file__), "static", "index.html")
    if os.path.exists(html_path):
        with open(html_path, 'r') as f:
            return HTMLResponse(content=f.read())
    
    # Fallback to JSON response
    return JSONResponse({
        "status": "running",
        "service": "Teams Meeting Join Bot",
        "version": "1.0.0",
    })


@app.get("/api")
@app.get("/api/status")
async def api_status():
    """API health check endpoint."""
    return {
        "status": "running",
        "service": "Teams Meeting Join Bot",
        "version": "1.0.0",
    }


@app.post("/api/meetings", response_model=MeetingResponse)
async def create_meeting(request: CreateMeetingRequest):
    """
    Create a new Teams meeting.
    
    Request body:
    - subject: Meeting title
    - start_datetime: Start time (ISO format)
    - end_datetime: End time (ISO format)
    - organizer_user_id: Optional organizer email/UPN
    - attendees: Optional list of attendees
    
    Returns:
    - meeting_id: Meeting identifier
    - join_web_url: URL to join the meeting
    - Other meeting details
    """
    try:
        logger.info(f"Creating meeting: {request.subject}")
        
        meeting = meeting_service.create_meeting(
            subject=request.subject,
            start_datetime=request.start_datetime,
            end_datetime=request.end_datetime,
            organizer_user_id=request.organizer_user_id,
            attendees=request.attendees,
        )
        
        return meeting
        
    except ValueError as e:
        logger.error(f"Validation error: {str(e)}")
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error(f"Failed to create meeting: {str(e)}")
        raise HTTPException(status_code=500, detail="Failed to create meeting")


@app.post("/api/join", response_model=CallResponse)
async def join_meeting(request: JoinMeetingRequest):
    """
    Join a Teams meeting as a bot.
    
    Request body:
    - join_web_url: Meeting join URL
    - meeting_id: Optional meeting ID for tracking
    
    Returns:
    - call_id: Call identifier
    - call_state: Current call state
    - meeting_url: Meeting join URL
    """
    try:
        logger.info(f"Bot joining meeting: {request.join_web_url}")
        
        call = call_service.join_meeting(
            join_web_url=request.join_web_url,
            meeting_id=request.meeting_id,
        )
        
        return call
        
    except Exception as e:
        logger.error(f"Failed to join meeting: {str(e)}")
        raise HTTPException(status_code=500, detail="Failed to join meeting")


@app.post("/api/join-and-exit")
async def join_and_exit_meeting(request: JoinMeetingRequest):
    """
    Join a Teams meeting and immediately exit.
    Useful for cleaning up stuck meetings from previous bot sessions.
    
    Request body:
    - join_web_url: Teams meeting join URL
    
    Returns:
    - call_id: Call identifier
    - joined: Whether successfully joined
    - exited: Whether successfully exited
    - message: Status message
    """
    try:
        # Join the meeting
        logger.info(f"🔄 Joining meeting to exit: {request.join_web_url[:50]}...")
        response = call_service.join_meeting(request.join_web_url)
        call_id = response.call_id
        
        # Wait a moment for the join to complete
        import asyncio
        await asyncio.sleep(2)
        
        # Exit immediately
        logger.info(f"🚪 Immediately exiting call {call_id}")
        success = call_service.end_call(call_id)
        
        return {
            "call_id": call_id,
            "joined": True,
            "exited": success,
            "message": f"Joined and {'successfully exited' if success else 'failed to exit'} from meeting"
        }
    except Exception as e:
        logger.error(f"Failed to join and exit meeting: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Failed to join and exit meeting: {str(e)}")


@app.get("/api/calls")
async def list_calls():
    """
    List all calls.
    
    Returns:
    - calls: List of call objects with standardized property names
    """
    calls_dict = call_store.list_calls()
    calls_list = [
        {
            "call_id": call_id,
            "call_state": call_data.get("state", "unknown"),
            "meeting_url": call_data.get("meeting_url", ""),
            "created_at": call_data.get("started_at", ""),
            "meeting_id": call_data.get("meeting_id", "")
        }
        for call_id, call_data in calls_dict.items()
    ]
    return {"calls": calls_list}


@app.get("/api/calls/discover")
async def discover_active_calls():
    """
    Discover all active calls from Microsoft Graph API.
    This queries Microsoft's servers directly for all active calls.
    
    Returns:
    - discovered_count: Number of calls found
    - calls: List of active call details from Graph API
    """
    try:
        calls = call_service.discover_active_calls()
        
        # Parse and simplify the call data
        simplified_calls = [
            {
                "call_id": call.get("id"),
                "state": call.get("state"),
                "direction": call.get("direction"),
                "created_at": call.get("createdDateTime"),
                "subject": call.get("subject"),
            }
            for call in calls
        ]
        
        return {
            "discovered_count": len(calls),
            "calls": simplified_calls,
            "raw_data": calls  # Include full data for debugging
        }
    except Exception as e:
        logger.error(f"Error discovering calls: {str(e)}")
        return {
            "discovered_count": 0,
            "calls": [],
            "error": str(e)
        }


@app.post("/api/calls/exit-all")
async def exit_all_calls():
    """
    Exit all active calls at once.
    
    Returns:
    - exited_count: Number of calls exited
    - failed_count: Number of calls that failed to exit
    - details: List of results for each call
    """
    calls = call_store.list_calls()
    results = []
    exited_count = 0
    failed_count = 0
    
    for call_id in list(calls.keys()):
        try:
            success = call_service.end_call(call_id)
            if success:
                exited_count += 1
                results.append({"call_id": call_id, "status": "success"})
            else:
                failed_count += 1
                results.append({"call_id": call_id, "status": "failed"})
        except Exception as e:
            failed_count += 1
            results.append({"call_id": call_id, "status": "error", "error": str(e)})
    
    return {
        "exited_count": exited_count,
        "failed_count": failed_count,
        "total_calls": len(calls),
        "details": results
    }


@app.post("/api/calls/discover-and-exit-all")
async def discover_and_exit_all():
    """
    Discover all active calls from Graph API and exit them all.
    
    Returns:
    - discovered_count: Number of calls discovered
    - exited_count: Number of calls exited
    - failed_count: Number of calls that failed to exit
    - details: List of results for each call
    """
    try:
        # Discover all active calls
        calls = call_service.discover_active_calls()
        
        results = []
        exited_count = 0
        failed_count = 0
        
        # Exit each discovered call
        for call in calls:
            call_id = call.get("id")
            if not call_id:
                continue
                
            try:
                success = call_service.end_call(call_id)
                if success:
                    exited_count += 1
                    results.append({
                        "call_id": call_id,
                        "status": "success",
                        "state": call.get("state")
                    })
                else:
                    failed_count += 1
                    results.append({
                        "call_id": call_id,
                        "status": "failed",
                        "state": call.get("state")
                    })
            except Exception as e:
                failed_count += 1
                results.append({
                    "call_id": call_id,
                    "status": "error",
                    "error": str(e)
                })
        
        return {
            "discovered_count": len(calls),
            "exited_count": exited_count,
            "failed_count": failed_count,
            "details": results
        }
    except Exception as e:
        logger.error(f"Error in discover-and-exit-all: {str(e)}")
        return {
            "discovered_count": 0,
            "exited_count": 0,
            "failed_count": 0,
            "error": str(e)
        }


@app.get("/api/calls/{call_id}", response_model=CallStatusResponse)
async def get_call_status(call_id: str):
    """
    Get call status.
    
    Path parameters:
    - call_id: Call identifier
    
    Returns:
    - call_id: Call identifier
    - call_state: Current call state
    - meeting_url: Meeting join URL
    - started_at: Call start time
    - ended_at: Call end time (if terminated)
    """
    call_status = call_service.get_call_status(call_id)
    
    if not call_status:
        raise HTTPException(status_code=404, detail="Call not found")
    
    return call_status


@app.post("/api/calls/{call_id}/recording/start")
async def start_recording(call_id: str):
    """
    Manually start recording for a call.
    Recording is auto-started when bot joins, but this can be used
    to manually trigger it.
    
    Path parameters:
    - call_id: Call identifier
    
    Returns:
    - success: Whether recording started successfully
    """
    success = call_service.start_recording(call_id)
    
    if not success:
        raise HTTPException(status_code=500, detail="Failed to start recording")
    
    return {"success": True, "message": "Recording started"}


@app.post("/api/calls/{call_id}/recording/stop")
async def stop_recording(call_id: str):
    """
    Stop recording for a call.
    
    Path parameters:
    - call_id: Call identifier
    
    Returns:
    - success: Whether recording stopped successfully
    """
    success = call_service.stop_recording(call_id)
    
    if not success:
        raise HTTPException(status_code=500, detail="Failed to stop recording")
    
    return {"success": True, "message": "Recording stopped"}


@app.delete("/api/calls/{call_id}")
async def end_call(call_id: str):
    """
    End/leave a call.
    Bot will disconnect from the meeting.
    
    Path parameters:
    - call_id: Call identifier
    
    Returns:
    - success: Whether call ended successfully
    """
    success = call_service.end_call(call_id)
    
    if not success:
        raise HTTPException(status_code=404, detail="Call not found or failed to end")
    
    return {"success": True, "message": f"Call {call_id} ended successfully"}


@app.get("/api/stats")
async def get_stats():
    """
    Get bot statistics.
    
    Returns:
    - total_calls: Total number of active calls
    - active_calls: List of active call details
    - bot_status: Bot operational status
    """
    calls = call_store.list_calls()
    active_calls = [
        {
            "call_id": call_id,
            "state": data.get("state", "unknown"),
            "started_at": data.get("started_at"),
            "meeting_url": data.get("meeting_url")
        }
        for call_id, data in calls.items()
    ]
    
    return {
        "total_calls": len(calls),
        "active_calls": len(calls),
        "status": "running",
        "timestamp": datetime.utcnow().isoformat()
    }


@app.post("/api/graph/calls/callback")
async def handle_graph_callback(request: Request):
    """
    Handle Microsoft Graph call lifecycle callbacks.
    
    This endpoint receives notifications about call state changes
    from Microsoft Graph Communications API.
    
    Notifications include:
    - incoming: Call is incoming
    - establishing: Call is being established
    - established: Call is active
    - terminating: Call is ending
    - terminated: Call has ended
    """
    try:
        # Get raw body for validation
        body = await request.json()
        
        logger.info(f"Received Graph callback: {body}")
        
        # Handle the notification
        call_service.handle_call_notification(body)
        
        # Graph expects 202 Accepted for async processing
        return Response(status_code=202)
        
    except Exception as e:
        logger.error(f"Failed to process Graph callback: {str(e)}")
        return Response(status_code=500)


@app.post("/api/messages")
async def handle_bot_messages(request: Request):
    """
    Handle Bot Framework messages from Teams.
    
    DISABLED: Azure Bot Service not configured yet.
    Use the web UI instead at https://unmincing-presystematic-suzanna.ngrok-free.dev
    """
    logger.warning("Bot messaging endpoint called but Azure Bot Service not configured")
    return Response(status_code=200)


if __name__ == "__main__":
    import uvicorn
    
    logger.info(f"Starting Teams Meeting Bot on port {config.PORT}")
    
    uvicorn.run(
        "main:app",
        host="0.0.0.0",
        port=config.PORT,
        log_level=config.LOG_LEVEL.lower(),
    )
