"""Default ``$select`` per resource type (spec §3.4)."""

from __future__ import annotations

DEFAULT_SELECT = {
    "user": "id,displayName,userPrincipalName,mail,jobTitle,userType",
    "team": "id,displayName,description,visibility,isArchived",
    "channel": "id,displayName,description,membershipType,webUrl",
    "message": (
        "id,subject,from,toRecipients,ccRecipients,receivedDateTime,hasAttachments,"
        "importance,isRead,webLink,conversationId,bodyPreview"
    ),
    "event": "id,subject,start,end,location,organizer,attendees,isOnlineMeeting,webLink",
    "driveItem": "id,name,size,webUrl,lastModifiedDateTime,parentReference,file,folder",
    "site": "id,displayName,name,webUrl,createdDateTime",
}
