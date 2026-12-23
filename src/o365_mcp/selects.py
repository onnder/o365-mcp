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
    "message_full": (
        "id,subject,from,toRecipients,ccRecipients,bccRecipients,replyTo,receivedDateTime,"
        "sentDateTime,hasAttachments,importance,isRead,webLink,conversationId,body,"
        "internetMessageId,categories,flag"
    ),
    "mailFolder": "id,displayName,parentFolderId,childFolderCount,totalItemCount,unreadItemCount",
    "attachment": "id,name,contentType,size,isInline,lastModifiedDateTime",
    "event": ("id,subject,start,end,isAllDay,location,organizer,attendees,isOnlineMeeting,webLink"),
    "event_full": (
        "id,subject,start,end,location,locations,organizer,attendees,isOnlineMeeting,"
        "onlineMeeting,webLink,body,isAllDay,isCancelled,showAs,sensitivity,recurrence,"
        "seriesMasterId,type,categories,responseStatus,originalStartTimeZone"
    ),
    "calendar": "id,name,color,isDefaultCalendar,canEdit,owner",
    "chat": "id,topic,chatType,createdDateTime,lastUpdatedDateTime,webUrl",
    "chatMessage": (
        "id,messageType,createdDateTime,lastModifiedDateTime,from,body,subject,"
        "attachments,mentions,replyToId,webUrl,importance,deletedDateTime"
    ),
    "drive": "id,name,driveType,webUrl,owner",
    "driveItem": "id,name,size,webUrl,lastModifiedDateTime,parentReference,file,folder",
    "site": "id,displayName,name,webUrl,createdDateTime",
}
