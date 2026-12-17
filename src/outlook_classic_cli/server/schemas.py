"""Pydantic request bodies for the HTTP API.

Reuses the enums already defined in ``outlook_classic_cli.schemas`` rather than
redefining them, so CLI and API stay in lockstep.
"""

from __future__ import annotations

from typing import Optional

from pydantic import BaseModel, Field, HttpUrl

from outlook_classic_cli.schemas import Importance, MeetingResponse, Recurrence


class MailSendRequest(BaseModel):
    to: list[str]
    subject: str
    body: str
    cc: Optional[list[str]] = None
    bcc: Optional[list[str]] = None
    html: bool = False
    attachments: Optional[list[str]] = None
    importance: Importance = Importance.NORMAL
    save_only: bool = False


class MailReplyRequest(BaseModel):
    body: str
    reply_all: bool = False
    html: bool = False
    attachments: Optional[list[str]] = None
    save_only: bool = False


class MailForwardRequest(BaseModel):
    to: list[str]
    body: str = ""
    cc: Optional[list[str]] = None
    html: bool = False
    save_only: bool = False


class MailMoveRequest(BaseModel):
    target_folder: str


class MailMarkRequest(BaseModel):
    read: Optional[bool] = None
    flagged: Optional[bool] = None


class MailDraftEditRequest(BaseModel):
    to: Optional[list[str]] = None
    subject: Optional[str] = None
    body: Optional[str] = None
    cc: Optional[list[str]] = None
    bcc: Optional[list[str]] = None
    html: bool = False
    attachments: Optional[list[str]] = None
    importance: Optional[Importance] = None


class SaveAttachmentsRequest(BaseModel):
    output_dir: str
    attachment_index: Optional[int] = None


class FolderCreateRequest(BaseModel):
    parent: Optional[str] = None
    name: str


class FolderRenameRequest(BaseModel):
    new_name: str


class FolderMoveRequest(BaseModel):
    target_parent: str


class EventCreateRequest(BaseModel):
    subject: str
    start: str
    end: str
    location: Optional[str] = None
    body: Optional[str] = None
    attendees: Optional[list[str]] = None
    is_online_meeting: bool = False
    reminder_minutes: Optional[int] = 15
    recurrence: Optional[Recurrence] = None


class EventUpdateRequest(BaseModel):
    subject: Optional[str] = None
    start: Optional[str] = None
    end: Optional[str] = None
    location: Optional[str] = None
    body: Optional[str] = None


class EventRespondRequest(BaseModel):
    response: MeetingResponse
    send_response: bool = True


class TaskCreateRequest(BaseModel):
    subject: str
    due_date: Optional[str] = None
    body: Optional[str] = None
    importance: Importance = Importance.NORMAL
    reminder: Optional[str] = None


class SetCategoryRequest(BaseModel):
    entry_id: str
    categories: str


class RuleToggleRequest(BaseModel):
    enabled: bool


class OutOfOfficeRequest(BaseModel):
    enabled: bool


class OpenMailboxRequest(BaseModel):
    email: str


class WebhookCreateRequest(BaseModel):
    url: HttpUrl
    events: list[str] = Field(default_factory=lambda: ["mail.received"])
    secret: Optional[str] = None
    # Empty/omitted means "any folder" — the subscription isn't scoped and
    # matches events from every watched folder.
    folders: list[str] = Field(default_factory=list)
