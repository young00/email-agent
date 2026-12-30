import os
import sys

import pytest
from mcp import ClientSession, StdioServerParameters, types
from mcp.client.stdio import stdio_client
from mcp.shared.memory import create_connected_server_and_client_session as session

from email_agent import profile
from email_agent.server import create_server

EMAIL = {"to": ["reader@example.com"], "subject": "Meeting", "body": "See you at ten."}


@pytest.mark.anyio
async def test_stdio_discovery_before_setup(tmp_path):
    params = StdioServerParameters(
        command=sys.executable,
        args=["-I", "-m", "email_agent", "serve"],
        env={**os.environ, "HOME": str(tmp_path), "USERPROFILE": str(tmp_path)},
    )
    async with stdio_client(params) as streams, ClientSession(*streams) as client:
        await client.initialize()
        tools = {t.name: t for t in (await client.list_tools()).tools}
        assert set(tools) == {
            "list_messages",
            "search_messages",
            "read_message",
            "list_attachments",
            "read_attachment",
            "summarize_attachment",
            "summarize_attachments",
            "send_email",
            "connection_status",
            "open_compose",
            "list_folders",
        }
        assert tools["send_email"].annotations.readOnlyHint is False
        assert tools["send_email"].annotations.idempotentHint is False
        assert tools["read_message"].annotations.readOnlyHint
        for name in (
            "list_attachments",
            "read_attachment",
            "summarize_attachment",
            "summarize_attachments",
        ):
            assert tools[name].annotations.readOnlyHint
        result = await client.call_tool("connection_status", {})
        assert result.isError and any(
            term in result.content[0].text for term in ["setup", "Windows"]
        )


@pytest.mark.anyio
@pytest.mark.parametrize("decision", ["SEND", "send", "cancel", "decline"])
async def test_review_and_submit(desktop, decision):
    requests = desktop.submitted
    reviews = []

    async def review(_ctx, params):
        reviews.append(params.message)
        if decision in {"cancel", "decline"}:
            return types.ElicitResult(action=decision)
        return types.ElicitResult(action="accept", content={"confirmation": decision})

    async with session(create_server(), elicitation_callback=review) as client:
        result = await client.call_tool("send_email", EMAIL)
    assert not result.isError, result.content
    assert len(reviews) == 1
    for field in [desktop.config.account, *EMAIL["to"], EMAIL["subject"], EMAIL["body"]]:
        assert field in reviews[0]
    if decision != "SEND":
        assert not requests
        assert result.structuredContent["status"] == "cancelled"
        return
    assert len(requests) == 1
    item = requests[0]
    assert item.SendUsingAccount is desktop.sender
    assert item.Subject == EMAIL["subject"] and item.Body == EMAIL["body"]
    assert item.Recipients.Item(1).AddressEntry.Address == EMAIL["to"][0]
    assert result.structuredContent == {
        "status": "submitted_to_outlook",
        "delivery_confirmed": False,
    }


@pytest.mark.anyio
async def test_unsupported_review_never_sends(desktop):
    requests = desktop.submitted
    async with session(create_server()) as client:
        result = await client.call_tool("send_email", EMAIL)
    assert result.isError and "Nothing sent" in result.content[0].text
    assert not requests


@pytest.mark.anyio
async def test_read_only_and_invalid_requests(desktop):
    requests = desktop.submitted
    desktop.config.model_copy(update={"enable_send": False}).save()
    async with session(create_server()) as client:
        result = await client.call_tool("send_email", EMAIL)
        assert result.isError and "Read-only" in result.content[0].text
        assert (await client.call_tool("list_messages", {"limit": 51})).isError
        assert (await client.call_tool("read_message", {"message_id": "../sendMail"})).isError
    assert not requests


@pytest.mark.anyio
async def test_account_switch_during_approval(desktop):
    async def review(_ctx, params):
        profile.Profile(account="other@example.com", store_id="CAFE", enable_send=True).save()
        return types.ElicitResult(action="accept", content={"confirmation": "SEND"})

    async with session(create_server(), elicitation_callback=review) as client:
        result = await client.call_tool("send_email", EMAIL)
    assert result.isError and "changed" in result.content[0].text
    assert not desktop.submitted


@pytest.mark.anyio
async def test_mcp_read_flow(desktop):
    async with session(create_server()) as client:
        assert (await client.call_tool("connection_status", {})).structuredContent["connected"]
        folders = (await client.call_tool("list_folders", {})).structuredContent["folders"]
        assert len(folders) == 4
        page = await client.call_tool("list_messages", {"unread_only": True})
        assert page.structuredContent["messages"][0]["id"] == "B2"
        search = await client.call_tool("search_messages", {"query": "update"})
        message_id = search.structuredContent["messages"][0]["id"]
        msg = await client.call_tool("read_message", {"message_id": message_id})
        assert msg.structuredContent["body"] == "private fixture"
    assert not desktop.submitted


@pytest.mark.anyio
async def test_open_compose_only_displays(desktop):
    calls = []
    desktop.draft.Display = calls.append
    async with session(create_server()) as client:
        result = await client.call_tool("open_compose", EMAIL)
    assert not result.isError and result.structuredContent["sent"] is False
    assert calls == [False] and not desktop.submitted
