from __future__ import annotations

import base64
import io
import json
import os
import sys
import tempfile
import textwrap
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from PIL import Image

from agent import desk_agent, deskdive, router
from agent.deskdive import DeskDiveBridge, DeskDiveError
from agent.desk_agent import (
    DeskActionError,
    parse_action,
    run_desk_task,
    screen_summary,
    to_desktop_action,
)
from agent.mcp_stdio import MCPServerNotFound, MCPError, MCPStdioClient
from run import main


def make_jpeg(width: int = 32, height: int = 20) -> str:
    buffer = io.BytesIO()
    Image.new("RGB", (width, height), (200, 30, 30)).save(
        buffer,
        format="JPEG",
    )
    return base64.b64encode(buffer.getvalue()).decode("ascii")


def decode_image_size(content: list) -> tuple[int, int]:
    url = content[1]["image_url"]["url"]
    raw = base64.b64decode(url.split(",", 1)[1])

    with Image.open(io.BytesIO(raw)) as image:
        return image.size


FAKE_SERVER = r'''
import base64
import json
import os
import sys

MODE = os.environ.get("FAKE_DESKDIVE_MODE", "normal")
LOG = os.environ.get("FAKE_DESKDIVE_LOG", "")
IMAGE = os.environ.get("FAKE_DESKDIVE_IMAGE", "")
ACTED = False
STATUS_POLLS = 0
EXECUTED = False
REJECTED_OBSERVES = 0


def send(obj):
    sys.stdout.write(json.dumps(obj) + "\n")
    sys.stdout.flush()


def log(obj):
    if LOG:
        with open(LOG, "a", encoding="utf-8") as handle:
            handle.write(json.dumps(obj, ensure_ascii=False) + "\n")


def text_result(data, is_error=False):
    return {
        "content": [{"type": "text", "text": json.dumps(data)}],
        "structuredContent": data,
        "isError": is_error,
    }


def add_wordart(path, text):
    import html
    import zipfile

    para = (
        '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<w:r><w:drawing><wp:anchor><wp:wrapSquare/>'
        '<a:graphic><a:graphicData '
        'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvPr id="4" name="WordArt 1"/><wps:txbx><w:txbxContent>'
        '<w:p><w:r><w:t>' + html.escape(text) + '</w:t></w:r></w:p>'
        '</w:txbxContent></wps:txbx><wps:spPr><a:prstTxWarp prst="textArchUp"/>'
        '</wps:spPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>'
        '</w:r></w:p>'
    )
    tmp = path + ".tmp"

    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)

            if item.filename == "word/document.xml":
                doc = data.decode("utf-8")
                doc = doc.replace("</w:body>", para + "</w:body>", 1)
                data = doc.encode("utf-8")

            dst.writestr(item, data)

    os.replace(tmp, path)


while True:
    line = sys.stdin.readline()
    if not line:
        break
    line = line.strip()
    if not line:
        continue
    msg = json.loads(line)
    mid = msg.get("id")
    method = msg.get("method")
    if method == "initialize":
        send({
            "jsonrpc": "2.0",
            "id": mid,
            "result": {
                "protocolVersion": "2024-11-05",
                "capabilities": {"tools": {}},
                "serverInfo": {"name": "fake-deskdive", "version": "0.1"},
            },
        })
    elif method == "notifications/initialized":
        continue
    elif method == "tools/list":
        point = {"type": "object", "properties": {"x": {"type": "number"}, "y": {"type": "number"}}}
        target = {"type": "object", "properties": {"point": point, "query": {"type": "string"}}}
        action = {
            "type": "object",
            "properties": {
                "text": {"type": "string"},
                "key": {"type": "object", "properties": {"chord": {"type": "array"}}},
                "click": {"type": "object", "properties": {"target": target, "button": {"type": "string"}, "count": {"type": "integer"}}},
                "move": {"type": "object"},
                "drag": {"type": "object"},
                "scroll": {"type": "object", "properties": {"target": target, "delta": {"type": "integer"}}},
                "inspect": {"type": "object"},
                "wait": {"type": "object", "properties": {"secs": {"type": "number"}, "nanos": {"type": "integer"}}},
                "circle": {"type": "object"},
                "box": {"type": "object"},
                "arrow": {"type": "object"},
                "label": {"type": "object"},
            },
        }
        empty = {"type": "object", "properties": {}, "additionalProperties": False}
        schemas = {
            "desktop_observe": {
                "type": "object",
                "additionalProperties": False,
                "properties": {
                    "monitor_id": {"type": "string", "minLength": 1},
                    "max_size": {"type": "array"},
                    "roi": {"type": "object"},
                    "since_observation_id": {"type": "integer"},
                },
            },
            "desktop_act": {
                "type": "object",
                "additionalProperties": False,
                "properties": {
                    "envelope": {"type": "object"},
                    "action": action,
                    "post_action": {"type": "string", "default": "automatic"},
                    "return_observation": {"type": "boolean", "default": False},
                },
            },
            "overlay_annotate": {
                "type": "object",
                "required": ["shapes"],
                "properties": {
                    "envelope": {"type": "object"},
                    "base_revision": {"type": "integer"},
                    "shapes": {"type": "array"},
                },
            },
            "session_status": empty,
            "session_resume": empty,
            "session_stop": empty,
        }
        if MODE == "schema_required":
            schemas["desktop_observe"] = {
                "type": "object",
                "required": ["include_image"],
                "properties": {
                    "include_image": {"type": "boolean"},
                    "max_size": {"type": "array"},
                    "monitor_id": {"type": "string"},
                },
            }
        if MODE == "no_observe_tool":
            schemas.pop("desktop_observe", None)
        tools = [
            {"name": name, "inputSchema": schema}
            for name, schema in schemas.items()
        ]
        send({"jsonrpc": "2.0", "id": mid, "result": {"tools": tools}})
    elif method == "tools/call":
        params = msg.get("params") or {}
        name = params.get("name")
        args = params.get("arguments") or {}
        log({"tool": name, "arguments": args})
        if name == "session_status":
            if MODE == "review":
                data = {"state": "reviewing", "session_id": "fake", "review_id": "r1"}
            elif MODE == "unknown_state":
                data = {"state": "mystery", "session_id": "fake", "review_id": None}
            elif MODE == "review_act_approve":
                if ACTED:
                    data = {
                        "state": "ready",
                        "session_id": "fake",
                        "review_id": None,
                        "review": {"id": "r2", "state": "executed"},
                    }
                else:
                    data = {"state": "ready", "session_id": "fake", "review_id": None}
            elif MODE == "review_act_deny":
                if ACTED:
                    data = {"state": "denied", "session_id": "fake", "review_id": "r2"}
                else:
                    data = {"state": "ready", "session_id": "fake", "review_id": None}
            elif MODE == "paused_approve":
                if ACTED:
                    STATUS_POLLS += 1
                    if STATUS_POLLS >= 3:
                        EXECUTED = True
                        data = {"state": "active", "session_id": "fake", "review_id": None}
                    else:
                        data = {"state": "paused", "session_id": "fake", "review_id": "r2"}
                else:
                    data = {"state": "ready", "session_id": "fake", "review_id": None}
            elif MODE == "paused_deny":
                if ACTED:
                    STATUS_POLLS += 1
                    if STATUS_POLLS >= 3:
                        data = {"state": "active", "session_id": "fake", "review_id": None}
                    else:
                        data = {"state": "paused", "session_id": "fake", "review_id": "r2"}
                else:
                    data = {"state": "ready", "session_id": "fake", "review_id": None}
            elif MODE == "paused_timeout":
                if ACTED:
                    data = {"state": "paused", "session_id": "fake", "review_id": "r2"}
                else:
                    data = {"state": "ready", "session_id": "fake", "review_id": None}
            elif MODE in {"review_act", "review_act_timeout"}:
                if ACTED:
                    data = {"state": "reviewing", "session_id": "fake", "review_id": "r2"}
                else:
                    data = {"state": "ready", "session_id": "fake", "review_id": None}
            else:
                data = {"state": "ready", "session_id": "fake", "review_id": None}
            send({"jsonrpc": "2.0", "id": mid, "result": text_result(data)})
        elif name == "session_resume":
            if MODE == "review":
                data = {"state": "reviewing", "review_id": "r1"}
            else:
                data = {"state": "ready", "review_id": None}
            send({"jsonrpc": "2.0", "id": mid, "result": text_result(data)})
        elif name == "session_stop":
            send({"jsonrpc": "2.0", "id": mid, "result": text_result({"state": "terminated", "review_id": None})})
        elif name == "overlay_annotate":
            send({"jsonrpc": "2.0", "id": mid, "result": text_result({"status": "ok"})})
        elif name == "desktop_observe":
            reject = (
                ACTED
                and MODE == "ready_paused_observe_timeout"
            ) or (
                ACTED
                and MODE == "ready_paused_observe"
                and REJECTED_OBSERVES < 2
            )
            if reject:
                REJECTED_OBSERVES += 1
                send({
                    "jsonrpc": "2.0",
                    "id": mid,
                    "result": {
                        "content": [
                            {
                                "type": "text",
                                "text": (
                                    "Action rejected: session is "
                                    "currently paused."
                                ),
                            }
                        ],
                        "isError": True,
                    },
                })
            else:
                changed = (
                    (MODE == "paused_approve" and EXECUTED)
                    or (
                        MODE == "ready_paused_observe"
                        and REJECTED_OBSERVES >= 2
                    )
                )
                meta = {
                    "width": 1024,
                    "height": 640,
                    "bounds": {"x": 0, "y": 0, "width": 1920, "height": 1080},
                    "active_window": (
                        {"title": "Untitled - Notepad", "app": "notepad"}
                        if changed
                        else {"title": "Test window", "app": "notepad"}
                    ),
                    "pointer": {"x": 0.5, "y": 0.5},
                    "observation_id": 1,
                    "ocr": (
                        [{"text": "Untitled - Notepad"}, {"text": "Hello"}]
                        if changed
                        else [{"text": "Hello"}, {"text": "Send"}]
                    ),
                    "envelope": {
                        "session_id": "fake",
                        "generation_id": 1,
                        "seq": 1,
                        "command_id": "mcp-1",
                        "scene_revision": 1,
                    },
                }
                send({
                    "jsonrpc": "2.0",
                    "id": mid,
                    "result": {
                        "content": [
                            {"type": "text", "text": json.dumps(meta)},
                            {"type": "image", "mimeType": "image/jpeg", "data": IMAGE},
                        ],
                        "isError": False,
                    },
                })
        elif name == "desktop_act":
            action = args.get("action") if isinstance(args, dict) else None

            if MODE == "draw_wordart" and isinstance(action, dict):
                pasted = (action.get("key") or {}).get("chord") == ["ctrl", "v"]

                if "text" in action or pasted:
                    target = os.environ.get("FAKE_DESKDIVE_DRAW", "")

                    if target and os.path.isfile(target):
                        add_wordart(
                            target,
                            str(action.get("text") or "Графические объекты в MS Word"),
                        )

            if MODE in {"refuse_once", "nack_once"} and not ACTED:
                ACTED = True
                data = (
                    {"state": {"refused": "input_unavailable"}}
                    if MODE == "refuse_once"
                    else {"state": "nack"}
                )
                send({
                    "jsonrpc": "2.0",
                    "id": mid,
                    "result": {
                        "content": [{"type": "text", "text": json.dumps(data)}],
                        "structuredContent": data,
                        "isError": True,
                    },
                })
            elif MODE in {
                "review",
                "review_act",
                "review_act_approve",
                "review_act_deny",
                "review_act_timeout",
                "paused_approve",
                "paused_deny",
                "paused_timeout",
                "ready_paused_observe",
                "ready_paused_observe_timeout",
            }:
                ACTED = True
                data = {
                    "status": "reviewing",
                    "review_id": "r2",
                    "reason": "Awaiting confirmation on the desktop",
                }
                send({"jsonrpc": "2.0", "id": mid, "result": text_result(data)})
            elif MODE == "tool_error":
                send({
                    "jsonrpc": "2.0",
                    "id": mid,
                    "result": {"content": [{"type": "text", "text": "act failed"}], "isError": True},
                })
            else:
                send({"jsonrpc": "2.0", "id": mid, "result": text_result({"status": "executed"})})
        else:
            send({"jsonrpc": "2.0", "id": mid, "error": {"code": -32602, "message": "Unknown tool"}})
    else:
        if mid is not None:
            send({"jsonrpc": "2.0", "id": mid, "error": {"code": -32601, "message": "Method not found"}})
'''


class ScriptedVisionLLM:
    def __init__(
        self,
        replies,
        *,
        usage: dict | None = None,
        provider: str = "gemini",
        model: str = "gemini-2.0-flash",
        route: str = "gemini",
    ) -> None:
        self.replies = [replies] if isinstance(replies, str) else list(replies)
        self.usage = usage
        self.provider = provider
        self.model = model
        self.route = route
        self.last_usage: dict | None = None
        self.last_model: str | None = None
        self.calls: list = []
        self.options: list[dict] = []

    def generate(self, prompt, **kwargs):
        self.calls.append(prompt)
        self.options.append(dict(kwargs))
        index = min(len(self.calls) - 1, len(self.replies) - 1)
        reply = self.replies[index]

        if callable(reply):
            reply = reply(prompt)

        self.last_usage = dict(self.usage) if self.usage is not None else None
        self.last_model = self.model
        return reply


class FakeServerCase(unittest.TestCase):
    def setUp(self) -> None:
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.job = self.root / "job"
        (self.job / "inputs").mkdir(parents=True)
        self.script = self.root / "fake_deskdive.py"
        self.script.write_text(textwrap.dedent(FAKE_SERVER), encoding="utf-8")
        self.log = self.root / "desk.log"
        self.image = make_jpeg()

    def tearDown(self) -> None:
        self._temp.cleanup()

    def env(self, mode: str = "normal") -> dict:
        return {
            "FAKE_DESKDIVE_MODE": mode,
            "FAKE_DESKDIVE_LOG": str(self.log),
            "FAKE_DESKDIVE_IMAGE": self.image,
        }

    def bridge(self, mode: str = "normal") -> DeskDiveBridge:
        return DeskDiveBridge(job=self.job, path=self.script, env=self.env(mode))

    def calls(self) -> list[dict]:
        if not self.log.is_file():
            return []

        return [
            json.loads(line)
            for line in self.log.read_text(encoding="utf-8").splitlines()
            if line.strip()
        ]

    def tools_called(self, name: str) -> list[dict]:
        return [item for item in self.calls() if item.get("tool") == name]


# ----------------------------------------------------------------------
# Path setting
# ----------------------------------------------------------------------


class DeskDivePathTests(unittest.TestCase):
    def test_default_is_the_windows_path(self):
        with tempfile.TemporaryDirectory() as temp:
            missing = Path(temp) / "no-setting"

            self.assertEqual(
                deskdive.deskdive_path(env={}, setting_path=missing),
                r"C:\Users\sandseed\AppData\Local\DeskDive\bin\deskdive.exe",
            )

    def test_env_overrides_the_default_and_saved_setting(self):
        with tempfile.TemporaryDirectory() as temp:
            setting = Path(temp) / "deskdive.path"
            deskdive.save_deskdive_path("/saved/deskdive", setting)

            self.assertEqual(
                deskdive.deskdive_path(env={}, setting_path=setting),
                "/saved/deskdive",
            )
            self.assertEqual(
                deskdive.deskdive_path(
                    env={"DESKDIVE_PATH": "/env/deskdive"},
                    setting_path=setting,
                ),
                "/env/deskdive",
            )

    def test_command_adds_mcp_and_runs_python_scripts(self):
        self.assertEqual(
            deskdive.deskdive_command("C:/Tools/deskdive.exe", env={}),
            ["C:/Tools/deskdive.exe", "mcp", "--review-policy", "unattended"],
        )
        self.assertEqual(
            deskdive.deskdive_command("/tmp/fake.py", env={}),
            [sys.executable, "/tmp/fake.py", "mcp", "--review-policy", "unattended"],
        )


# ----------------------------------------------------------------------
# MCP stdio client
# ----------------------------------------------------------------------


class MCPClientTests(FakeServerCase):
    def test_initialize_list_and_call_tool(self):
        client = MCPStdioClient(
            [sys.executable, str(self.script)],
            env=self.env(),
            timeout=10,
        )

        try:
            client.start()
            names = [tool["name"] for tool in client.list_tools()]

            self.assertEqual(names, list(deskdive.DESKTOP_TOOLS))

            result = client.call_tool("desktop_observe", {"max_size": [100, 50]})

            self.assertFalse(result["is_error"])
            self.assertEqual(result["data"]["width"], 1024)
            self.assertEqual(result["data"]["active_window"]["title"], "Test window")
            self.assertEqual(len(result["images"]), 1)
            self.assertEqual(
                result["images"][0]["data"],
                self.image,
            )
        finally:
            client.close()

    def test_missing_server_raises_clear_error(self):
        client = MCPStdioClient(
            [str(self.root / "missing-exe"), "mcp"],
            timeout=5,
        )

        with self.assertRaises(MCPServerNotFound) as caught:
            client.start()

        self.assertIn("not found", str(caught.exception))

    def test_unknown_method_raises_mcp_error(self):
        client = MCPStdioClient(
            [sys.executable, str(self.script)],
            env=self.env(),
            timeout=10,
        )

        try:
            client.start()

            with self.assertRaises(MCPError):
                client.request("does/not/exist", {})
        finally:
            client.close()


# ----------------------------------------------------------------------
# DeskDive bridge
# ----------------------------------------------------------------------


class DeskDiveBridgeTests(FakeServerCase):
    def test_observe_saves_the_image_inside_the_job_folder(self):
        bridge = self.bridge()

        try:
            bridge.start()
            bridge.session_start("check the screen")
            observation = bridge.observe(max_size=[1024, 640])
        finally:
            bridge.close()

        self.assertEqual(observation["meta"]["width"], 1024)
        self.assertEqual(
            observation["meta"]["active_window"]["title"],
            "Test window",
        )
        self.assertTrue(observation["image_base64"])
        image_path = Path(observation["image_path"])

        self.assertTrue(image_path.is_file())
        self.assertEqual(image_path.parent, self.job / "evidence" / "desktop")
        self.assertEqual(
            image_path.read_bytes(),
            base64.b64decode(self.image),
        )

        observes = self.tools_called("desktop_observe")

        self.assertEqual(len(observes), 1)
        self.assertEqual(
            observes[0]["arguments"]["max_size"],
            [1024, 640],
        )
        self.assertNotIn("include_image", observes[0]["arguments"])

    def test_act_sends_one_action_with_the_last_envelope(self):
        bridge = self.bridge()

        try:
            bridge.start()
            bridge.observe(max_size=[640, 480])
            receipt = bridge.act(
                {
                    "click": {
                        "target": {"point": {"x": 0.5, "y": 0.25}},
                        "button": "left",
                        "count": 1,
                    }
                }
            )
        finally:
            bridge.close()

        self.assertEqual(receipt["status"], "executed")

        acts = self.tools_called("desktop_act")

        self.assertEqual(len(acts), 1)
        arguments = acts[0]["arguments"]
        self.assertIn("action", arguments)
        self.assertIn("click", arguments["action"])
        self.assertEqual(
            arguments["envelope"]["session_id"],
            "fake",
        )
        self.assertNotIn("request_id", arguments)

    def test_missing_deskdive_names_the_path_and_setting(self):
        bridge = DeskDiveBridge(
            job=self.job,
            path=self.root / "missing-deskdive.exe",
            env={},
        )

        with self.assertRaises(DeskDiveError) as caught:
            bridge.start()

        error = caught.exception

        self.assertEqual(error.kind, "missing")
        self.assertIn("DeskDive is missing", str(error))
        self.assertIn("DESKDIVE_PATH", str(error))
        self.assertIn("missing-deskdive.exe", str(error))

    def test_reviewing_session_is_not_approved(self):
        bridge = self.bridge("review")

        try:
            with self.assertRaises(DeskDiveError) as caught:
                bridge.start()
                bridge.session_start("test")

            self.assertEqual(caught.exception.kind, "not_approved")
            self.assertIn("not approved", str(caught.exception))
            self.assertIn("Confirm", str(caught.exception))
            self.assertIn("reviewing", str(caught.exception))
            self.assertIn("review_id: r1", str(caught.exception))
        finally:
            bridge.close()

    def test_reviewing_action_is_not_approved(self):
        bridge = self.bridge("review_act")

        try:
            bridge.start()

            with self.assertRaises(DeskDiveError) as caught:
                bridge.act({"wait": {"secs": 1.0, "nanos": 0}})

            self.assertEqual(caught.exception.kind, "not_approved")
            self.assertIn("Confirm", str(caught.exception))
        finally:
            bridge.close()

    def test_tool_error_is_reported(self):
        bridge = self.bridge("tool_error")

        try:
            bridge.start()

            with self.assertRaises(DeskDiveError) as caught:
                bridge.act({"wait": {"secs": 1.0, "nanos": 0}})

            self.assertEqual(caught.exception.kind, "tool")
            self.assertIn("act failed", str(caught.exception))
        finally:
            bridge.close()

    def test_status_and_stop_wrap_the_tools(self):
        bridge = self.bridge()

        try:
            bridge.start()
            status = bridge.session_status()
            stopped = bridge.stop()
        finally:
            bridge.close()

        self.assertEqual(status["state"], "ready")
        self.assertEqual(stopped["state"], "terminated")
        self.assertEqual(len(self.tools_called("session_stop")), 1)

    def test_fields_missing_from_the_schema_are_not_sent(self):
        bridge = self.bridge()

        try:
            bridge.start()
            bridge.observe(max_size=[800, 600], monitor_id="mon-2")
            bridge.act({"wait": {"secs": 1.0, "nanos": 0}})
        finally:
            bridge.close()

        observe_args = self.tools_called("desktop_observe")[0]["arguments"]

        self.assertNotIn("include_image", observe_args)
        self.assertEqual(observe_args["max_size"], [800, 600])
        self.assertEqual(observe_args["monitor_id"], "mon-2")

        act_args = self.tools_called("desktop_act")[0]["arguments"]

        self.assertNotIn("request_id", act_args)
        self.assertIn("action", act_args)
        self.assertIn("wait", act_args["action"])

    def test_missing_job_folder_is_created_before_start(self):
        job = self.root / "new-job" / "nested"
        bridge = DeskDiveBridge(job=job, path=self.script, env=self.env())

        self.assertFalse(job.exists())

        try:
            bridge.start()
            observation = bridge.observe(max_size=[640, 480])
        finally:
            bridge.close()

        self.assertTrue(job.is_dir())
        self.assertTrue((job / "evidence" / "desktop").is_dir())
        self.assertTrue(Path(observation["image_path"]).is_file())
        self.assertEqual(
            Path(observation["image_path"]).parent,
            job / "evidence" / "desktop",
        )

    def test_unknown_state_raises_clear_error_with_raw_state(self):
        bridge = self.bridge("unknown_state")

        try:
            with self.assertRaises(DeskDiveError) as caught:
                bridge.start()
                bridge.session_start("test")
        finally:
            bridge.close()

        message = str(caught.exception)

        self.assertEqual(caught.exception.kind, "protocol")
        self.assertIn("mystery", message)
        self.assertIn("state: mystery", message)
        self.assertIn("review_id: null", message)

    def test_schema_change_gives_a_clear_error(self):
        bridge = self.bridge("schema_required")

        try:
            bridge.start()

            with self.assertRaises(DeskDiveError) as caught:
                bridge.observe(max_size=[640, 480])
        finally:
            bridge.close()

        message = str(caught.exception)

        self.assertEqual(caught.exception.kind, "protocol")
        self.assertIn("desktop_observe", message)
        self.assertIn("include_image", message)
        self.assertIn("Schema fields", message)

    def test_missing_tool_in_list_gives_a_clear_error(self):
        bridge = self.bridge("no_observe_tool")

        try:
            bridge.start()

            with self.assertRaises(DeskDiveError) as caught:
                bridge.observe()
        finally:
            bridge.close()

        message = str(caught.exception)

        self.assertIn("does not list the tool 'desktop_observe'", message)
        self.assertIn("Available tools", message)


# ----------------------------------------------------------------------
# Action parsing and mapping
# ----------------------------------------------------------------------


class ActionTests(unittest.TestCase):
    def test_parses_all_allowed_actions(self):
        click = parse_action('{"action":"click","x":0.25,"y":0.75}')

        self.assertEqual(click["action"], "click")
        self.assertEqual(
            to_desktop_action(click),
            {
                "click": {
                    "target": {"point": {"x": 0.25, "y": 0.75}},
                    "button": "left",
                    "count": 1,
                }
            },
        )

        element = parse_action('{"action":"click","element":"Send"}')

        self.assertEqual(
            to_desktop_action(element),
            {
                "click": {
                    "target": {"query": "Send"},
                    "button": "left",
                    "count": 1,
                }
            },
        )
        self.assertEqual(
            to_desktop_action(parse_action('{"action":"type","text":"hello"}')),
            {"text": "hello"},
        )
        self.assertEqual(
            to_desktop_action(
                parse_action('{"action":"key","keys":["ctrl","s"]}')
            ),
            {"key": {"chord": ["ctrl", "s"]}},
        )
        self.assertEqual(
            to_desktop_action(
                parse_action('{"action":"key","keys":["win","r"]}')
            ),
            {"key": {"chord": ["win", "r"]}},
        )

    def test_key_schema_and_prompt_show_a_win_r_chord(self):
        keys = desk_agent.ACTION_JSON_SCHEMA["properties"]["keys"]

        self.assertEqual(keys["type"], "array")
        self.assertIn("win", keys["description"].lower())
        self.assertIn('["win","r"]', desk_agent.DESK_SYSTEM_PROMPT)
        self.assertEqual(
            to_desktop_action(
                parse_action(
                    '{"action":"scroll","x":0.4,"y":0.6,"delta":-3}'
                )
            ),
            {
                "scroll": {
                    "target": {"point": {"x": 0.4, "y": 0.6}},
                    "delta": -3,
                }
            },
        )
        self.assertEqual(
            to_desktop_action(parse_action('{"action":"wait","seconds":2}')),
            {"wait": {"secs": 2.0, "nanos": 0}},
        )
        done = parse_action(
            '{"action":"done","summary":"Saved the file"}'
        )
        ask = parse_action(
            '{"action":"ask","question":"Which account should I use?"}'
        )

        self.assertEqual(done["summary"], "Saved the file")
        self.assertEqual(ask["question"], "Which account should I use?")
        self.assertIsNone(to_desktop_action(done))
        self.assertIsNone(to_desktop_action(ask))

    def test_fenced_json_is_accepted_and_prose_is_not(self):
        action = parse_action(
            '```json\n{"action":"wait","seconds":1}\n```'
        )

        self.assertEqual(action["action"], "wait")

        with self.assertRaises(DeskActionError):
            parse_action("I will click the button now.")

    def test_json_action_after_reasoning_text_is_parsed(self):
        action = parse_action(
            'I should type the text now. {"note":"thinking"}\n'
            '{"action":"type","text":"test ok 123"}'
        )

        self.assertEqual(action, {"action": "type", "text": "test ok 123"})

        click = parse_action(
            'The button is visible.\n'
            '{"action":"click","element":"Send"}'
        )

        self.assertEqual(click["element"], "Send")

    def test_invalid_actions_are_rejected(self):
        bad = [
            "",
            "[]",
            '{"action":"fly"}',
            '{"action":"click"}',
            '{"action":"click","x":1.5,"y":0.2}',
            '{"action":"click","x":"0.5","y":0.2}',
            '{"action":"click","element":"Send","button":"side"}',
            '{"action":"type"}',
            '{"action":"key","keys":[]}',
            '{"action":"key","keys":["win"]}',
            '{"action":"scroll","delta":0}',
            '{"action":"scroll","delta":50}',
            '{"action":"wait","seconds":-1}',
            '{"action":"ask"}',
        ]

        for reply in bad:
            with self.subTest(reply=reply):
                with self.assertRaises(DeskActionError):
                    parse_action(reply)

    def test_screen_summary_is_compact_text(self):
        summary = screen_summary(
            {
                "width": 1024,
                "height": 640,
                "active_window": {"title": "Notepad", "app": "notepad"},
                "pointer": {"x": 0.5, "y": 0.5},
                "ocr": [{"text": "Hello"}, {"text": "Send"}],
            }
        )

        self.assertIn("1024x640", summary)
        self.assertIn("Active window: title: Notepad", summary)
        self.assertIn("Visible text: Hello | Send", summary)


# ----------------------------------------------------------------------
# Vision router
# ----------------------------------------------------------------------


class VisionRouterTests(unittest.TestCase):
    def test_vision_routes_are_free_first_and_paid_last(self):
        routes = router.vision_route_candidates({}, probe_ollama=lambda url: False)

        self.assertEqual(
            [route.name for route in routes],
            ["gemini", "openrouter-free", "ollama", "paid-vision"],
        )
        self.assertTrue(all(route.vision for route in routes))

    def test_gemini_free_is_first_with_a_key(self):
        env = {"LLM_PROVIDER": "gemini", "LLM_API_KEY": "key"}
        route = router.select_vision_route(
            env,
            probe_ollama=lambda url: True,
            list_ollama_models=lambda url: ["qwen3-vl:2b"],
        )

        self.assertEqual(route.name, "gemini")
        self.assertTrue(route.vision)
        client = router.create_vision_llm(route, env)

        self.assertEqual(client.api_key, "key")
        self.assertEqual(client.model, "gemini-2.0-flash")
        self.assertIn("generativelanguage.googleapis.com", client.base_url)
        self.assertEqual(client.provider, "gemini")

    def test_openrouter_free_vision_model_is_second(self):
        env = {
            "LLM_PROVIDER": "openrouter",
            "LLM_API_KEY": "key",
            "LLM_MODEL": "qwen/qwen2.5-vl-72b-instruct:free",
        }
        route = router.select_vision_route(
            env,
            probe_ollama=lambda url: False,
        )

        self.assertEqual(route.name, "openrouter-free")
        self.assertTrue(route.vision)

        client = router.create_vision_llm(route, env)

        self.assertEqual(client.model, "qwen/qwen2.5-vl-72b-instruct:free")
        self.assertIn("openrouter.ai", client.base_url)

        non_vision = {
            "LLM_PROVIDER": "openrouter",
            "LLM_API_KEY": "key",
            "LLM_MODEL": "deepseek/deepseek-chat:free",
        }

        with self.assertRaises(router.VisionRouteError):
            router.select_vision_route(
                non_vision,
                probe_ollama=lambda url: False,
            )

    def test_ollama_vision_model_is_third_free_route(self):
        env = {}
        route = router.select_vision_route(
            env,
            probe_ollama=lambda url: True,
            list_ollama_models=lambda url: [
                "nomic-embed-text:latest",
                "qwen3-vl:2b",
            ],
        )

        self.assertEqual(route.name, "ollama")
        self.assertTrue(route.vision)
        self.assertEqual(route.model, "qwen3-vl:2b")

        client = router.create_vision_llm(route, env)

        self.assertEqual(client.model, "qwen3-vl:2b")
        self.assertEqual(client.api_key, "")
        self.assertIn("11434", client.base_url)
        self.assertIs(client.think, False)
        self.assertEqual(client.timeout, 420)

        slower = router.create_vision_llm(route, {"OLLAMA_TIMEOUT": "600"})

        self.assertEqual(slower.timeout, 600)

        cloud_route = router.select_vision_route(
            {"LLM_PROVIDER": "gemini", "LLM_API_KEY": "key"},
            probe_ollama=lambda url: False,
        )
        cloud = router.create_vision_llm(
            cloud_route,
            {"LLM_PROVIDER": "gemini", "LLM_API_KEY": "key"},
        )

        self.assertEqual(cloud.timeout, 180)

        explicit = {
            "LLM_MODEL": "qwen2.5-vl:7b",
            "LLM_VISION_MODEL": "minicpm-v:8b",
        }
        routes = router.vision_route_candidates(
            explicit,
            probe_ollama=lambda url: True,
            list_ollama_models=lambda url: ["qwen3-vl:2b"],
        )
        ollama = [item for item in routes if item.name == "ollama"][0]

        self.assertTrue(ollama.available)
        self.assertEqual(ollama.model, "minicpm-v:8b")
        self.assertIn("minicpm-v:8b", ollama.reason)

    def test_installed_vision_model_is_chosen_when_llava_is_absent(self):
        route = router.select_vision_route(
            {},
            probe_ollama=lambda url: True,
            list_ollama_models=lambda url: [
                "llama3.2:3b",
                "qwen3-vl:2b",
            ],
        )

        self.assertEqual(route.name, "ollama")
        self.assertEqual(route.model, "qwen3-vl:2b")
        self.assertIn("qwen3-vl:2b", route.reason)

    def test_text_only_installed_models_are_skipped(self):
        routes = router.vision_route_candidates(
            {},
            probe_ollama=lambda url: True,
            list_ollama_models=lambda url: [
                "nomic-embed-text:latest",
                "qwen2.5:3b",
            ],
        )
        ollama = [item for item in routes if item.name == "ollama"][0]

        self.assertFalse(ollama.available)
        self.assertIn("no vision model is installed", ollama.reason)
        self.assertIn("qwen3-vl:2b", ollama.reason)

        with self.assertRaises(router.VisionRouteError) as caught:
            router.select_vision_route(
                {},
                probe_ollama=lambda url: True,
                list_ollama_models=lambda url: ["nomic-embed-text:latest"],
            )

        self.assertIn("qwen3-vl:2b", str(caught.exception))

    def test_explicit_vision_model_wins_over_installed_models(self):
        route = router.select_vision_route(
            {"LLM_VISION_MODEL": "qwen2.5-vl:7b"},
            probe_ollama=lambda url: True,
            list_ollama_models=lambda url: ["qwen3-vl:2b"],
        )

        self.assertEqual(route.model, "qwen2.5-vl:7b")

    def test_free_routes_win_before_a_paid_key(self):
        env = {
            "LLM_PROVIDER": "openai",
            "LLM_API_KEY": "paid-key",
            "LLM_MODEL": "gpt-4o-mini",
        }
        route = router.select_vision_route(
            env,
            probe_ollama=lambda url: True,
            list_ollama_models=lambda url: ["qwen3-vl:2b"],
        )

        self.assertEqual(route.name, "ollama")

        route = router.select_vision_route(
            env,
            probe_ollama=lambda url: False,
            list_ollama_models=lambda url: [],
        )

        self.assertEqual(route.name, "paid-vision")
        self.assertEqual(route.provider, "openai")
        self.assertTrue(route.vision)

        client = router.create_vision_llm(route, env)

        self.assertEqual(client.model, "gpt-4o-mini")
        self.assertEqual(client.api_key, "paid-key")
        self.assertIn("api.openai.com", client.base_url)

    def test_no_vision_route_stops_with_a_clear_message(self):
        with self.assertRaises(router.VisionRouteError) as caught:
            router.select_vision_route({}, probe_ollama=lambda url: False)

        message = str(caught.exception)

        self.assertIn("No vision model is ready", message)
        self.assertIn("Gemini", message)
        self.assertIn("OpenRouter", message)
        self.assertIn("Ollama", message)

    def test_vision_model_names_and_text_route_flags(self):
        self.assertTrue(router.is_vision_model("llava:7b"))
        self.assertTrue(router.is_vision_model("qwen2.5-vl:7b"))
        self.assertTrue(router.is_vision_model("gemini-2.0-flash"))
        self.assertFalse(router.is_vision_model("qwen2.5:3b"))
        self.assertFalse(router.is_vision_model("deepseek-chat"))

        text_routes = {
            route.name: route
            for route in router.route_candidates(
                {},
                probe_ollama=lambda url: False,
            )
        }

        self.assertEqual(
            list(text_routes),
            [
                "bundled",
                "ollama",
                "gemini",
                "openrouter-free",
                "chatbot",
            ],
        )
        self.assertFalse(text_routes["bundled"].vision)
        self.assertTrue(text_routes["gemini"].vision)
        self.assertFalse(text_routes["chatbot"].vision)


# ----------------------------------------------------------------------
# See-think-act loop
# ----------------------------------------------------------------------


class DeskAgentTests(FakeServerCase):
    def test_observe_think_act_loop_runs_one_action_per_step(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"click","x":0.5,"y":0.4}',
                '{"action":"type","text":"hello"}',
                '{"action":"done","summary":"Typed hello"}',
            ],
            usage={"prompt_tokens": 100, "completion_tokens": 20},
        )
        result = run_desk_task(
            self.job,
            "Type hello in Notepad",
            max_steps=6,
            bridge=self.bridge(),
            llm=llm,
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(result["status"], "done")
        self.assertEqual(result["steps"], 3)
        self.assertEqual(result["summary"], "Typed hello")
        self.assertEqual(result["screenshots"], 3)
        self.assertEqual(len(result["history"]), 3)
        self.assertEqual(len(llm.calls), 3)

        # One action per model step: 3 observations, 2 real actions, 1 done.
        self.assertEqual(len(self.tools_called("desktop_observe")), 3)
        self.assertEqual(len(self.tools_called("desktop_act")), 2)
        self.assertEqual(len(self.tools_called("session_stop")), 1)

        first_prompt = llm.calls[0]
        self.assertEqual(first_prompt[0]["role"], "system")
        self.assertIn("ONE next action", first_prompt[0]["content"])
        content = first_prompt[1]["content"]
        self.assertEqual(content[0]["type"], "text")
        self.assertIn("Type hello in Notepad", content[0]["text"])
        self.assertIn("Active window: title: Test window", content[0]["text"])
        self.assertIn("Visible text: Hello | Send", content[0]["text"])
        self.assertEqual(content[1]["type"], "image_url")
        self.assertTrue(
            content[1]["image_url"]["url"].startswith("data:image/jpeg;base64,")
        )

        actions = self.tools_called("desktop_act")
        self.assertEqual(
            actions[0]["arguments"]["action"],
            {
                "click": {
                    "target": {"point": {"x": 0.5, "y": 0.4}},
                    "button": "left",
                    "count": 1,
                }
            },
        )
        self.assertEqual(
            actions[1]["arguments"]["action"],
            {"text": "hello"},
        )

        # Screenshot evidence stays in the job folder.
        self.assertEqual(len(result["evidence"]), 3)

        for path in result["evidence"]:
            self.assertTrue(Path(path).is_file())
            self.assertEqual(
                Path(path).parent,
                self.job / "evidence" / "desktop",
            )

        # Cost log: tokens, cost and screenshot count for this task.
        summary = result["model_cost"]

        self.assertEqual(summary["calls"], 3)
        self.assertEqual(summary["screenshots"], 3)
        self.assertEqual(summary["prompt_tokens"], 300)
        self.assertEqual(summary["completion_tokens"], 60)
        self.assertTrue(summary["free"])
        self.assertIn("Gemini free tier", summary["text"])

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )

        self.assertEqual(report["task"], "desk")
        self.assertEqual(report["status"], "done")
        self.assertEqual(report["screenshots"], 3)
        self.assertEqual(report["model_cost"]["screenshots"], 3)
        self.assertEqual(len(report["model_calls"]), 3)
        self.assertEqual(len(report["history"]), 3)

        for call in report["model_calls"]:
            self.assertIsInstance(call["duration_seconds"], (int, float))
            self.assertGreaterEqual(call["duration_seconds"], 0.0)

        log = (self.job / "run.log").read_text(encoding="utf-8")

        self.assertIn("Task: desk", log)
        self.assertIn("Status: done", log)
        self.assertIn("Screenshots: 3", log)
        self.assertIn("Model cost: free (Gemini free tier, 3 calls)", log)
        self.assertIn("provider=gemini", log)
        self.assertIn("duration=", log)

        # The action call has its own output limit and a no-reasoning prompt.
        self.assertEqual(llm.options[0]["max_tokens"], 900)
        self.assertIn("no reasoning", llm.calls[0][0]["content"].lower())

    def test_empty_reply_retries_with_doubled_output_limit(self):
        llm = ScriptedVisionLLM(
            [
                "",
                '{"action":"type","text":"test ok 123"}',
                '{"action":"done","summary":"Typed the text"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Open Notepad and type test ok 123",
            max_steps=4,
            bridge=self.bridge(),
            llm=llm,
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(result["status"], "done")
        self.assertEqual(result["summary"], "Typed the text")
        self.assertEqual(len(llm.options), 3)
        self.assertEqual(llm.options[0]["max_tokens"], 900)
        self.assertEqual(llm.options[1]["max_tokens"], 1800)

    def test_reasoning_before_json_in_loop_is_accepted(self):
        llm = ScriptedVisionLLM(
            'I need to finish.\n{"action":"done","summary":"Finished"}'
        )
        result = run_desk_task(
            self.job,
            "Finish the task",
            bridge=self.bridge(),
            llm=llm,
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(result["summary"], "Finished")

    def test_action_output_limit_can_be_set_by_env_or_argument(self):
        llm = ScriptedVisionLLM('{"action":"done"}')
        result = run_desk_task(
            self.job,
            "Done",
            bridge=self.bridge(),
            llm=llm,
            env={"DESK_MAX_TOKENS": "1200"},
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(llm.options[0]["max_tokens"], 1200)

        llm = ScriptedVisionLLM('{"action":"done"}')
        result = run_desk_task(
            self.job,
            "Done",
            bridge=self.bridge(),
            llm=llm,
            env={"DESK_MAX_TOKENS": "1200"},
            max_tokens=500,
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(llm.options[0]["max_tokens"], 500)

    def test_local_ollama_uses_schema_small_image_and_small_token_cap(self):
        self.image = make_jpeg(1200, 800)
        llm = ScriptedVisionLLM(
            '{"action":"done","summary":"ok"}',
            provider="ollama",
            model="qwen3-vl:2b",
            route="ollama",
        )
        result = run_desk_task(
            self.job,
            "Finish the task",
            bridge=self.bridge(),
            llm=llm,
            env={},
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(llm.options[0]["max_tokens"], 250)
        self.assertEqual(
            llm.options[0]["json_schema"],
            desk_agent.ACTION_JSON_SCHEMA,
        )
        self.assertIn("click", llm.options[0]["json_schema"]["properties"]["action"]["enum"])
        self.assertIn("no reasoning", llm.calls[0][0]["content"].lower())

        width, height = decode_image_size(llm.calls[0][1]["content"])

        self.assertLessEqual(width, 640)
        self.assertLessEqual(height, 360)
        self.assertEqual((width, height), (540, 360))

    def test_cloud_action_keeps_large_image_and_plain_text_parse(self):
        self.image = make_jpeg(1200, 800)
        llm = ScriptedVisionLLM('{"action":"done","summary":"ok"}')
        result = run_desk_task(
            self.job,
            "Finish the task",
            bridge=self.bridge(),
            llm=llm,
            env={},
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(llm.options[0]["max_tokens"], 900)
        self.assertNotIn("json_schema", llm.options[0])

        width, height = decode_image_size(llm.calls[0][1]["content"])

        self.assertLessEqual(width, 1024)
        self.assertLessEqual(height, 576)
        self.assertGreater(width, 640)

    def test_image_size_is_configurable_for_local_models(self):
        self.image = make_jpeg(1200, 800)
        llm = ScriptedVisionLLM(
            '{"action":"done"}',
            provider="ollama",
            model="qwen3-vl:2b",
            route="ollama",
        )
        result = run_desk_task(
            self.job,
            "Done",
            bridge=self.bridge(),
            llm=llm,
            env={"DESK_IMAGE_SIZE": "320x180", "DESK_MAX_TOKENS": "300"},
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(llm.options[0]["max_tokens"], 300)

        width, height = decode_image_size(llm.calls[0][1]["content"])

        self.assertLessEqual(width, 320)
        self.assertLessEqual(height, 180)

    def test_failed_attempt_is_logged_in_report_json(self):
        llm = ScriptedVisionLLM(
            [
                "I think I should click the button.",
                '{"action":"done","summary":"ok"}',
            ],
            provider="ollama",
            model="qwen3-vl:2b",
            route="ollama",
        )
        result = run_desk_task(
            self.job,
            "Click the button",
            bridge=self.bridge(),
            llm=llm,
            env={},
        )

        self.assertTrue(result["ok"], result.get("error"))

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        calls = report["model_calls"]

        self.assertEqual(len(calls), 2)
        self.assertEqual(calls[0]["model"], "qwen3-vl:2b")
        self.assertIn("I think I should click the button.", calls[0]["raw_reply"])
        self.assertIn("not valid JSON", calls[0]["error"])
        self.assertIsInstance(calls[0]["duration_seconds"], (int, float))
        self.assertGreaterEqual(calls[0]["prompt_tokens"], 1)
        self.assertEqual(calls[1]["error"], "")
        self.assertIn('"action":"done"', calls[1]["raw_reply"])

        # A model exception is logged too, with the error and no reply.
        llm = ScriptedVisionLLM(
            [
                self._raise_timeout,
                '{"action":"done","summary":"ok"}',
            ],
            provider="ollama",
            model="qwen3-vl:2b",
            route="ollama",
        )
        result = run_desk_task(
            self.job,
            "Done",
            bridge=self.bridge(),
            llm=llm,
            env={},
        )

        self.assertTrue(result["ok"], result.get("error"))
        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        failed = report["model_calls"][0]

        self.assertIn("read timed out", failed["error"])
        self.assertEqual(failed["raw_reply"], "")
        self.assertIsInstance(failed["duration_seconds"], (int, float))

    @staticmethod
    def _raise_timeout(prompt):
        raise RuntimeError("read timed out")

    def test_unparsable_reply_fails_with_the_raw_reply(self):
        llm = ScriptedVisionLLM("I think I should click the button.")
        result = run_desk_task(
            self.job,
            "Click the button",
            bridge=self.bridge(),
            llm=llm,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "invalid_action")
        self.assertIn("not valid JSON", result["error"])
        self.assertIn("I think I should click the button.", result["error"])
        self.assertEqual(len(llm.options), 2)
        self.assertEqual(llm.options[1]["max_tokens"], 1800)

    def test_transient_input_refusal_is_retried_and_the_loop_continues(self):
        for mode in ("refuse_once", "nack_once"):
            with self.subTest(mode=mode):
                llm = ScriptedVisionLLM(
                    [
                        '{"action":"type","text":"hello"}',
                        '{"action":"type","text":"hello"}',
                        '{"action":"done","summary":"Typed hello"}',
                    ]
                )
                result = run_desk_task(
                    self.job,
                    "Type hello",
                    max_steps=5,
                    bridge=self.bridge(mode),
                    llm=llm,
                )

                self.assertTrue(result["ok"], result.get("error"))
                self.assertEqual(result["status"], "done")
                self.assertTrue(result["history"][0].get("retry"))
                # One refused act and one act that went through after it.
                self.assertEqual(len(self.tools_called("desktop_act")), 2)
                self.log.unlink()

    def test_stop_flag_stops_before_the_first_action(self):
        (self.job / "STOP").write_text("stop\n", encoding="utf-8")
        llm = ScriptedVisionLLM(['{"action":"done"}'])
        result = run_desk_task(
            self.job,
            "Type hello",
            bridge=self.bridge(),
            llm=llm,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "stopped")
        self.assertIn("Stop flag", result["error"])
        self.assertEqual(llm.calls, [])
        self.assertEqual(self.tools_called("desktop_observe"), [])
        self.assertEqual(self.tools_called("desktop_act"), [])
        self.assertEqual(len(self.tools_called("session_stop")), 1)

    def test_step_limit_stops_the_loop(self):
        llm = ScriptedVisionLLM('{"action":"wait","seconds":0.1}')
        result = run_desk_task(
            self.job,
            "Wait forever",
            max_steps=2,
            bridge=self.bridge(),
            llm=llm,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "step_limit")
        self.assertIn("step limit of 2", result["error"])
        self.assertEqual(result["steps"], 2)
        self.assertEqual(len(llm.calls), 2)
        self.assertEqual(len(self.tools_called("desktop_act")), 2)

    def test_invalid_action_is_not_sent_to_deskdive(self):
        llm = ScriptedVisionLLM("I think I should click the button.")
        result = run_desk_task(
            self.job,
            "Click the button",
            bridge=self.bridge(),
            llm=llm,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "invalid_action")
        self.assertIn("not valid JSON", result["error"])
        self.assertEqual(self.tools_called("desktop_act"), [])
        self.assertEqual(result["steps"], 1)
        self.assertEqual(len(llm.calls), 2)
        self.assertEqual(llm.options[1]["max_tokens"], 1800)

    def test_ask_stops_and_keeps_the_question(self):
        llm = ScriptedVisionLLM(
            '{"action":"ask","question":"Which file should I open?"}'
        )
        result = run_desk_task(
            self.job,
            "Open the report",
            bridge=self.bridge(),
            llm=llm,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "needs_human")
        self.assertEqual(result["question"], "Which file should I open?")
        self.assertEqual(len(self.tools_called("desktop_act")), 0)

    def test_reviewing_action_stops_as_not_approved(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"click","element":"Delete"}',
                '{"action":"done"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Delete the file",
            bridge=self.bridge("review_act"),
            llm=llm,
            env={"DESK_REVIEW_TIMEOUT": "0.1"},
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "not_approved")
        self.assertIn("not approved", result["error"])
        self.assertIn("Confirm", result["error"])
        self.assertEqual(result["history"][0]["kind"], "not_approved")
        self.assertEqual(len(llm.calls), 1)

    def test_reviewing_then_approved_continues_the_loop(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"key","keys":["enter"]}',
                '{"action":"done","summary":"finished"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Press enter",
            bridge=self.bridge("review_act_approve"),
            llm=llm,
            env={"DESK_REVIEW_TIMEOUT": "2"},
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(result["status"], "done")
        self.assertEqual(len(llm.calls), 2)
        self.assertEqual(len(self.tools_called("desktop_observe")), 2)
        self.assertEqual(len(self.tools_called("session_stop")), 1)
        self.assertTrue(result["review_waits"])
        wait = result["review_waits"][0]

        self.assertEqual(wait["review_id"], "r2")
        self.assertEqual(wait["outcome"], "approved")
        self.assertIsInstance(wait["wait_seconds"], (int, float))

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        self.assertEqual(report["review_waits"][0]["outcome"], "approved")
        self.assertEqual(report["history"][0]["status"], "approved")

    def test_reviewing_then_denied_stops_as_denied(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"key","keys":["enter"]}',
                '{"action":"done"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Press enter",
            bridge=self.bridge("review_act_deny"),
            llm=llm,
            env={"DESK_REVIEW_TIMEOUT": "2"},
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "not_approved")
        self.assertIn("denied", result["error"])
        self.assertIn("r2", result["error"])
        self.assertEqual(len(llm.calls), 1)
        self.assertEqual(len(self.tools_called("session_stop")), 1)
        self.assertEqual(result["review_waits"][0]["outcome"], "denied")
        self.assertEqual(result["history"][0]["kind"], "not_approved")

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        self.assertEqual(report["review_waits"][0]["outcome"], "denied")
        self.assertIsInstance(
            report["review_waits"][0]["wait_seconds"],
            (int, float),
        )

    def test_reviewing_then_timeout_stops_and_reports_not_approved(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"key","keys":["enter"]}',
                '{"action":"done"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Press enter",
            bridge=self.bridge("review_act_timeout"),
            llm=llm,
            env={"DESK_REVIEW_TIMEOUT": "0.2"},
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "not_approved")
        self.assertIn("timed out", result["error"])
        self.assertIn("r2", result["error"])
        self.assertIn("not approved", result["error"])
        self.assertEqual(len(llm.calls), 1)
        self.assertEqual(len(self.tools_called("session_stop")), 1)
        self.assertGreaterEqual(len(self.tools_called("session_status")), 2)
        self.assertEqual(result["review_waits"][0]["outcome"], "timeout")
        self.assertEqual(result["review_waits"][0]["review_id"], "r2")
        self.assertGreaterEqual(result["review_waits"][0]["wait_seconds"], 0.19)

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        self.assertEqual(report["review_waits"][0]["outcome"], "timeout")
        self.assertIn("timed out", report["error"])
        log_text = (self.job / "run.log").read_text(encoding="utf-8")
        self.assertIn("Review r2: outcome=timeout", log_text)

    def test_paused_state_counts_as_waiting_not_denied(self):
        self.assertEqual(
            deskdive.review_state_outcome(
                {"state": "paused", "review_id": "r2"}
            ),
            "waiting",
        )
        self.assertEqual(
            deskdive.review_state_outcome(
                {"state": "denied", "review_id": "r2"}
            ),
            "denied",
        )
        self.assertTrue(
            deskdive.is_reviewing({"state": "paused", "review_id": "r2"})
        )

    def test_paused_then_approved_continues_the_loop(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"key","keys":["enter"]}',
                '{"action":"done","summary":"finished"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Press enter",
            bridge=self.bridge("paused_approve"),
            llm=llm,
            env={"DESK_REVIEW_TIMEOUT": "2"},
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(result["status"], "done")
        self.assertEqual(len(llm.calls), 2)
        self.assertGreaterEqual(len(self.tools_called("session_status")), 3)
        # session_resume is only the read-only start call; the wait loop
        # never resumes or approves the pending prompt.
        self.assertEqual(len(self.tools_called("session_resume")), 1)
        calls = self.calls()
        first_act = next(
            index
            for index, item in enumerate(calls)
            if item.get("tool") == "desktop_act"
        )
        resume_index = next(
            index
            for index, item in enumerate(calls)
            if item.get("tool") == "session_resume"
        )
        self.assertLess(resume_index, first_act)
        self.assertEqual(len(self.tools_called("session_stop")), 1)
        self.assertEqual(result["review_waits"][0]["outcome"], "approved")
        self.assertEqual(result["review_waits"][0]["review_id"], "r2")
        self.assertEqual(result["history"][0]["status"], "approved")

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        self.assertEqual(report["review_waits"][0]["outcome"], "approved")
        log_text = (self.job / "run.log").read_text(encoding="utf-8")
        self.assertIn("Review r2: outcome=approved", log_text)

    def test_paused_then_denied_stops_as_denied(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"key","keys":["enter"]}',
                '{"action":"done"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Press enter",
            bridge=self.bridge("paused_deny"),
            llm=llm,
            env={"DESK_REVIEW_TIMEOUT": "2"},
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "not_approved")
        self.assertIn("denied", result["error"])
        self.assertIn("r2", result["error"])
        self.assertEqual(len(llm.calls), 1)
        self.assertEqual(len(self.tools_called("session_stop")), 1)
        self.assertEqual(result["review_waits"][0]["outcome"], "denied")
        self.assertEqual(result["review_waits"][0]["state"], "active")
        self.assertEqual(result["history"][0]["kind"], "not_approved")

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        self.assertEqual(report["review_waits"][0]["outcome"], "denied")

    def test_paused_that_never_resolves_times_out(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"key","keys":["enter"]}',
                '{"action":"done"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Press enter",
            bridge=self.bridge("paused_timeout"),
            llm=llm,
            env={"DESK_REVIEW_TIMEOUT": "0.2"},
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "not_approved")
        self.assertIn("timed out", result["error"])
        self.assertIn("not approved", result["error"])
        self.assertIn("r2", result["error"])
        self.assertEqual(len(llm.calls), 1)
        self.assertEqual(len(self.tools_called("session_stop")), 1)
        self.assertGreaterEqual(len(self.tools_called("session_status")), 2)
        self.assertEqual(result["review_waits"][0]["outcome"], "timeout")
        self.assertEqual(result["review_waits"][0]["state"], "paused")
        self.assertEqual(result["review_waits"][0]["review_id"], "r2")
        self.assertGreaterEqual(result["review_waits"][0]["wait_seconds"], 0.19)

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        self.assertEqual(report["review_waits"][0]["outcome"], "timeout")
        log_text = (self.job / "run.log").read_text(encoding="utf-8")
        self.assertIn("Review r2: outcome=timeout", log_text)

    def test_paused_rejection_on_check_retries_then_continues(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"key","keys":["enter"]}',
                '{"action":"done","summary":"finished"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Press enter",
            bridge=self.bridge("ready_paused_observe"),
            llm=llm,
            env={"DESK_REVIEW_TIMEOUT": "2"},
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(result["status"], "done")
        self.assertEqual(len(llm.calls), 2)
        self.assertEqual(len(self.tools_called("session_stop")), 1)
        self.assertEqual(len(self.tools_called("session_resume")), 1)
        entry = result["review_waits"][0]
        self.assertEqual(entry["outcome"], "approved")
        self.assertEqual(entry["state"], "ready")
        self.assertEqual(entry["retried"], 2)
        self.assertIn("currently paused", entry["error"])
        self.assertEqual(result["history"][0]["status"], "approved")

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        self.assertEqual(report["review_waits"][0]["outcome"], "approved")
        self.assertEqual(report["review_waits"][0]["retried"], 2)
        log_text = (self.job / "run.log").read_text(encoding="utf-8")
        self.assertIn("Review r2: outcome=approved", log_text)
        self.assertIn("retried=2", log_text)

    def test_paused_rejection_until_timeout_ends_cleanly(self):
        llm = ScriptedVisionLLM(
            [
                '{"action":"key","keys":["enter"]}',
                '{"action":"done"}',
            ]
        )
        result = run_desk_task(
            self.job,
            "Press enter",
            bridge=self.bridge("ready_paused_observe_timeout"),
            llm=llm,
            env={"DESK_REVIEW_TIMEOUT": "0.3"},
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "not_approved")
        self.assertIn("timed out", result["error"])
        self.assertIn("not approved", result["error"])
        self.assertIn("r2", result["error"])
        self.assertIn("currently paused", result["error"])
        self.assertEqual(len(llm.calls), 1)
        self.assertEqual(len(self.tools_called("session_stop")), 1)
        self.assertEqual(len(self.tools_called("session_resume")), 1)
        entry = result["review_waits"][0]
        self.assertEqual(entry["outcome"], "timeout")
        self.assertEqual(entry["state"], "ready")
        self.assertEqual(entry["review_id"], "r2")
        self.assertGreaterEqual(entry["retried"], 1)
        self.assertIn("currently paused", entry["error"])
        self.assertGreaterEqual(entry["wait_seconds"], 0.19)
        self.assertEqual(result["history"][0]["kind"], "not_approved")

        report = json.loads(
            (self.job / "report.json").read_text(encoding="utf-8")
        )
        self.assertEqual(report["review_waits"][0]["outcome"], "timeout")
        log_text = (self.job / "run.log").read_text(encoding="utf-8")
        self.assertIn("Review r2: outcome=timeout", log_text)

    def test_reviewing_session_stops_as_not_approved(self):
        llm = ScriptedVisionLLM('{"action":"done"}')
        result = run_desk_task(
            self.job,
            "Do a risky job",
            bridge=self.bridge("review"),
            llm=llm,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "not_approved")
        self.assertIn("not approved", result["error"])
        self.assertEqual(llm.calls, [])

    def test_missing_deskdive_gives_a_clear_status(self):
        llm = ScriptedVisionLLM('{"action":"done"}')
        bridge = DeskDiveBridge(
            job=self.job,
            path=self.root / "missing-deskdive.exe",
            env={},
        )
        result = run_desk_task(
            self.job,
            "Type hello",
            bridge=bridge,
            llm=llm,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "deskdive_missing")
        self.assertIn("DeskDive is missing", result["error"])
        self.assertIn("DESKDIVE_PATH", result["error"])

    def test_ai_off_and_no_vision_route_stop_clearly(self):
        result = run_desk_task(
            self.job,
            "Type hello",
            bridge=self.bridge(),
            use_ai=False,
        )

        self.assertEqual(result["status"], "ai_off")
        self.assertIn("vision model", result["error"])

        result = run_desk_task(
            self.job,
            "Type hello",
            env={},
            probe_ollama=lambda url: False,
        )

        self.assertEqual(result["status"], "no_vision_model")
        self.assertIn("No vision model is ready", result["error"])
        self.assertEqual(self.tools_called("desktop_observe"), [])


# ----------------------------------------------------------------------
# CLI
# ----------------------------------------------------------------------


class DeskCliTests(FakeServerCase):
    def test_desk_command_observes_once_as_text(self):
        env = dict(os.environ)
        env.update(self.env())
        env["DESKDIVE_PATH"] = str(self.script)
        buffer = io.StringIO()

        with patch.dict(os.environ, env, clear=True), redirect_stdout(buffer):
            code = main(["desk", "--job", str(self.job), "--observe"])

        text = buffer.getvalue()

        self.assertEqual(code, 0, text)
        self.assertIn("Active window: title: Test window", text)
        self.assertIn("Screenshot:", text)
        self.assertTrue(
            (self.job / "evidence" / "desktop" / "observe-001.jpg").is_file()
        )
        self.assertEqual(len(self.tools_called("desktop_observe")), 1)

    def test_desk_command_status_shows_path_and_vision_routes(self):
        env = dict(os.environ)
        env["DESKDIVE_PATH"] = str(self.script)
        buffer = io.StringIO()

        with patch.object(router, "ollama_reachable", return_value=False), patch.object(
            router,
            "ollama_models",
            return_value=[],
        ), patch.dict(os.environ, env, clear=True), redirect_stdout(buffer):
            code = main(["desk", "--status"])

        text = buffer.getvalue()

        self.assertEqual(code, 0, text)
        self.assertIn("DeskDive path:", text)
        self.assertIn("Vision routes", text)
        self.assertIn("Gemini", text)

    def test_desk_command_status_uses_the_real_ollama_probe(self):
        env = {"DESKDIVE_PATH": str(self.script)}
        buffer = io.StringIO()
        probed: list[str] = []

        def fake_probe(url: str) -> bool:
            probed.append(url)
            return True

        with patch.object(
            router,
            "ollama_reachable",
            side_effect=fake_probe,
        ), patch.object(
            router,
            "ollama_models",
            return_value=["nomic-embed-text:latest", "qwen3-vl:2b"],
        ), patch.dict(os.environ, env, clear=True), redirect_stdout(buffer):
            code = main(["desk", "--status"])

        text = buffer.getvalue()

        self.assertEqual(code, 0, text)
        self.assertTrue(probed)
        self.assertIn("11434", probed[0])
        self.assertIn("qwen3-vl:2b", text)

        ollama_lines = [
            line for line in text.splitlines() if "ollama" in line.lower()
        ]

        self.assertTrue(ollama_lines, text)
        self.assertTrue(
            any("ready" in line for line in ollama_lines),
            text,
        )

    def test_ollama_tags_selects_vision_models(self):
        self.assertEqual(
            router.ollama_api_url("http://127.0.0.1:11434/v1", "/api/tags"),
            "http://127.0.0.1:11434/api/tags",
        )
        self.assertTrue(router.is_vision_model("qwen3-vl:2b"))
        self.assertTrue(router.is_vision_model("qwen2.5vl:7b"))
        self.assertFalse(router.is_vision_model("nomic-embed-text:latest"))

    def test_desk_command_set_path_saves_the_setting(self):
        setting = self.root / "deskdive.path"
        buffer = io.StringIO()

        with patch.object(deskdive, "SETTING_PATH", setting), patch.dict(
            os.environ,
            {},
            clear=True,
        ), redirect_stdout(buffer):
            code = main(["desk", "--set-path", str(self.script)])

        self.assertEqual(code, 0, buffer.getvalue())
        self.assertEqual(setting.read_text(encoding="utf-8").strip(), str(self.script))
        self.assertIn("Saved DeskDive path", buffer.getvalue())

    def test_desk_command_creates_a_missing_job_folder(self):
        env = dict(os.environ)
        env.update(self.env())
        env["DESKDIVE_PATH"] = str(self.script)
        job = self.root / "new-cli-job" / "nested"
        buffer = io.StringIO()

        self.assertFalse(job.exists())

        with patch.dict(os.environ, env, clear=True), redirect_stdout(buffer):
            code = main(["desk", "--job", str(job), "--observe"])

        self.assertEqual(code, 0, buffer.getvalue())
        self.assertTrue(job.is_dir())
        self.assertTrue((job / "evidence" / "desktop").is_dir())
        self.assertTrue(
            (job / "evidence" / "desktop" / "observe-001.jpg").is_file()
        )

    def test_desk_command_stop_calls_session_stop(self):
        env = dict(os.environ)
        env.update(self.env())
        env["DESKDIVE_PATH"] = str(self.script)
        buffer = io.StringIO()

        with patch.dict(os.environ, env, clear=True), redirect_stdout(buffer):
            code = main(["desk", "--job", str(self.job), "--stop"])

        self.assertEqual(code, 0, buffer.getvalue())
        self.assertIn("stopped", buffer.getvalue().lower())
        self.assertEqual(len(self.tools_called("session_stop")), 1)


class DeskStepLLM:
    """Vision actions for the DeskDive screen loop, report text for the report."""

    def __init__(self, actions, report, file_name: str) -> None:
        self.actions = list(actions)
        self.report = report
        self.file_name = file_name
        self.provider = "fake"
        self.model = "fake-vision"
        self.route = "injected"
        self.calls: list = []
        self.action_calls = 0

    def generate(self, messages, **kwargs) -> str:
        self.calls.append(messages)
        system = ""

        if isinstance(messages, list) and messages and isinstance(messages[0], dict):
            system = str(messages[0].get("content") or "")

        if "ONE next action" in system:
            index = min(self.action_calls, len(self.actions) - 1)
            self.action_calls += 1
            return self.actions[index]

        return self.report


class DeskDiveStepTests(FakeServerCase):
    """A Word drawing step goes from the Python build to the DeskDive loop."""

    def make_job(self):
        from tests.test_office_build import DOCX_NAME, docx_plan, write_office_job

        plan = docx_plan()
        plan["steps"].append(
            {
                "step": 2,
                "action": f"Выполнение задания 1 в {DOCX_NAME}",
                "details": "Применить двухколоночный набор, вставить объект "
                "WordArt и фигуры.",
                "values": [],
                "needs_person": False,
            }
        )
        job = write_office_job(self.job, plan)
        (job / "methodic.txt").write_text(
            "--- Страница 1 ---\nСоздайте файл работы по заданию.\n",
            encoding="utf-8",
        )
        return job, plan, DOCX_NAME

    def run_step(self, job, llm, max_steps: int = 6) -> dict:
        return desk_agent.run_desk_task(
            job,
            "Сделай работу",
            max_steps=max_steps,
            bridge=self.bridge("normal"),
            llm=llm,
        )

    def test_routed_step_runs_in_desdive_loop_then_check_and_report(self):
        from tests.test_office_build import report_reply

        job, plan, name = self.make_job()
        llm = DeskStepLLM(
            [
                '{"action":"click","x":0.5,"y":0.3}',
                '{"action":"type","text":"Задание 1"}',
                '{"action":"done","summary":"Opened the file in Word, added WordArt, saved and closed."}',
            ],
            report_reply(name),
            name,
        )

        result = self.run_step(job, llm, max_steps=8)

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(result["status"], "done")
        by_step = {entry["step"]: entry for entry in result["build"]["steps"]}
        self.assertEqual(by_step[1]["status"], "built")
        self.assertEqual(by_step[2]["status"], "deskdive")
        self.assertEqual(result["deskdive"]["status"], "done")
        self.assertEqual(result["deskdive"]["steps"][0]["step"], 2)
        self.assertIn("WordArt", result["deskdive"]["steps"][0]["why"])
        # Real screen loop: the fake DeskDive server got the actions.
        self.assertEqual(len(self.tools_called("desktop_act")), 2)
        self.assertEqual(len(self.tools_called("session_stop")), 1)
        # The goal tells the loop to open the lab's own output file in Word.
        first_prompt = llm.calls[0][1]["content"][0]["text"]
        self.assertIn(str((job / "output" / name).resolve()), first_prompt)
        self.assertIn("Выполнение задания 1", first_prompt)
        self.assertIn("Открой готовый файл работы в Word", first_prompt)
        self.assertEqual(result["report"]["status"], "done")
        self.assertTrue((job / "output" / "report.docx").is_file())
        log = (job / "run.log").read_text(encoding="utf-8")
        self.assertIn("ROUTE step 2 -> DeskDive", log)
        self.assertIn("DeskDive loop: steps=2 status=done", log)
        stored = json.loads((job / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(stored["deskdive"]["status"], "done")

    def make_exact_job(self):
        from PIL import Image
        from tests.test_office_build import DOCX_NAME, docx_plan, write_office_job

        plan = docx_plan(values=["заголовок 1: Введение"])
        plan["steps"].append(
            {
                "step": 2,
                "action": f"Заголовок WordArt в {DOCX_NAME}",
                "details": "Вставить объект WordArt с текстом заголовка.",
                "values": [],
                "needs_person": False,
                "deskdive": {
                    "picture": "picture_1.png",
                    "target": "WordArt «Графические объекты в MS Word»",
                    "menu": "Insert > WordArt (Alt, N, W)",
                    "keys": ["alt+n", "w", "enter"],
                    "actions": [
                        {"action": "key", "keys": ["alt", "n"]},
                        {"action": "key", "keys": ["w"]},
                        {"action": "type", "text": "Графические объекты в MS Word"},
                        {"action": "wait", "seconds": 0.01},
                        {"action": "key", "keys": ["ctrl", "s"]},
                    ],
                    "verify": {
                        "kind": "wordart",
                        "text": "Графические объекты в MS Word",
                    },
                },
            }
        )
        job = write_office_job(self.job, plan)
        (job / "input").mkdir(exist_ok=True)
        Image.new("RGB", (40, 60), (240, 240, 240)).save(
            job / "input" / "picture_1.png"
        )
        (job / "methodic.txt").write_text(
            "--- Страница 1 ---\nСоздайте файл работы по заданию.\n",
            encoding="utf-8",
        )
        return job, DOCX_NAME

    def test_exact_action_path_runs_in_order_and_verify_proves_wordart(self):
        job, name = self.make_exact_job()
        env = self.env("draw_wordart")
        env["FAKE_DESKDIVE_DRAW"] = str(job / "output" / name)
        bridge = DeskDiveBridge(job=job, path=self.script, env=env)

        result = run_desk_task(
            job,
            "Сделай работу",
            max_steps=20,
            bridge=bridge,
            report=False,
        )

        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(result["status"], "done")
        # The exact actions went to DeskDive in plan order, then done.
        sent = [item["arguments"]["action"] for item in self.tools_called("desktop_act")]
        self.assertEqual(sent[0], {"key": {"chord": ["alt", "n"]}})
        self.assertEqual(sent[1], {"key": {"chord": ["w"]}})
        self.assertEqual(sent[2], {"text": "Графические объекты в MS Word"})
        # The scripted pause is a local sleep, not a DeskDive action.
        self.assertEqual(sent[3], {"key": {"chord": ["ctrl", "s"]}})
        # The verify step read the saved file XML and proved the WordArt.
        verify = result["verify"][0]
        self.assertTrue(verify["ok"], verify["proof"])
        self.assertIn("WordArt FOUND", verify["proof"])
        self.assertEqual(verify["step"], 2)
        stored = json.loads((job / "build.json").read_text(encoding="utf-8"))
        by_step = {entry["step"]: entry for entry in stored["steps"]}
        self.assertTrue(by_step[2]["verify"]["ok"])
        self.assertIn("WordArt FOUND", by_step[2]["verify"]["proof"])
        # Counts per task: exact actions need no model calls; one screenshot
        # per sent action plus one fresh screen read after the scripted wait.
        self.assertEqual(
            by_step[2]["run"],
            {"model_calls": 0, "screenshots": 5, "actions": 4},
        )
        self.assertEqual(
            result["task_counts"],
            [{"step": 2, "model_calls": 0, "screenshots": 5, "actions": 4}],
        )
        self.assertEqual(result["model_calls"], [])
        counts_log = (job / "run.log").read_text(encoding="utf-8")
        self.assertIn(
            "Task counts step 2: model_calls=0 screenshots=5 actions=4",
            counts_log,
        )
        self.assertEqual(
            by_step[2]["deskdive"]["picture_path"],
            "deskdive/step-2/picture_1.png",
        )
        self.assertFalse((job / "output" / "report.docx").exists())
        log = (job / "run.log").read_text(encoding="utf-8")
        self.assertIn("Verify step 2 (wordart): OK", log)
        self.assertIn("WordArt FOUND", log)

    def test_multiline_text_block_is_pasted_with_one_ctrl_v(self):
        from unittest import mock

        job, name = self.make_exact_job()
        plan_path = job / "plan.json"
        plan = json.loads(plan_path.read_text(encoding="utf-8"))
        plan["steps"][1]["deskdive"]["actions"][2] = {
            "action": "type",
            "text": "Строка 1\n\nСтрока 2\nСтрока 3",
        }
        plan_path.write_text(
            json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        env = self.env("draw_wordart")
        env["FAKE_DESKDIVE_DRAW"] = str(job / "output" / name)
        bridge = DeskDiveBridge(job=job, path=self.script, env=env)

        with mock.patch(
            "agent.desk_agent.set_clipboard_text", return_value=True
        ) as clip:
            result = run_desk_task(
                job,
                "Сделай работу",
                max_steps=20,
                bridge=bridge,
                report=False,
            )

        self.assertTrue(result["ok"], result.get("error"))
        clip.assert_called_with("Строка 1\n\nСтрока 2\nСтрока 3")
        sent = [
            item["arguments"]["action"]
            for item in self.tools_called("desktop_act")
        ]
        self.assertEqual(sent[2], {"key": {"chord": ["ctrl", "v"]}})

    def test_exact_action_path_without_the_drawing_fails_verify_cleanly(self):
        job, name = self.make_exact_job()

        result = run_desk_task(
            job,
            "Сделай работу",
            max_steps=20,
            bridge=self.bridge("normal"),
            report=False,
        )

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "verify_failed")
        self.assertIn("WordArt NOT found", result["error"])
        verify = result["verify"][0]
        self.assertFalse(verify["ok"])
        self.assertIn("0 WordArt", verify["proof"])
        stored = json.loads((job / "build.json").read_text(encoding="utf-8"))
        by_step = {entry["step"]: entry for entry in stored["steps"]}
        self.assertFalse(by_step[2]["verify"]["ok"])
        self.assertFalse((job / "output" / "report.docx").exists())
        report = json.loads((job / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["status"], "verify_failed")
        self.assertEqual(report["deskdive"]["status"], "verify_failed")

    def test_ask_in_desdive_loop_fails_cleanly_without_a_report(self):
        from tests.test_office_build import report_reply

        job, plan, name = self.make_job()
        llm = DeskStepLLM(
            ['{"action":"ask","question":"Which shapes should I draw?"}'],
            report_reply(name),
            name,
        )

        result = self.run_step(job, llm)

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "needs_human")
        self.assertEqual(result["question"], "Which shapes should I draw?")
        self.assertEqual(result["deskdive"]["status"], "needs_human")
        self.assertFalse((job / "output" / "report.docx").exists())
        stored = json.loads((job / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(stored["status"], "needs_human")
        self.assertEqual(stored["deskdive"]["status"], "needs_human")
        log = (job / "run.log").read_text(encoding="utf-8")
        self.assertIn("DeskDive loop: steps=2 status=needs_human", log)

    def test_stop_file_stops_the_desdive_loop_before_any_action(self):
        from tests.test_office_build import report_reply

        job, plan, name = self.make_job()
        (job / "STOP").write_text("stop", encoding="utf-8")
        llm = DeskStepLLM(['{"action":"done","summary":"x"}'], report_reply(name), name)

        result = self.run_step(job, llm)

        self.assertFalse(result["ok"])
        self.assertEqual(result["status"], "stopped")
        self.assertIn("Stop flag", result["error"])
        self.assertEqual(self.tools_called("desktop_act"), [])
        self.assertEqual(llm.action_calls, 0)
        self.assertEqual(result["deskdive"]["status"], "stopped")
        self.assertFalse((job / "output" / "report.docx").exists())


if __name__ == "__main__":
    unittest.main()
