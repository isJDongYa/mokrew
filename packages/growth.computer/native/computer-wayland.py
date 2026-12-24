# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Use the session's XDG portals for explicitly shared Wayland displays."""

import json
import math
import os
import signal
import struct
import subprocess
import sys
import uuid

NAME = "org.freedesktop.portal.Desktop"
PATH = "/org/freedesktop/portal/desktop"
SCREEN = NAME.rsplit(".", 1)[0] + ".ScreenCast"
REMOTE = NAME.rsplit(".", 1)[0] + ".RemoteDesktop"
SESSION = "org.freedesktop.portal.Session"
REQUEST = "org.freedesktop.portal.Request"
DEVICES = 3  # Portal keyboard and pointer bits.
BUTTONS = {"left": 272, "right": 273, "middle": 274}
KEYS = {
    "enter": 0xff0d, "escape": 0xff1b, "tab": 0xff09, "backspace": 0xff08,
    "delete": 0xffff, "home": 0xff50, "end": 0xff57, "pageup": 0xff55,
    "pagedown": 0xff56, "left": 0xff51, "up": 0xff52, "right": 0xff53,
    "down": 0xff54, "space": 0x20, "shift": 0xffe1, "control": 0xffe3,
    "alt": 0xffe9, "meta": 0xffeb,
}
KEYS.update({f"f{index}": 0xffbd + index for index in range(1, 13)})


class DesktopError(Exception):
    pass


class Portal:
    def __init__(self):
        from gi.repository import Gio, GLib

        self.gio = Gio
        self.glib = GLib
        self.bus = Gio.bus_get_sync(Gio.BusType.SESSION, None)
        self.session = None
        self.stream = None
        self.size = None
        self.target = None
        self.devices = 0
        self.stream_support = self.has_capture()
        self.input_support = (self.property(REMOTE, "AvailableDeviceTypes") & DEVICES) == DEVICES
        self.bus.signal_subscribe(NAME, SESSION, "Closed", None, None,
                                  Gio.DBusSignalFlags.NONE, self.closed)

    def variant(self, signature, values):
        return self.glib.Variant(signature, values)

    def call(self, interface, method, signature, args, path=PATH):
        return self.bus.call_sync(NAME, path, interface, method, self.variant(signature, args),
                                  None, self.gio.DBusCallFlags.NONE, 4000, None)

    def property(self, interface, property_name):
        try:
            return self.call("org.freedesktop.DBus.Properties", "Get", "(ss)",
                             (interface, property_name)).unpack()[0]
        except self.glib.Error:
            return 0

    def has_capture(self):
        if not self.property(SCREEN, "AvailableSourceTypes") & 1:
            return False
        try:
            for plugin in ("pipewiresrc", "pngenc"):
                result = subprocess.run(["/usr/bin/gst-inspect-1.0", plugin],
                                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=3)
                if result.returncode:
                    return False
        except (OSError, subprocess.TimeoutExpired):
            return False
        return True

    def request(self, interface, method, signature, prefix, options):
        loop = self.glib.MainLoop()
        response = []
        token = "mokrew_" + uuid.uuid4().hex
        sender = self.bus.get_unique_name().removeprefix(":").replace(".", "_")
        handle = PATH + "/request/" + sender + "/" + token
        options = {**options, "handle_token": self.variant("s", token)}

        def received(_bus, _sender, path, _interface, _name, parameters):
            if path == handle:
                response.append(parameters.unpack())
                loop.quit()

        def expired():
            loop.quit()
            return self.glib.SOURCE_CONTINUE

        subscription = self.bus.signal_subscribe(NAME, REQUEST, "Response", None, None,
                                                 self.gio.DBusSignalFlags.NONE, received)
        timer = self.glib.timeout_add_seconds(75, expired)
        try:
            handle, = self.call(interface, method, "(" + signature + "a{sv})", (*prefix, options)).unpack()
            if not response:
                loop.run()
            if not response:
                self.call(REQUEST, "Close", "()", (), handle)
                raise DesktopError("Wayland desktop permission request timed out.")
            code, values = response[0]
            if code != 0:
                raise DesktopError("Wayland desktop permission was denied or cancelled.")
            return values
        finally:
            self.glib.source_remove(timer)
            self.bus.signal_unsubscribe(subscription)

    def reset(self):
        self.session = self.stream = self.target = self.size = None
        self.devices = 0

    def closed(self, _bus, _sender, path, _interface, _name, _params):
        if path == self.session:
            self.reset()

    def stop(self):
        if self.session:
            try:
                self.call(SESSION, "Close", "()", (), self.session)
            except self.glib.Error:
                pass
            finally:
                self.reset()

    def start(self, input_enabled):
        if not self.stream_support:
            raise DesktopError("Wayland capture requires a ScreenCast portal, PipeWire and GStreamer.")
        if input_enabled and not self.input_support:
            raise DesktopError("The Wayland compositor does not expose keyboard and pointer control.")
        self.stop()
        interface = REMOTE if input_enabled else SCREEN
        created = self.request(interface, "CreateSession", "", (),
                               {"session_handle_token": self.variant("s", "mokrew_" + uuid.uuid4().hex)})
        self.session = created["session_handle"]
        try:
            if input_enabled:
                self.request(REMOTE, "SelectDevices", "o", (self.session,), {"types": self.variant("u", DEVICES)})
            options = {"types": self.variant("u", 1), "multiple": self.variant("b", False)}
            if self.property(SCREEN, "AvailableCursorModes") & 2:
                options["cursor_mode"] = self.variant("u", 2)
            self.request(SCREEN, "SelectSources", "o", (self.session,), options)
            shared = self.request(interface, "Start", "os", (self.session, ""), {})
            streams = shared.get("streams", [])
            if len(streams) != 1:
                raise DesktopError("The portal did not share a single display.")
            self.stream, properties = streams[0]
            size = properties.get("logical_size") or properties.get("size")
            self.size = tuple(size) if size and len(size) == 2 and min(size) > 0 else None
            self.devices = shared.get("devices", 0) if input_enabled else 0
            self.target = "wayland-" + uuid.uuid4().hex
            if input_enabled and ((self.devices & DEVICES) != DEVICES or not self.size):
                raise DesktopError("The portal did not grant keyboard, pointer and display coordinates together.")
        except Exception:
            self.stop()
            raise

    def status(self):
        displays = []
        if self.target and self.size:
            displays.append({"id": self.target, "primary": True, "x": 0, "y": 0,
                             "width": self.size[0], "height": self.size[1]})
        detail = None
        if not self.stream_support:
            detail = "Wayland capture requires a ScreenCast portal, PipeWire and GStreamer."
        elif not self.target:
            detail = "Share a display using Mokrew's desktop permission controls."
        return {"platform": "linux", "backend": "wayland", "capture": bool(self.target),
                "input": bool(self.target and self.size and (self.devices & DEVICES) == DEVICES),
                "windowList": False, "accessibility": False, "permissionSettings": self.stream_support,
                "canRequestInput": self.stream_support and self.input_support,
                "sharing": bool(self.target), "displays": displays, **({"detail": detail} if detail else {})}

    def screen(self, params):
        if not self.target or params.get("display") not in (None, self.target):
            raise DesktopError("Share a Wayland display again before capturing it.")
        if params.get("windowId"):
            raise DesktopError("Share a display through the portal to capture it.")
        output = params.get("path")
        if not isinstance(output, str) or not os.path.isabs(output):
            raise DesktopError("An absolute screenshot output path is required.")
        max_width, max_height = (params.get(key, 1920) for key in ("maxWidth", "maxHeight"))
        if any(type(limit) is not int or not 1 <= limit <= 1920 for limit in (max_width, max_height)):
            raise DesktopError("Invalid screenshot dimensions.")
        result, descriptors = self.bus.call_with_unix_fd_list_sync(
            NAME, PATH, SCREEN, "OpenPipeWireRemote", self.variant("(oa{sv})", (self.session, {})),
            self.glib.VariantType.new("(h)"), self.gio.DBusCallFlags.NONE, 4000, None, None,
        )
        fd = descriptors.get(result.unpack()[0])
        try:
            command = ["/usr/bin/gst-launch-1.0", "-q", "pipewiresrc", f"fd={fd}", f"path={self.stream}",
                       "num-buffers=1", "!", "videoconvert", "!", "videoscale", "!",
                       f"video/x-raw,width=(int)[1,{max_width}],height=(int)[1,{max_height}]",
                       "!", "pngenc", "!", "fdsink", "fd=1"]
            with open(output, "xb") as png:
                subprocess.run(command, pass_fds=(fd,), stdout=png, stderr=subprocess.DEVNULL, timeout=12, check=True)
        except (subprocess.TimeoutExpired, subprocess.CalledProcessError) as error:
            self.stop()
            raise DesktopError("The shared Wayland display stopped providing frames.") from error
        finally:
            os.close(fd)
        with open(output, "rb") as png:
            header = png.read(24)
        if len(header) != 24 or header[:8] != b"\x89PNG\r\n\x1a\n":
            raise DesktopError("The shared Wayland display did not return a valid PNG.")
        pixel_width, pixel_height = struct.unpack(">II", header[16:24])
        width, height = self.size or (pixel_width, pixel_height)
        return {"x": 0, "y": 0, "width": width, "height": height, "pixelWidth": pixel_width,
                "pixelHeight": pixel_height, "display": self.target,
                "controlTarget": self.target if (self.devices & DEVICES) == DEVICES and self.size else None}

    def notify(self, method, signature, *arguments):
        self.call(REMOTE, method, "(oa{sv}" + signature + ")", (self.session, {}, *arguments))

    def pointer(self, x, y):
        if any(type(value) not in (float, int) or not math.isfinite(value) or not 0 <= value < dimension
               for value, dimension in zip((x, y), self.size)):
            raise DesktopError("The input point is outside the shared Wayland display.")
        self.notify("NotifyPointerMotionAbsolute", "udd", self.stream, float(x), float(y))

    def chord(self, symbols):
        pressed = []
        try:
            for symbol in symbols:
                self.notify("NotifyKeyboardKeysym", "iu", symbol, 1)
                pressed.append(symbol)
        finally:
            for symbol in reversed(pressed):
                self.notify("NotifyKeyboardKeysym", "iu", symbol, 0)

    def act(self, action, params):
        if not self.status()["input"] or params.get("expectedControl") != self.target:
            raise DesktopError("The approved Wayland capture or input session changed.")
        if action == "press":
            self.chord([KEYS[key] if key in KEYS else ord(key) for key in params["keys"]])
        elif action == "type":
            for char in params["text"]:
                if char in "\n\r\t":
                    self.chord([KEYS["tab"] if char == "\t" else KEYS["enter"]])
                else:
                    symbol = ord(char)
                    self.chord([symbol if symbol <= 0xff else 0x1000000 | symbol])
        else:
            self.pointer(params["x"], params["y"])
            if action == "scroll":
                for axis, key in enumerate(("deltaY", "deltaX")):
                    if params[key]:
                        self.notify("NotifyPointerAxisDiscrete", "ui", axis, params[key])
            elif action == "click":
                for _ in range(params["count"]):
                    button = BUTTONS[params["button"]]
                    self.notify("NotifyPointerButton", "iu", button, 1)
                    self.notify("NotifyPointerButton", "iu", button, 0)
            elif action == "drag":
                self.notify("NotifyPointerButton", "iu", BUTTONS["left"], 1)
                try:
                    self.pointer(params["toX"], params["toY"])
                finally:
                    self.notify("NotifyPointerButton", "iu", BUTTONS["left"], 0)
            else:
                raise DesktopError("Unknown shared Wayland input action.")
        return {"ok": True}

    def execute(self, params):
        context = self.glib.MainContext.default()
        while context.pending():
            context.iteration(False)
        action = params["action"]
        if action == "status":
            return self.status()
        if action == "request":
            permission = params["permission"]
            if permission == "stop":
                self.stop()
            elif permission in ("capture", "input"):
                self.start(permission == "input")
            else:
                raise DesktopError("Unknown Wayland permission request.")
            return self.status()
        if action == "screen":
            return self.screen(params)
        return self.act(action, params)


def terminate(_signum, _frame):
    raise SystemExit(0)


def main():
    signal.signal(signal.SIGTERM, terminate)
    portal = None
    try:
        for line in sys.stdin.buffer:
            try:
                if len(line) > 100_000:
                    raise DesktopError("The Wayland desktop request is too large.")
                params = json.loads(line)
                if not portal:
                    portal = Portal()
                reply = portal.execute(params)
            except ImportError:
                reply = {"error": "Wayland desktop tools require system Python GObject bindings."}
            except Exception as error:
                reply = {"error": str(error)[:1000]}
            print(json.dumps(reply), flush=True)
    finally:
        if portal:
            portal.stop()


if __name__ == "__main__":
    main()
