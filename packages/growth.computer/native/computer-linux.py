#!/usr/bin/env python3
# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Local X11 desktop access via Xlib, XTEST, and optional AT-SPI."""

import ctypes as c
import json
import math
import os
import re
import signal
import struct
import sys
import time
import zlib


Window = Atom = KeySym = c.c_ulong
Display = c.c_void_p
DESKTOP_ID = "x11-desktop"


class ComputerError(Exception):
    pass


def accessibility():
    try:
        import gi

        gi.require_version("Atspi", "2.0")
        from gi.repository import Atspi

        if Atspi.init() not in (0, 1):
            return None
        Atspi.set_timeout(200, 500)
        return Atspi if Atspi.get_desktop_count() else None
    except (ImportError, RuntimeError, ValueError):
        return None


def accessible_windows(atspi, pid):
    root = atspi.get_desktop(0)
    if root is None:
        return []
    windows = []
    deadline = time.monotonic() + 2
    for index in range(min(root.get_child_count(), 128)):
        if time.monotonic() >= deadline:
            break
        application = root.get_child_at_index(index)
        if application is None or str(application.get_process_id()) != pid:
            continue
        for child in range(min(application.get_child_count(), 64)):
            window = application.get_child_at_index(child)
            if window is not None and window.get_role() in (atspi.Role.FRAME, atspi.Role.DIALOG, atspi.Role.WINDOW):
                windows.append(window)
    return windows


def accessible_node(atspi, element, depth, budget, deadline):
    if budget[0] <= 0 or time.monotonic() >= deadline:
        return None
    budget[0] -= 1
    states = element.get_state_set()
    password = element.get_role() == atspi.Role.PASSWORD_TEXT
    node = {"role": element.get_role_name(), "name": "" if password else (element.get_name() or "")[:512],
            "enabled": states.contains(atspi.StateType.ENABLED), "focused": states.contains(atspi.StateType.FOCUSED),
            "offscreen": not states.contains(atspi.StateType.SHOWING), "password": password}
    if password:
        return node
    text = element.get_text_iface()
    if text is not None and text.get_character_count() > 0:
        node["text"] = text.get_text(0, min(text.get_character_count(), 512))
    if depth < 6:
        children = []
        for index in range(min(element.get_child_count(), 24)):
            if budget[0] <= 0 or time.monotonic() >= deadline:
                break
            child = element.get_child_at_index(index)
            if child is not None:
                snapshot = accessible_node(atspi, child, depth + 1, budget, deadline)
                if snapshot is not None:
                    children.append(snapshot)
        if children:
            node["children"] = children
    return node


class WindowAttributes(c.Structure):
    _fields_ = [
        ("x", c.c_int), ("y", c.c_int), ("width", c.c_int), ("height", c.c_int),
        ("border_width", c.c_int), ("depth", c.c_int), ("visual", c.c_void_p), ("root", Window),
        ("kind", c.c_int), ("bit_gravity", c.c_int), ("win_gravity", c.c_int), ("backing_store", c.c_int),
        ("backing_planes", c.c_ulong), ("backing_pixel", c.c_ulong), ("save_under", c.c_int),
        ("colormap", c.c_ulong), ("map_installed", c.c_int), ("map_state", c.c_int),
        ("all_event_masks", c.c_long), ("your_event_mask", c.c_long), ("do_not_propagate_mask", c.c_long),
        ("override_redirect", c.c_int), ("screen", c.c_void_p),
    ]


class Image(c.Structure):
    _fields_ = [
        ("width", c.c_int), ("height", c.c_int), ("xoffset", c.c_int), ("format", c.c_int),
        ("data", c.c_void_p), ("byte_order", c.c_int), ("bitmap_unit", c.c_int),
        ("bitmap_bit_order", c.c_int), ("bitmap_pad", c.c_int), ("depth", c.c_int),
        ("bytes_per_line", c.c_int), ("bits_per_pixel", c.c_int),
        ("red_mask", c.c_ulong), ("green_mask", c.c_ulong), ("blue_mask", c.c_ulong),
    ]


class ClientMessage(c.Structure):
    _fields_ = [
        ("kind", c.c_int), ("serial", c.c_ulong), ("send_event", c.c_int), ("display", Display),
        ("window", Window), ("message_type", Atom), ("format", c.c_int), ("data", c.c_long * 5),
    ]


class Event(c.Union):
    _fields_ = [("client", ClientMessage), ("storage", c.c_long * 24)]


class KeyboardState(c.Structure):
    _fields_ = [
        ("group", c.c_ubyte), ("locked_group", c.c_ubyte), ("base_group", c.c_ushort),
        ("latched_group", c.c_ushort), ("mods", c.c_ubyte), ("base_mods", c.c_ubyte),
        ("latched_mods", c.c_ubyte), ("locked_mods", c.c_ubyte), ("compat_state", c.c_ubyte),
        ("grab_mods", c.c_ubyte), ("compat_grab_mods", c.c_ubyte), ("lookup_mods", c.c_ubyte),
        ("compat_lookup_mods", c.c_ubyte), ("ptr_buttons", c.c_ushort),
    ]


class XError(c.Structure):
    _fields_ = [
        ("kind", c.c_int), ("display", Display), ("resourceid", c.c_ulong), ("serial", c.c_ulong),
        ("error_code", c.c_ubyte), ("request_code", c.c_ubyte), ("minor_code", c.c_ubyte),
    ]


XErrorHandler = c.CFUNCTYPE(c.c_int, Display, c.POINTER(XError))
Int = c.POINTER(c.c_int)
UInt = c.POINTER(c.c_uint)
ULong = c.POINTER(c.c_ulong)


def bind(library, definitions):
    for name, result, *arguments in definitions:
        function = getattr(library, name)
        function.restype = result
        function.argtypes = arguments


def x_library():
    library = c.CDLL("libX11.so.6")
    bind(library, [
        ("XOpenDisplay", Display, c.c_char_p), ("XCloseDisplay", c.c_int, Display),
        ("XDefaultRootWindow", Window, Display), ("XDefaultScreen", c.c_int, Display),
        ("XQueryExtension", c.c_int, Display, c.c_char_p, Int, Int, Int),
        ("XSetErrorHandler", c.c_void_p, XErrorHandler), ("XSync", c.c_int, Display, c.c_int),
        ("XInternAtom", Atom, Display, c.c_char_p, c.c_int), ("XFree", c.c_int, c.c_void_p),
        ("XGetWindowProperty", c.c_int, Display, Window, Atom, c.c_long, c.c_long, c.c_int,
            Atom, ULong, Int, ULong, ULong, c.POINTER(c.c_void_p)),
        ("XQueryTree", c.c_int, Display, Window, ULong, ULong, c.POINTER(ULong), UInt),
        ("XGetInputFocus", c.c_int, Display, ULong, Int),
        ("XGetWindowAttributes", c.c_int, Display, Window, c.POINTER(WindowAttributes)),
        ("XTranslateCoordinates", c.c_int, Display, Window, Window, c.c_int, c.c_int, Int, Int, ULong),
        ("XGetImage", c.POINTER(Image), Display, Window, c.c_int, c.c_int, c.c_uint, c.c_uint, c.c_ulong, c.c_int),
        ("XDestroyImage", c.c_int, c.POINTER(Image)),
        ("XSendEvent", c.c_int, Display, Window, c.c_int, c.c_long, c.POINTER(Event)),
        ("XRaiseWindow", c.c_int, Display, Window),
        ("XSetInputFocus", c.c_int, Display, Window, c.c_int, c.c_ulong),
        ("XStringToKeysym", KeySym, c.c_char_p), ("XKeysymToKeycode", c.c_ubyte, Display, KeySym),
        ("XDisplayKeycodes", c.c_int, Display, Int, Int),
        ("XGetKeyboardMapping", ULong, Display, c.c_ubyte, c.c_int, Int),
        ("XChangeKeyboardMapping", c.c_int, Display, c.c_int, c.c_int, ULong, c.c_int),
        ("XkbGetState", c.c_int, Display, c.c_uint, c.POINTER(KeyboardState)),
        ("XkbLookupKeySym", c.c_int, Display, c.c_ubyte, c.c_uint, UInt, ULong),
    ])
    return library


def local_display():
    kind = os.environ.get("XDG_SESSION_TYPE", "").lower()
    display = os.environ.get("DISPLAY", "")
    if kind == "wayland" or os.environ.get("WAYLAND_DISPLAY") or os.environ.get("WAYLAND_SOCKET"):
        raise ComputerError("The native Linux backend requires an X11 session. Wayland desktop control uses a separate desktop portal session.")
    if not re.fullmatch(r"(?:unix)?:\d+(?:\.\d+)?", display):
        raise ComputerError("No local X11 desktop display is available to the mokrew runtime.")
    return display.encode("ascii")


def png_chunk(stream, name, data):
    stream.write(struct.pack(">I", len(data)))
    stream.write(name)
    stream.write(data)
    stream.write(struct.pack(">I", zlib.crc32(data, zlib.crc32(name))))


def mask_scale(mask):
    shift = (mask & -mask).bit_length() - 1
    maximum = mask >> shift
    if maximum & (maximum + 1):
        raise ComputerError("This X11 display uses an unsupported color mask.")
    return shift, maximum


def write_png(path, image, width, height):
    masks = image.red_mask, image.green_mask, image.blue_mask
    stride = image.bytes_per_line
    step = image.bits_per_pixel // 8
    if (not all(masks) or step not in (2, 3, 4) or image.xoffset or not image.data
            or image.byte_order not in (0, 1) or stride < image.width * step or stride * image.height > 160_000_000):
        raise ComputerError("This X11 display uses an unsupported screenshot pixel format.")
    channels = [mask_scale(mask) for mask in masks]
    byteorder = "little" if image.byte_order == 0 else "big"
    direct = all(bits == 255 and shift % 8 == 0 and shift // 8 < step for shift, bits in channels)
    offsets = [min(image.width - 1, (2*x + 1)*image.width // (2*width)) * step for x in range(width)]
    rgb = bytearray(width * 3 + 1)
    compressor = zlib.compressobj(3)
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC | os.O_NOFOLLOW, 0o600)
    with os.fdopen(fd, "wb") as stream:
        stream.write(b"\x89PNG\r\n\x1a\n")
        png_chunk(stream, b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        for y in range(height):
            source_y = min(image.height - 1, (2*y + 1)*image.height // (2*height))
            row = c.string_at(image.data + source_y * stride, image.width * step)
            if direct:
                for channel, (shift, _) in enumerate(channels, 1):
                    source = shift // 8 if image.byte_order == 0 else step - 1 - shift // 8
                    rgb[channel::3] = row[source::step] if width == image.width else bytes(row[x + source] for x in offsets)
            else:
                for x, offset in enumerate(offsets):
                    pixel = int.from_bytes(row[offset:offset + step], byteorder)
                    for channel, (shift, bits) in enumerate(channels, 1):
                        rgb[x * 3 + channel] = ((pixel >> shift) & bits) * 255 // bits
            data = compressor.compress(rgb)
            if data:
                png_chunk(stream, b"IDAT", data)
        png_chunk(stream, b"IDAT", compressor.flush())
        png_chunk(stream, b"IEND", b"")


def number(request, key):
    value = request.get(key)
    if type(value) not in (int, float) or abs(value) > 100_000 or not math.isfinite(value):
        raise ComputerError(f"Invalid X11 coordinate or scroll argument {key}.")
    return value


MODIFIERS = {"control": "Control_L", "ctrl": "Control_L", "alt": "Alt_L", "shift": "Shift_L", "meta": "Super_L",
             "super": "Super_L", "win": "Super_L", "option": "Alt_L", "command": "Super_L", "cmd": "Super_L"}
NAMED_KEYS = {
    "enter": "Return", "return": "Return", "escape": "Escape", "esc": "Escape", "tab": "Tab", "space": "space",
    "up": "Up", "down": "Down", "left": "Left", "right": "Right", "backspace": "BackSpace", "delete": "Delete",
    "home": "Home", "end": "End", "pageup": "Prior", "pagedown": "Next", "insert": "Insert",
    "plus": "plus", "minus": "minus", "equal": "equal", "comma": "comma", "period": "period",
    "slash": "slash", "backslash": "backslash", "semicolon": "semicolon", "quote": "apostrophe",
    "backquote": "grave", "bracketleft": "bracketleft", "bracketright": "bracketright",
}
PUNCTUATION = dict(zip("`~!@#$%^&*()-_=+[{]}\\|;:'\",<.>/?", (
    "grave", "asciitilde", "exclam", "at", "numbersign", "dollar", "percent", "asciicircum", "ampersand",
    "asterisk", "parenleft", "parenright", "minus", "underscore", "equal", "plus", "bracketleft", "braceleft",
    "bracketright", "braceright", "backslash", "bar", "semicolon", "colon", "apostrophe", "quotedbl", "comma",
    "less", "period", "greater", "slash", "question",
)))


class Desktop:
    def __init__(self, display):
        try:
            self.x = x_library()
        except OSError as error:
            raise ComputerError("Install the Linux Xlib runtime (libX11.so.6) to use the X11 desktop.") from error
        self.connection = self.x.XOpenDisplay(display)
        if not self.connection:
            raise ComputerError("The mokrew runtime cannot open the local X11 display with its current session credentials.")
        self.error = 0
        self.handler = XErrorHandler(self.handle_error)
        self.x.XSetErrorHandler(self.handler)
        self.root = self.x.XDefaultRootWindow(self.connection)
        self.screen_index = self.x.XDefaultScreen(self.connection)
        try:
            capabilities = [c.c_int() for _ in range(3)]
            if self.x.XQueryExtension(self.connection, b"XWAYLAND", *(c.byref(item) for item in capabilities)):
                raise ComputerError("An Xwayland display cannot observe or operate the whole native Wayland desktop.")
            self.test = self.input_library()
        except Exception:
            self.close()
            raise

    def close(self):
        self.x.XCloseDisplay(self.connection)

    def handle_error(self, _display, event):
        self.error = event.contents.error_code
        return 0

    def sync(self):
        self.x.XSync(self.connection, 0)
        error, self.error = self.error, 0
        if error:
            raise ComputerError(f"The X11 server rejected the desktop request (error {error}).")

    def input_library(self):
        try:
            library = c.CDLL("libXtst.so.6")
        except OSError:
            return None
        bind(library, [
            ("XTestQueryExtension", c.c_int, Display, Int, Int, Int, Int),
            ("XTestFakeMotionEvent", c.c_int, Display, c.c_int, c.c_int, c.c_int, c.c_ulong),
            ("XTestFakeButtonEvent", c.c_int, Display, c.c_uint, c.c_int, c.c_ulong),
            ("XTestFakeKeyEvent", c.c_int, Display, c.c_uint, c.c_int, c.c_ulong),
        ])
        version = [c.c_int() for _ in range(4)]
        if library.XTestQueryExtension(self.connection, *(c.byref(item) for item in version)):
            return library
        return None

    def atom(self, name):
        return self.x.XInternAtom(self.connection, name.encode("ascii"), 1)

    def property(self, window, name):
        key = self.atom(name)
        if not key:
            return None
        value, format_bits, count, remaining, data = Atom(), c.c_int(), c.c_ulong(), c.c_ulong(), c.c_void_p()
        outcome = self.x.XGetWindowProperty(
            self.connection, window, key, 0, 1024, 0, 0, c.byref(value), c.byref(format_bits),
            c.byref(count), c.byref(remaining), c.byref(data),
        )
        try:
            if outcome or not value.value or not data:
                return None
            if format_bits.value == 8:
                return c.string_at(data, count.value)
            if format_bits.value == 32:
                return list(c.cast(data, ULong)[: count.value])
            return None
        finally:
            if data:
                self.x.XFree(data)

    def query_tree(self, window):
        root, parent, count, children = Window(), Window(), c.c_uint(), ULong()
        if not self.x.XQueryTree(self.connection, window, c.byref(root), c.byref(parent), c.byref(children), c.byref(count)):
            return 0, []
        try:
            return parent.value, children[: min(count.value, 4096)] if children else []
        finally:
            if children:
                self.x.XFree(children)

    def attributes(self, window):
        attributes = WindowAttributes()
        if self.x.XGetWindowAttributes(self.connection, window, c.byref(attributes)):
            return attributes
        return None

    def bounds(self):
        attributes = self.attributes(self.root)
        if not attributes or attributes.width <= 0 or attributes.height <= 0:
            raise ComputerError("The X11 desktop dimensions are unavailable.")
        return attributes.width, attributes.height

    def capture(self, width, height):
        image = self.x.XGetImage(self.connection, self.root, 0, 0, width, height, c.c_ulong(-1).value, 2)
        if not image:
            raise ComputerError("Screen capture is unavailable on this X11 display.")
        return image

    def status(self):
        displays = []
        detail = None
        try:
            width, height = self.bounds()
            displays.append({"id": DESKTOP_ID, "primary": True, "x": 0, "y": 0, "width": width, "height": height})
            image = self.capture(1, 1)
            self.x.XDestroyImage(image)
            self.sync()
        except ComputerError as error:
            detail = str(error)
        capture = detail is None
        if not self.test:
            description = "Pointer and keyboard control require libXtst.so.6 and XTEST on the active display."
            detail = f"{detail} {description}" if detail else description
        return {"platform": "linux", "capture": capture, "input": bool(self.test), "windowList": True,
                "accessibility": accessibility() is not None, "displays": displays, **({"detail": detail} if detail else {})}

    def screen(self, request):
        if request.get("display") not in (None, DESKTOP_ID):
            raise ComputerError("The requested display is not the active X11 desktop.")
        path = request.get("path")
        if not isinstance(path, str) or not os.path.isabs(path):
            raise ComputerError("An absolute screenshot output path is required.")
        width, height = self.bounds()
        if width * height > 40_000_000:
            raise ComputerError("The X11 desktop is too large for one screenshot.")
        limits = [request.get("maxWidth", width), request.get("maxHeight", height)]
        if any(type(limit) is not int or not 1 <= limit <= 100_000 for limit in limits):
            raise ComputerError("Invalid screenshot dimensions.")
        scale = min(1, limits[0] / width, limits[1] / height)
        pixel_width, pixel_height = max(1, round(width * scale)), max(1, round(height * scale))
        active = self.active_window()
        image = self.capture(width, height)
        try:
            self.sync()
            if active != self.active_window() or (width, height) != self.bounds():
                raise ComputerError("X11 focus or screen bounds changed during capture. Observe the desktop again.")
            write_png(path, image.contents, pixel_width, pixel_height)
        finally:
            self.x.XDestroyImage(image)
        return {"x": 0, "y": 0, "width": width, "height": height, "pixelWidth": pixel_width, "pixelHeight": pixel_height,
                "activeWindow": str(active) if active else None}

    def active_windows(self):
        output = []
        current, revert = Window(), c.c_int()
        self.x.XGetInputFocus(self.connection, c.byref(current), c.byref(revert))
        focused = current.value
        for _ in range(16):
            if focused <= 1 or focused == self.root:
                break
            output.append(focused)
            focused, _ = self.query_tree(focused)
        active = self.property(self.root, "_NET_ACTIVE_WINDOW")
        if not output and isinstance(active, list):
            output.extend(window for window in active if window > 1)
        return output

    def managed_windows(self):
        windows = self.property(self.root, "_NET_CLIENT_LIST_STACKING")
        if windows is None:
            windows = self.property(self.root, "_NET_CLIENT_LIST")
        if not isinstance(windows, list):
            _, windows = self.query_tree(self.root)
        return windows

    def active_window(self):
        managed = set(self.managed_windows())
        return next((window for window in self.active_windows() if window in managed), None)

    def windows(self):
        windows = self.managed_windows()
        active = self.active_window()
        ignore = {self.atom(kind) for kind in ("_NET_WM_WINDOW_TYPE_DESKTOP", "_NET_WM_WINDOW_TYPE_DOCK",
                                               "_NET_WM_WINDOW_TYPE_NOTIFICATION", "_NET_WM_WINDOW_TYPE_TOOLTIP")}
        output = []
        for window in reversed(windows[-512:]):
            attributes = self.attributes(window)
            if not attributes or attributes.map_state != 2 or attributes.kind != 1 or attributes.override_redirect:
                continue
            kinds = self.property(window, "_NET_WM_WINDOW_TYPE")
            if isinstance(kinds, list) and ignore.intersection(kinds):
                continue
            name = self.property(window, "_NET_WM_NAME") or self.property(window, "WM_NAME")
            kind = self.property(window, "WM_CLASS")
            title = name.decode("utf-8", "replace").rstrip("\0")[:512] if isinstance(name, bytes) else ""
            app = kind.rstrip(b"\0").split(b"\0")[-1].decode("utf-8", "replace")[:128] if isinstance(kind, bytes) else ""
            if not title and not app:
                continue
            x, y, child = c.c_int(), c.c_int(), Window()
            if self.x.XTranslateCoordinates(self.connection, window, self.root, 0, 0, c.byref(x), c.byref(y), c.byref(child)):
                output.append({"id": str(window), "title": title, "app": app, "x": x.value, "y": y.value,
                               "width": attributes.width, "height": attributes.height, "active": window == active,
                               "owner": self.owner(window)})
            if len(output) >= 64:
                break
        # Windows can close during enumeration. Keep only the still-readable observations.
        self.error = 0
        return {"windows": output}

    def inspect(self, request):
        atspi = accessibility()
        if not atspi:
            raise ComputerError("AT-SPI accessibility is unavailable on the local X11 desktop.")
        window_id = request.get("id") or str(self.active_window())
        window = next((item for item in self.windows()["windows"] if item["id"] == window_id), None)
        if not window or not window["owner"]:
            raise ComputerError("The selected X11 window does not identify its application.")
        try:
            candidates = accessible_windows(atspi, window["owner"])
            matches = [candidate for candidate in candidates if candidate.get_name() == window["title"]]
            if len(matches) != 1 and window["active"]:
                matches = [candidate for candidate in matches or candidates
                           if candidate.get_state_set().contains(atspi.StateType.ACTIVE)]
            if len(matches) != 1:
                raise ComputerError("AT-SPI could not identify the selected X11 window.")
            deadline = time.monotonic() + 2
            budget = [120]
            return {"tree": accessible_node(atspi, matches[0], 0, budget, deadline),
                    "truncated": budget[0] <= 0 or time.monotonic() >= deadline}
        except ComputerError:
            raise
        except Exception as error:
            raise ComputerError("The selected X11 window did not respond to AT-SPI.") from error

    def need_input(self):
        if not self.test:
            raise ComputerError("Pointer and keyboard control require libXtst.so.6 and XTEST on the active display.")

    def owner(self, window):
        pid = self.property(window, "_NET_WM_PID")
        return str(pid[0]) if isinstance(pid, list) and pid and pid[0] > 0 else None

    def check_owner(self, window, request):
        if request.get("windowScoped") is True and request.get("expectedOwner") != self.owner(window):
            raise ComputerError("The approved window owner has changed. List the windows again.")

    def check_expected_window(self, request):
        window_id = request.get("expectedWindow")
        if window_id is None:
            return
        if (not isinstance(window_id, str) or not re.fullmatch(r"[1-9][0-9]{0,9}", window_id)
                or int(window_id) != self.active_window()):
            raise ComputerError("The expected X11 window is no longer in focus. Observe the desktop again before sending input.")
        window = int(window_id)
        self.check_owner(window, request)
        if request.get("windowScoped") is True and request.get("action") in ("click", "drag", "scroll"):
            self.check_window_hit(window, self.point(request))
            if request.get("action") == "drag":
                self.check_window_hit(window, self.point(request, "toX", "toY"))

    def check_window_hit(self, window, point):
        x, y, child = c.c_int(), c.c_int(), Window()
        root_x, root_y = point
        attributes = self.attributes(window)
        if (not attributes or not self.x.XTranslateCoordinates(self.connection, self.root, window, root_x, root_y,
                c.byref(x), c.byref(y), c.byref(child)) or not (0 <= x.value < attributes.width and 0 <= y.value < attributes.height)):
            raise ComputerError("The point is outside the approved X11 window.")
        frame = window
        for _ in range(16):
            parent, _ = self.query_tree(frame)
            if parent == self.root:
                if self.x.XTranslateCoordinates(self.connection, self.root, self.root, root_x, root_y,
                        c.byref(x), c.byref(y), c.byref(child)) and child.value == frame:
                    return
                break
            if not parent:
                break
            frame = parent
        raise ComputerError("The approved X11 window is covered at the target point.")

    def focus(self, request):
        window_id = request.get("id")
        if not isinstance(window_id, str) or not re.fullmatch(r"[1-9][0-9]{0,9}", window_id):
            raise ComputerError("Use a window ID returned by the local X11 window list.")
        if not any(window["id"] == window_id for window in self.windows()["windows"]):
            raise ComputerError("The requested X11 window is no longer visible on this display.")
        target = int(window_id)
        self.check_owner(target, request)
        message = self.atom("_NET_ACTIVE_WINDOW")
        manager = self.property(self.root, "_NET_SUPPORTING_WM_CHECK")
        if message and manager:
            event = Event()
            event.client = ClientMessage(33, 0, 1, self.connection, target, message, 32, (c.c_long * 5)(2, 0, 0, 0, 0))
            if not self.x.XSendEvent(self.connection, self.root, 0, (1 << 19) | (1 << 20), c.byref(event)):
                raise ComputerError("The X11 window manager did not accept the focus request.")
        else:
            self.x.XRaiseWindow(self.connection, target)
            self.x.XSetInputFocus(self.connection, target, 2, 0)
        self.sync()
        for _ in range(12):
            if target in self.active_windows():
                return
            time.sleep(0.035)
        raise ComputerError("The X11 window manager did not activate the requested window.")

    def point(self, request, x_key="x", y_key="y"):
        x, y = round(number(request, x_key)), round(number(request, y_key))
        width, height = self.bounds()
        if not (0 <= x < width and 0 <= y < height):
            raise ComputerError("The point is outside the current screenshot bounds.")
        return x, y

    def move(self, point, delay=0):
        if not self.test.XTestFakeMotionEvent(self.connection, self.screen_index, *point, delay):
            raise ComputerError("XTEST rejected pointer motion.")

    def button(self, code, pressed, delay=0):
        if not self.test.XTestFakeButtonEvent(self.connection, code, int(pressed), delay):
            raise ComputerError("XTEST rejected the mouse button event.")

    def tap_button(self, code, delay=0, hold=0):
        try:
            self.button(code, True, delay)
        finally:
            self.button(code, False, hold)

    def click(self, request):
        button = {"left": 1, "middle": 2, "right": 3}.get(request.get("button", "left"))
        count = request.get("count", 1)
        if not button or type(count) is not int or count not in (1, 2):
            raise ComputerError("Invalid mouse button or click count.")
        self.move(self.point(request))
        for index in range(count):
            self.tap_button(button, delay=70 if index else 0, hold=15)

    def drag(self, request):
        source, target = self.point(request), self.point(request, "toX", "toY")
        self.move(source)
        try:
            self.button(1, True)
            for step in range(1, 13):
                point = tuple(round(a + (b - a) * step / 12) for a, b in zip(source, target))
                self.move(point, 15)
        finally:
            self.button(1, False, 15)

    def scroll(self, request):
        delta_x, delta_y = number(request, "deltaX"), number(request, "deltaY")
        self.move(self.point(request))
        for delta, forward, backward in ((delta_y, 5, 4), (delta_x, 7, 6)):
            if not delta:
                continue
            code = forward if delta > 0 else backward
            for _ in range(min(32, max(1, round(abs(delta))))):
                self.tap_button(code)

    def keycode(self, name):
        keysym = self.x.XStringToKeysym(name.encode("ascii"))
        code = self.x.XKeysymToKeycode(self.connection, keysym) if keysym else 0
        if not code:
            raise ComputerError(f"Key {name} is unavailable in the active X11 keyboard map.")
        return code

    def key(self, code, pressed, delay=0):
        if not self.test.XTestFakeKeyEvent(self.connection, code, int(pressed), delay):
            raise ComputerError("XTEST rejected the keyboard event.")

    def chord(self, codes):
        held = []
        try:
            for code in codes:
                held.append(code)
                self.key(code, True)
        finally:
            for code in reversed(held):
                self.key(code, False)

    def press(self, request):
        keys = request.get("keys")
        if not isinstance(keys, list) or not 1 <= len(keys) <= 5 or not all(isinstance(item, str) for item in keys):
            raise ComputerError("A key chord must contain one to five key names.")
        names = []
        for key in keys:
            key = key.lower()
            name = MODIFIERS.get(key) or NAMED_KEYS.get(key) or PUNCTUATION.get(key)
            if not name and re.fullmatch(r"[a-z0-9]", key):
                name = key
            if not name and re.fullmatch(r"f(?:[1-9]|1[0-9]|2[0-4])", key):
                name = key.upper()
            if not name:
                raise ComputerError("This key is unsupported by the Linux backend.")
            names.append(name)
        codes = [self.keycode(name) for name in names]
        self.chord(list(dict.fromkeys(codes)))

    def keyboard_map(self):
        first, last, columns = c.c_int(), c.c_int(), c.c_int()
        self.x.XDisplayKeycodes(self.connection, c.byref(first), c.byref(last))
        data = self.x.XGetKeyboardMapping(self.connection, first.value, last.value - first.value + 1, c.byref(columns))
        if not data or columns.value < 1:
            if data:
                self.x.XFree(data)
            raise ComputerError("The X11 keyboard map could not be inspected.")
        try:
            mapping = {code: tuple(data[(code - first.value) * columns.value + offset] for offset in range(columns.value))
                       for code in range(first.value, last.value + 1)}
        finally:
            self.x.XFree(data)
        return columns.value, mapping

    def type_text(self, request):
        text = request.get("text")
        if not isinstance(text, str) or not 1 <= len(text) <= 4096 or any(ord(char) < 32 and char not in "\n\r\t" for char in text):
            raise ComputerError("Text input must contain 1 to 4096 printable characters, tabs or line breaks.")
        if any(0xD800 <= ord(char) <= 0xDFFF for char in text):
            raise ComputerError("Text input must contain valid Unicode characters.")
        state = KeyboardState()
        if self.x.XkbGetState(self.connection, 0x0100, c.byref(state)) != 0 or state.base_mods or state.latched_mods:
            raise ComputerError("Release the active keyboard modifiers before entering literal text.")
        target_symbols = [0xFF0D if char in "\n\r" else 0xFF09 if char == "\t" else
                          ord(char) if ord(char) <= 0xFF else 0x01000000 | ord(char) for char in text.replace("\r\n", "\n")]
        columns, mapping = self.keyboard_map()
        available = {}
        for code, row in mapping.items():
            if not any(row):
                continue
            for shift in (0, 1):
                modifiers, symbol = c.c_uint(), KeySym()
                lookup = (state.group << 13) | state.locked_mods | shift
                if self.x.XkbLookupKeySym(self.connection, code, lookup, c.byref(modifiers), c.byref(symbol)):
                    available.setdefault(symbol.value, (code, bool(shift)))
        missing = list(dict.fromkeys(symbol for symbol in target_symbols if symbol not in available))
        slots = [code for code, row in mapping.items() if not any(row)]
        if len(missing) > len(slots):
            raise ComputerError("The current X11 keyboard map has no room for all requested Unicode characters. Send shorter pieces of text.")
        shift_code = self.keycode("Shift_L") if any(available.get(sym, (0, False))[1] for sym in target_symbols) else 0
        temporary = []
        try:
            for code, symbol in zip(slots, missing):
                temporary.append(code)
                self.x.XChangeKeyboardMapping(self.connection, code, columns, (KeySym * columns)(*([symbol] * columns)), 1)
                available[symbol] = (code, False)
            if temporary:
                self.sync()
                time.sleep(0.08)  # Allow X11 clients to consume the key-map notification.
                self.check_expected_window(request)
            for symbol in target_symbols:
                code, shifted = available[symbol]
                self.chord([shift_code, code] if shifted else [code])
            self.sync()
            if temporary:
                time.sleep(0.08)
        finally:
            for code in temporary:
                self.x.XChangeKeyboardMapping(self.connection, code, columns, (KeySym * columns)(*mapping[code]), 1)
            if temporary:
                self.sync()


def interrupted(_signum, _frame):
    raise ComputerError("The desktop request was cancelled.")


def operate(request):
    action = request.get("action")
    try:
        desktop = Desktop(local_display())
    except ComputerError as error:
        if action == "status":
            return {"platform": "linux", "capture": False, "input": False, "windowList": False, "accessibility": False,
                    "displays": [], "detail": str(error)}
        raise
    try:
        if action == "status":
            return desktop.status()
        if action == "windows":
            return desktop.windows()
        if action == "screen":
            return desktop.screen(request)
        if action == "inspect":
            return desktop.inspect(request)
        mutation = {"focus": desktop.focus, "click": desktop.click, "drag": desktop.drag, "scroll": desktop.scroll,
                    "press": desktop.press, "type": desktop.type_text}.get(action)
        if mutation is None:
            raise ComputerError("Unknown Linux desktop action.")
        desktop.need_input()
        desktop.check_expected_window(request)
        mutation(request)
        desktop.sync()
        return {"ok": True}
    finally:
        desktop.close()


def main():
    signal.signal(signal.SIGTERM, interrupted)
    try:
        if len(sys.argv) != 2 or len(sys.argv[1]) > 100_000:
            raise ComputerError("Exactly one small JSON desktop request is required.")
        request = json.loads(sys.argv[1])
        if not isinstance(request, dict) or not isinstance(request.get("action"), str):
            raise ComputerError("The desktop request must specify an action.")
        result, status = operate(request), 0
    except (ComputerError, OSError, ValueError, TypeError) as error:
        result, status = {"error": str(error)}, 1
    sys.stdout.buffer.write((json.dumps(result, ensure_ascii=False) + "\n").encode("utf-8"))
    return status


if __name__ == "__main__":
    sys.exit(main())
