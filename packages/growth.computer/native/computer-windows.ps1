# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
param([Parameter(Position = 0)][string] $Request)

$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'

function Write-Reply($Reply) {
    $json = ConvertTo-Json -InputObject $Reply -Depth 24 -Compress
    $data = [System.Text.Encoding]::UTF8.GetBytes($json + "`n")
    $stdout = [Console]::OpenStandardOutput()
    $stdout.Write($data, 0, $data.Length)
    $stdout.Flush()
}

function Read-Integer($Value, [string] $Name, [int] $Minimum, [int] $Maximum, [switch] $AllowFraction, [int] $Scale = 1) {
    if ($Value -isnot [int] -and $Value -isnot [long] -and $Value -isnot [double]) {
        throw "$Name must be a number."
    }
    $number = [double] $Value
    if ([double]::IsNaN($number) -or $number -lt $Minimum -or $number -gt $Maximum -or
        (!$AllowFraction -and $number -ne [math]::Truncate($number))) {
        throw "$Name is out of range."
    }
    return [int] [math]::Round($number * $Scale, [MidpointRounding]::AwayFromZero)
}

function Read-Point($X, $Y) {
    return [System.Drawing.Point]::new((Read-Integer $X 'x' -1000000 1000000 -AllowFraction),
        (Read-Integer $Y 'y' -1000000 1000000 -AllowFraction))
}

function Enable-Uia {
    try {
        Add-Type -AssemblyName UIAutomationTypes, UIAutomationClient, WindowsBase
        return $true
    } catch {
        return $false
    }
}

function Read-UiaNode($Element, $Walker, [int] $Depth, [ref] $Remaining) {
    if ($null -eq $Element -or $Remaining.Value -le 0) { return }
    $Remaining.Value--
    try {
        $info = $Element.Current
        $role = $info.ControlType.ProgrammaticName -replace '^ControlType\.', ''
        $password = $info.IsPassword
        $node = [ordered]@{
            role = $role
            name = if ($password) { '' } else { [Mokrew.Computer.WindowsDesktop]::BoundedText($info.Name) }
            enabled = $info.IsEnabled
            focused = $info.HasKeyboardFocus
            offscreen = $info.IsOffscreen
            password = $password
        }
        $bounds = $info.BoundingRectangle
        if (!$bounds.IsEmpty -and $bounds.Width -gt 0 -and $bounds.Height -gt 0 -and
            ![double]::IsInfinity($bounds.X) -and ![double]::IsInfinity($bounds.Y) -and
            ![double]::IsInfinity($bounds.Width) -and ![double]::IsInfinity($bounds.Height)) {
            $node.bounds = @{ x = $bounds.X; y = $bounds.Y; width = $bounds.Width; height = $bounds.Height }
        }
    } catch {
        return
    }
    if ($Depth -lt 6 -and $Remaining.Value -gt 0) {
        $children = [System.Collections.Generic.List[object]]::new()
        try {
            $child = $Walker.GetFirstChild($Element)
            while ($null -ne $child -and $Remaining.Value -gt 0 -and $children.Count -lt 24) {
                $snapshot = Read-UiaNode $child $Walker ($Depth + 1) $Remaining
                if ($null -ne $snapshot) { $children.Add($snapshot) }
                $child = $Walker.GetNextSibling($child)
            }
        } catch {
            # A provider can remove a child while the window is being read.
        }
        if ($children.Count) { $node.children = $children.ToArray() }
    }
    return $node
}

$native = @'
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace Mokrew.Computer
{
    public static class WindowsDesktop
    {
        private const uint MouseMove = 0x0001;
        private const uint LeftDown = 0x0002;
        private const uint LeftUp = 0x0004;
        private const uint RightDown = 0x0008;
        private const uint RightUp = 0x0010;
        private const uint MiddleDown = 0x0020;
        private const uint MiddleUp = 0x0040;
        private const uint Wheel = 0x0800;
        private const uint HorizontalWheel = 0x1000;
        private const uint NoCoalesce = 0x2000;
        private const uint VirtualDesktop = 0x4000;
        private const uint Absolute = 0x8000;
        private const uint KeyExtended = 0x0001;
        private const uint KeyUp = 0x0002;
        private const uint KeyUnicode = 0x0004;
        private static readonly Dictionary<string, ushort> Keys = new Dictionary<string, ushort>(StringComparer.Ordinal)
        {
            {"control", 0x11}, {"alt", 0x12}, {"shift", 0x10}, {"meta", 0x5B},
            {"enter", 0x0D}, {"escape", 0x1B}, {"tab", 0x09}, {"space", 0x20},
            {"up", 0x26}, {"down", 0x28}, {"left", 0x25}, {"right", 0x27},
            {"backspace", 0x08}, {"delete", 0x2E}, {"insert", 0x2D},
            {"home", 0x24}, {"end", 0x23}, {"pageup", 0x21}, {"pagedown", 0x22},
            {"capslock", 0x14}, {"numlock", 0x90}, {"scrolllock", 0x91}, {"pause", 0x13},
        };

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeRect { public int Left, Top, Right, Bottom; }
        [StructLayout(LayoutKind.Sequential)]
        private struct MouseInput { public int X, Y; public uint Data, Flags, Time; public UIntPtr Extra; }
        [StructLayout(LayoutKind.Sequential)]
        private struct KeyboardInput { public ushort Key, Scan; public uint Flags, Time; public UIntPtr Extra; }
        [StructLayout(LayoutKind.Explicit)]
        private struct InputPayload
        {
            [FieldOffset(0)] public MouseInput Mouse;
            [FieldOffset(0)] public KeyboardInput Keyboard;
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct Input { public uint Type; public InputPayload Payload; }

        public sealed class DesktopWindow
        {
            public string Id { get; set; }
            public string Title { get; set; }
            public string App { get; set; }
            public Rectangle Bounds { get; set; }
            public bool Active { get; set; }
            public bool Minimized { get; set; }
        }

        private delegate bool Enumerate(IntPtr window, IntPtr data);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")] private static extern IntPtr GetProcessWindowStation();
        [DllImport("user32.dll")] private static extern IntPtr GetThreadDesktop(uint thread);
        [DllImport("user32.dll")] private static extern IntPtr OpenInputDesktop(uint flags, bool inherit, uint access);
        [DllImport("user32.dll")] private static extern bool CloseDesktop(IntPtr desktop);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern bool GetUserObjectInformation(IntPtr handle,
            int index, StringBuilder output, uint bytes, out uint needed);
        [DllImport("wtsapi32.dll", CharSet = CharSet.Unicode)] private static extern bool WTSQuerySessionInformation(IntPtr server,
            int session, int infoClass, out IntPtr buffer, out uint bytes);
        [DllImport("wtsapi32.dll")] private static extern void WTSFreeMemory(IntPtr buffer);
        [DllImport("user32.dll")] private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
        [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();
        [DllImport("user32.dll", SetLastError = true)] private static extern bool EnumWindows(Enumerate callback, IntPtr data);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr window);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr window, uint kind);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr window, StringBuilder title, int max);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(Point point);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr window, out NativeRect bounds);
        [DllImport("user32.dll")] private static extern bool ShowWindowAsync(IntPtr window, int flags);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern IntPtr GetKeyboardLayout(uint thread);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern short VkKeyScanEx(char character, IntPtr layout);
        [DllImport("user32.dll", SetLastError = true)] private static extern uint SendInput(uint count, Input[] input, int size);
        [DllImport("dwmapi.dll", EntryPoint = "DwmGetWindowAttribute")] private static extern int GetCloaked(IntPtr window,
            int attribute, out uint value, int bytes);
        [DllImport("dwmapi.dll", EntryPoint = "DwmGetWindowAttribute")] private static extern int GetFrameBounds(IntPtr window,
            int attribute, out NativeRect value, int bytes);

        public static void UsePhysicalCoordinates()
        {
            try
            {
                if (SetThreadDpiAwarenessContext(new IntPtr(-4)) != IntPtr.Zero ||
                    SetThreadDpiAwarenessContext(new IntPtr(-3)) != IntPtr.Zero) return;
            }
            catch (EntryPointNotFoundException) { }
            SetProcessDPIAware();
        }

        private static string ObjectName(IntPtr handle)
        {
            StringBuilder name = new StringBuilder(256);
            uint needed;
            return handle != IntPtr.Zero && GetUserObjectInformation(handle, 2, name, 512, out needed) ? name.ToString() : "";
        }

        public static bool HasInteractiveDesktop()
        {
            int session;
            using (Process current = Process.GetCurrentProcess()) session = current.SessionId;
            if (session == 0 || !Environment.UserInteractive ||
                !String.Equals(ObjectName(GetProcessWindowStation()), "WinSta0", StringComparison.OrdinalIgnoreCase)) return false;
            IntPtr state;
            uint bytes;
            if (!WTSQuerySessionInformation(IntPtr.Zero, session, 8, out state, out bytes)) return false;
            try { if (state == IntPtr.Zero || bytes < 4 || Marshal.ReadInt32(state) != 0) return false; }
            finally { if (state != IntPtr.Zero) WTSFreeMemory(state); }
            IntPtr input = OpenInputDesktop(0, false, 1);
            if (input == IntPtr.Zero) return false;
            try
            {
                return String.Equals(ObjectName(input), "Default", StringComparison.OrdinalIgnoreCase) &&
                    String.Equals(ObjectName(GetThreadDesktop(GetCurrentThreadId())), "Default", StringComparison.OrdinalIgnoreCase);
            }
            finally { CloseDesktop(input); }
        }

        public static string BoundedText(string value)
        {
            if (String.IsNullOrEmpty(value)) return "";
            int length = Math.Min(value.Length, 240);
            if (Char.IsHighSurrogate(value[length - 1])) length--;
            return value.Substring(0, length);
        }

        private static bool VisibleWindow(IntPtr window)
        {
            if (window == IntPtr.Zero || !IsWindowVisible(window)) return false;
            uint cloaked;
            return GetCloaked(window, 14, out cloaked, 4) != 0 || cloaked == 0;
        }

        private static string WindowId(IntPtr window, uint process)
        {
            return process.ToString(CultureInfo.InvariantCulture) + ":" + window.ToInt64().ToString("x", CultureInfo.InvariantCulture);
        }

        public static string ForegroundId()
        {
            IntPtr window = GetForegroundWindow();
            uint process;
            return window == IntPtr.Zero || GetWindowThreadProcessId(window, out process) == 0 || process == 0
                ? null : WindowId(window, process);
        }

        public static List<DesktopWindow> Windows()
        {
            List<DesktopWindow> result = new List<DesktopWindow>();
            IntPtr foreground = GetForegroundWindow();
            bool limitReached = false;
            bool success = EnumWindows(delegate(IntPtr window, IntPtr data)
            {
                if (!VisibleWindow(window)) return true;
                StringBuilder title = new StringBuilder(241);
                if (GetWindowText(window, title, title.Capacity) <= 0) return true;
                NativeRect bounds;
                if (GetFrameBounds(window, 9, out bounds, Marshal.SizeOf(typeof(NativeRect))) != 0 &&
                    !GetWindowRect(window, out bounds)) return true;
                if (bounds.Right <= bounds.Left || bounds.Bottom <= bounds.Top) return true;
                uint process;
                if (GetWindowThreadProcessId(window, out process) == 0 || process == 0) return true;
                string app = "";
                try { using (Process owner = Process.GetProcessById((int)process)) app = owner.ProcessName; }
                catch (ArgumentException) { return true; }
                catch (InvalidOperationException) { return true; }
                catch (Win32Exception) { }
                result.Add(new DesktopWindow
                {
                    Id = WindowId(window, process), Title = BoundedText(title.ToString()), App = app,
                    Bounds = Rectangle.FromLTRB(bounds.Left, bounds.Top, bounds.Right, bounds.Bottom),
                    Active = window == foreground, Minimized = IsIconic(window),
                });
                if (result.Count < 64) return true;
                limitReached = true;
                return false;
            }, IntPtr.Zero);
            if (!success && !limitReached) throw new InvalidOperationException("Windows could not enumerate the local desktop windows.");
            return result;
        }

        public static IntPtr ResolveWindow(string id)
        {
            IntPtr window;
            if (String.IsNullOrEmpty(id)) window = GetForegroundWindow();
            else
            {
                string[] parts = id.Split(':');
                uint expectedProcess, currentProcess;
                long value;
                if (parts.Length != 2 || !UInt32.TryParse(parts[0], NumberStyles.None, CultureInfo.InvariantCulture, out expectedProcess) ||
                    !Int64.TryParse(parts[1], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out value))
                    throw new ArgumentException("Invalid window ID. List the windows again.");
                window = new IntPtr(value);
                if (GetWindowThreadProcessId(window, out currentProcess) == 0 || currentProcess != expectedProcess)
                    throw new InvalidOperationException("The window is no longer available. List the windows again.");
            }
            if (!VisibleWindow(window) || GetAncestor(window, 2) != window)
                throw new InvalidOperationException("The top-level window is not visible on this desktop.");
            return window;
        }

        public static void Focus(string id)
        {
            if (String.IsNullOrEmpty(id)) throw new ArgumentException("Focusing requires a window ID.");
            IntPtr window = ResolveWindow(id);
            if (IsIconic(window))
            {
                ShowWindowAsync(window, 9);
                for (int cycle = 0; cycle < 5 && IsIconic(window); cycle++) Thread.Sleep(30);
            }
            if (window == GetForegroundWindow()) return;
            if (SetForegroundWindow(window))
            {
                for (int cycle = 0; cycle < 5; cycle++)
                {
                    if (window == GetForegroundWindow()) return;
                    Thread.Sleep(30);
                }
            }
            throw new InvalidOperationException("Windows did not give this window foreground focus.");
        }

        public static void RequireForeground(string id)
        {
            if (ResolveWindow(id) != GetForegroundWindow())
                throw new InvalidOperationException("The foreground window changed. Observe the desktop again before sending input.");
        }

        public static void RequireWindowHit(string id, Point point)
        {
            IntPtr hit = WindowFromPoint(point);
            if (hit == IntPtr.Zero || GetAncestor(hit, 2) != ResolveWindow(id))
                throw new InvalidOperationException("The target point is outside the approved window or covered by another window.");
        }

        public static Size Capture(Rectangle bounds, string path, int maxWidth, int maxHeight)
        {
            if (bounds.Width <= 0 || bounds.Height <= 0 || (long)bounds.Width * bounds.Height > 64000000)
                throw new InvalidOperationException("The selected display has invalid capture dimensions.");
            double scale = Math.Min(1.0, Math.Min((double)maxWidth / bounds.Width, (double)maxHeight / bounds.Height));
            Size size = new Size(Math.Max(1, (int)Math.Floor(bounds.Width * scale)), Math.Max(1, (int)Math.Floor(bounds.Height * scale)));
            using (Bitmap screenshot = new Bitmap(bounds.Width, bounds.Height, PixelFormat.Format24bppRgb))
            {
                using (Graphics copy = Graphics.FromImage(screenshot))
                    copy.CopyFromScreen(bounds.X, bounds.Y, 0, 0, bounds.Size, CopyPixelOperation.SourceCopy);
                using (FileStream output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    if (size == bounds.Size) screenshot.Save(output, ImageFormat.Png);
                    else using (Bitmap resized = new Bitmap(size.Width, size.Height, PixelFormat.Format24bppRgb))
                    {
                        using (Graphics paint = Graphics.FromImage(resized))
                        {
                            paint.InterpolationMode = InterpolationMode.HighQualityBicubic;
                            paint.DrawImage(screenshot, new Rectangle(Point.Empty, size));
                        }
                        resized.Save(output, ImageFormat.Png);
                    }
                }
            }
            return size;
        }

        private static void ValidatePoint(Point point)
        {
            foreach (Screen display in Screen.AllScreens) if (display.Bounds.Contains(point)) return;
            throw new ArgumentOutOfRangeException("point", "The coordinates are outside connected desktop displays.");
        }

        private static Input Mouse(uint flags, uint data = 0, int x = 0, int y = 0)
        {
            return new Input { Payload = new InputPayload { Mouse = new MouseInput { X = x, Y = y, Flags = flags, Data = data } } };
        }

        private static Input Move(Point point, Rectangle desktop, uint flags = 0)
        {
            int x = (int)(((long)(point.X - desktop.Left) * 65536 + 32768) / desktop.Width);
            int y = (int)(((long)(point.Y - desktop.Top) * 65536 + 32768) / desktop.Height);
            return Mouse(MouseMove | VirtualDesktop | Absolute | flags, 0, Math.Min(65535, x), Math.Min(65535, y));
        }

        private static void Inject(params Input[] input)
        {
            if (input.Length == 0) return;
            if (!HasInteractiveDesktop()) throw new InvalidOperationException("The Windows input desktop is unavailable or locked.");
            uint sent = SendInput((uint)input.Length, input, Marshal.SizeOf(typeof(Input)));
            if (sent != input.Length)
                throw new InvalidOperationException("Windows rejected desktop input. The target may be elevated or the desktop may have changed.");
        }

        public static void Click(Point point, string button, int count)
        {
            ValidatePoint(point);
            uint down, up;
            switch (button)
            {
                case "left": down = LeftDown; up = LeftUp; break;
                case "right": down = RightDown; up = RightUp; break;
                case "middle": down = MiddleDown; up = MiddleUp; break;
                default: throw new ArgumentException("Unsupported mouse button.");
            }
            Input move = Move(point, SystemInformation.VirtualScreen);
            try
            {
                if (count == 1) Inject(move, Mouse(down), Mouse(up));
                else Inject(move, Mouse(down), Mouse(up), Mouse(down), Mouse(up));
            }
            catch { TryRelease(Mouse(up)); throw; }
        }

        public static void Drag(Point start, Point finish)
        {
            ValidatePoint(start);
            ValidatePoint(finish);
            Rectangle desktop = SystemInformation.VirtualScreen;
            List<Input> path = new List<Input> { Move(start, desktop), Mouse(LeftDown) };
            const int steps = 12;
            for (int index = 1; index <= steps; index++)
            {
                Point point = new Point(start.X + (finish.X - start.X) * index / steps,
                    start.Y + (finish.Y - start.Y) * index / steps);
                path.Add(Move(point, desktop, NoCoalesce));
            }
            path.Add(Mouse(LeftUp));
            // One batch keeps the release queued even if the helper exits immediately after SendInput.
            try { Inject(path.ToArray()); }
            catch { TryRelease(Mouse(LeftUp)); throw; }
        }

        public static void Scroll(Point point, int horizontal, int vertical)
        {
            ValidatePoint(point);
            List<Input> input = new List<Input> { Move(point, SystemInformation.VirtualScreen) };
            if (vertical != 0) input.Add(Mouse(Wheel, unchecked((uint)-vertical)));
            if (horizontal != 0) input.Add(Mouse(HorizontalWheel, unchecked((uint)horizontal)));
            Inject(input.ToArray());
        }

        private static void TryRelease(params Input[] input)
        {
            try { Inject(input); }
            catch (InvalidOperationException) { }
        }

        private static Input Key(ushort code, ushort scan, uint flags)
        {
            return new Input { Type = 1, Payload = new InputPayload { Keyboard = new KeyboardInput { Key = code, Scan = scan, Flags = flags } } };
        }

        private static uint Extended(ushort key)
        {
            return (key >= 0x21 && key <= 0x28) || key == 0x2D || key == 0x2E || key == 0x5B || key == 0x90 ? KeyExtended : 0;
        }

        private static ushort KeyCode(string name, IntPtr layout, out int modifiers)
        {
            modifiers = 0;
            ushort value;
            if (Keys.TryGetValue(name, out value)) return value;
            int function;
            if (name.Length > 1 && name[0] == 'f' && Int32.TryParse(name.Substring(1), NumberStyles.None,
                CultureInfo.InvariantCulture, out function) && function >= 1 && function <= 24) return (ushort)(0x6F + function);
            if (name.Length == 1)
            {
                char character = name[0];
                if ((character >= 'a' && character <= 'z') || (character >= '0' && character <= '9'))
                    return (ushort)Char.ToUpperInvariant(character);
                if (character >= 33 && character <= 126)
                {
                    short mapped = VkKeyScanEx(character, layout);
                    if (mapped != -1 && ((mapped >> 8) & ~7) == 0)
                    {
                        modifiers = mapped >> 8;
                        return (ushort)(mapped & 0xFF);
                    }
                }
            }
            throw new ArgumentException("Unsupported key: " + BoundedText(name));
        }

        public static void Press(string[] names)
        {
            uint owner;
            IntPtr layout = GetKeyboardLayout(GetWindowThreadProcessId(GetForegroundWindow(), out owner));
            List<ushort> codes = new List<ushort>();
            int required = 0;
            int ordinary = 0;
            foreach (string name in names)
            {
                int modifiers;
                ushort code = KeyCode(name, layout, out modifiers);
                if (codes.Contains(code)) throw new ArgumentException("A key chord cannot repeat a key.");
                if (code != 0x10 && code != 0x11 && code != 0x12 && code != 0x5B) ordinary++;
                codes.Add(code);
                required |= modifiers;
            }
            if (ordinary > 1) throw new ArgumentException("A key chord can contain one ordinary key.");
            ushort[] modifierCodes = { 0x10, 0x11, 0x12 };
            for (int index = 0; index < modifierCodes.Length; index++)
                if ((required & (1 << index)) != 0 && !codes.Contains(modifierCodes[index])) codes.Insert(0, modifierCodes[index]);
            // Press modifiers before the ordinary key irrespective of their order in the request.
            List<ushort> ordered = new List<ushort>(codes.FindAll(key => key == 0x10 || key == 0x11 || key == 0x12 || key == 0x5B));
            ordered.AddRange(codes.FindAll(key => !ordered.Contains(key)));
            List<Input> input = ordered.ConvertAll(key => Key(key, 0, Extended(key)));
            ordered.Reverse();
            Input[] releases = ordered.ConvertAll(key => Key(key, 0, Extended(key) | KeyUp)).ToArray();
            input.AddRange(releases);
            try { Inject(input.ToArray()); }
            catch { TryRelease(releases); throw; }
        }

        public static void TypeText(string value)
        {
            List<Input> input = new List<Input>();
            foreach (char unit in value.Replace("\r\n", "\r").Replace('\n', '\r'))
            {
                if (unit == '\r' || unit == '\t')
                {
                    ushort key = unit == '\r' ? (ushort)0x0D : (ushort)0x09;
                    input.Add(Key(key, 0, 0));
                    input.Add(Key(key, 0, KeyUp));
                }
                else
                {
                    if (Char.IsControl(unit)) throw new ArgumentException("The text contains an unsupported control character.");
                    input.Add(Key(0, unit, KeyUnicode));
                    input.Add(Key(0, unit, KeyUnicode | KeyUp));
                }
            }
            Inject(input.ToArray());
        }
    }
}
'@

try {
    if (!$Request -or $Request.Length -gt 30000) { throw 'Expected one base64-encoded request.' }
    $decoder = [System.Text.UTF8Encoding]::new($false, $true)
    $body = ConvertFrom-Json -InputObject ($decoder.GetString([Convert]::FromBase64String($Request)))
    if ($body -isnot [pscustomobject] -or $body.action -isnot [string]) { throw 'Expected a JSON object with an action.' }

    Add-Type -TypeDefinition $native -ReferencedAssemblies System, System.Core, System.Drawing, System.Windows.Forms
    [Mokrew.Computer.WindowsDesktop]::UsePhysicalCoordinates()
    $interactive = [Mokrew.Computer.WindowsDesktop]::HasInteractiveDesktop()
    if ($body.action -ceq 'status') {
        $displays = @()
        if ($interactive) {
            $displays = @([System.Windows.Forms.Screen]::AllScreens | ForEach-Object {
                [ordered]@{ id = $_.DeviceName; primary = $_.Primary; x = $_.Bounds.X; y = $_.Bounds.Y;
                    width = $_.Bounds.Width; height = $_.Bounds.Height }
            })
        }
        $status = [ordered]@{ platform = 'win32'; capture = $displays.Length -gt 0; input = $interactive;
            windowList = $interactive; accessibility = $interactive -and (Enable-Uia); displays = $displays }
        if (!$interactive) { $status.detail = 'An active and unlocked Windows user desktop is required.' }
        Write-Reply $status
        exit 0
    }
    if (!$interactive) { throw 'An active and unlocked Windows user desktop is required.' }
    if ($null -ne $body.expectedWindow -and $body.action -cin @('click', 'drag', 'scroll', 'press', 'type')) {
        if ($body.expectedWindow -isnot [string] -or !$body.expectedWindow) { throw 'Expected a foreground window ID.' }
        [Mokrew.Computer.WindowsDesktop]::RequireForeground($body.expectedWindow)
        if ($body.windowScoped -eq $true -and $body.action -cin @('click', 'drag', 'scroll')) {
            [Mokrew.Computer.WindowsDesktop]::RequireWindowHit($body.expectedWindow, (Read-Point $body.x $body.y))
            if ($body.action -ceq 'drag') {
                [Mokrew.Computer.WindowsDesktop]::RequireWindowHit($body.expectedWindow, (Read-Point $body.toX $body.toY))
            }
        }
    }

    $reply = @{ ok = $true }
    switch -CaseSensitive ($body.action) {
        'windows' {
            $reply = @{ windows = @([Mokrew.Computer.WindowsDesktop]::Windows() | ForEach-Object {
                [ordered]@{ id = $_.Id; title = $_.Title; app = $_.App; x = $_.Bounds.X; y = $_.Bounds.Y;
                    width = $_.Bounds.Width; height = $_.Bounds.Height; active = $_.Active; minimized = $_.Minimized }
            }) }
        }
        'screen' {
            $display = if ($null -eq $body.display) { [System.Windows.Forms.Screen]::PrimaryScreen } else {
                [System.Windows.Forms.Screen]::AllScreens | Where-Object { $_.DeviceName -ceq $body.display } | Select-Object -First 1
            }
            if ($null -eq $display) { throw 'The selected display is not available.' }
            if ($body.path -isnot [string] -or ![System.IO.Path]::IsPathRooted($body.path)) { throw 'Expected a native PNG output path.' }
            $maxWidth = if ($null -eq $body.maxWidth) { 2048 } else { Read-Integer $body.maxWidth 'maxWidth' 1 8192 }
            $maxHeight = if ($null -eq $body.maxHeight) { 2048 } else { Read-Integer $body.maxHeight 'maxHeight' 1 8192 }
            $bounds = $display.Bounds
            $activeWindow = [Mokrew.Computer.WindowsDesktop]::ForegroundId()
            $size = [Mokrew.Computer.WindowsDesktop]::Capture($bounds, $body.path, $maxWidth, $maxHeight)
            if (![Mokrew.Computer.WindowsDesktop]::HasInteractiveDesktop() -or
                $activeWindow -cne [Mokrew.Computer.WindowsDesktop]::ForegroundId()) {
                throw 'The active desktop changed while its screenshot was being captured. Observe it again.'
            }
            $reply = [ordered]@{ x = $bounds.X; y = $bounds.Y; width = $bounds.Width; height = $bounds.Height;
                pixelWidth = $size.Width; pixelHeight = $size.Height; activeWindow = $activeWindow }
        }
        'focus' {
            if ($body.id -isnot [string]) { throw 'Expected a window ID.' }
            [Mokrew.Computer.WindowsDesktop]::Focus($body.id)
        }
        'click' {
            $button = if ($null -eq $body.button) { 'left' } else { [string] $body.button }
            $count = if ($null -eq $body.count) { 1 } else { Read-Integer $body.count 'count' 1 2 }
            [Mokrew.Computer.WindowsDesktop]::Click((Read-Point $body.x $body.y), $button, $count)
        }
        'drag' { [Mokrew.Computer.WindowsDesktop]::Drag((Read-Point $body.x $body.y), (Read-Point $body.toX $body.toY)) }
        'scroll' {
            $horizontal = if ($null -eq $body.deltaX) { 0 } else { Read-Integer $body.deltaX 'deltaX' -100 100 -AllowFraction -Scale 120 }
            $vertical = if ($null -eq $body.deltaY) { 0 } else { Read-Integer $body.deltaY 'deltaY' -100 100 -AllowFraction -Scale 120 }
            [Mokrew.Computer.WindowsDesktop]::Scroll((Read-Point $body.x $body.y), $horizontal, $vertical)
        }
        'press' {
            if ($body.keys -isnot [array] -or $body.keys.Length -lt 1 -or $body.keys.Length -gt 5) { throw 'Expected one key chord.' }
            foreach ($key in $body.keys) {
                if ($key -isnot [string] -or $key.Length -lt 1 -or $key.Length -gt 20) { throw 'Invalid key.' }
            }
            [Mokrew.Computer.WindowsDesktop]::Press([string[]] $body.keys)
        }
        'type' {
            if ($body.text -isnot [string] -or $body.text.Length -gt 4096) { throw 'Expected text with at most 4096 UTF-16 characters.' }
            [Mokrew.Computer.WindowsDesktop]::TypeText($body.text)
        }
        'inspect' {
            if (!(Enable-Uia)) { throw 'Windows UI Automation is unavailable.' }
            if ($null -ne $body.id -and $body.id -isnot [string]) { throw 'Expected a window ID.' }
            $window = [Mokrew.Computer.WindowsDesktop]::ResolveWindow($body.id)
            $root = [System.Windows.Automation.AutomationElement]::FromHandle($window)
            $remaining = 120
            $tree = Read-UiaNode $root ([System.Windows.Automation.TreeWalker]::ControlViewWalker) 0 ([ref] $remaining)
            if ($null -eq $tree) { throw 'UI Automation could not read the selected window.' }
            $reply = @{ tree = $tree }
        }
        default { throw 'Unknown Windows desktop action.' }
    }
    Write-Reply $reply
    exit 0
} catch {
    $errorText = $_.Exception.GetBaseException().Message
    Write-Reply @{ error = $errorText }
    exit 1
}
