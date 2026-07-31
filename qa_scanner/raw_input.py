import ctypes
from ctypes import wintypes
from time import perf_counter

RIM_TYPEKEYBOARD = 1
WM_INPUT = 0x00FF
WM_INPUT_DEVICE_CHANGE = 0x00FE
GWL_WNDPROC = -4
RIDI_DEVICENAME = 0x20000007
RID_INPUT = 0x10000003
RIDEV_REMOVE = 0x00000001
RIDEV_INPUTSINK = 0x00000100
RIDEV_DEVNOTIFY = 0x00002000
RI_KEY_BREAK = 0x0001
HID_USAGE_PAGE_GENERIC = 0x01
HID_USAGE_GENERIC_KEYBOARD = 0x06

user32 = ctypes.windll.user32


class RAWINPUTDEVICELIST(ctypes.Structure):
    _fields_ = [
        ("hDevice", wintypes.HANDLE),
        ("dwType", wintypes.DWORD),
    ]


class RAWINPUTDEVICE(ctypes.Structure):
    _fields_ = [
        ("usUsagePage", wintypes.USHORT),
        ("usUsage", wintypes.USHORT),
        ("dwFlags", wintypes.DWORD),
        ("hwndTarget", wintypes.HWND),
    ]


class RAWINPUTHEADER(ctypes.Structure):
    _fields_ = [
        ("dwType", wintypes.DWORD),
        ("dwSize", wintypes.DWORD),
        ("hDevice", wintypes.HANDLE),
        ("wParam", wintypes.WPARAM),
    ]


class RAWKEYBOARD(ctypes.Structure):
    _fields_ = [
        ("MakeCode", wintypes.USHORT),
        ("Flags", wintypes.USHORT),
        ("Reserved", wintypes.USHORT),
        ("VKey", wintypes.USHORT),
        ("Message", wintypes.UINT),
        ("ExtraInformation", wintypes.ULONG),
    ]


class RAWINPUTUNION(ctypes.Union):
    _fields_ = [("keyboard", RAWKEYBOARD)]


class RAWINPUT(ctypes.Structure):
    _anonymous_ = ("data",)
    _fields_ = [
        ("header", RAWINPUTHEADER),
        ("data", RAWINPUTUNION),
    ]


if hasattr(user32, "SetWindowLongPtrW"):
    _set_window_long = user32.SetWindowLongPtrW
    _set_window_long.restype = ctypes.c_void_p
    _set_window_long.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
else:
    _set_window_long = user32.SetWindowLongW
    _set_window_long.restype = ctypes.c_void_p
    _set_window_long.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]

user32.CallWindowProcW.restype = ctypes.c_ssize_t
user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.RegisterRawInputDevices.argtypes = [ctypes.POINTER(RAWINPUTDEVICE), wintypes.UINT, wintypes.UINT]
user32.RegisterRawInputDevices.restype = wintypes.BOOL
user32.GetRawInputData.argtypes = [wintypes.HANDLE, wintypes.UINT, ctypes.c_void_p, ctypes.POINTER(wintypes.UINT), wintypes.UINT]
user32.GetRawInputData.restype = wintypes.UINT
user32.GetRawInputDeviceList.argtypes = [ctypes.POINTER(RAWINPUTDEVICELIST), ctypes.POINTER(wintypes.UINT), wintypes.UINT]
user32.GetRawInputDeviceList.restype = wintypes.UINT
user32.GetRawInputDeviceInfoW.argtypes = [wintypes.HANDLE, wintypes.UINT, ctypes.c_void_p, ctypes.POINTER(wintypes.UINT)]
user32.GetRawInputDeviceInfoW.restype = wintypes.UINT

WNDPROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)


def _get_device_name(handle) -> str:
    size = wintypes.UINT(0)
    user32.GetRawInputDeviceInfoW(handle, RIDI_DEVICENAME, None, ctypes.byref(size))
    if not size.value:
        return ""

    buffer = ctypes.create_unicode_buffer(size.value)
    result = user32.GetRawInputDeviceInfoW(handle, RIDI_DEVICENAME, buffer, ctypes.byref(size))
    if result == 0xFFFFFFFF:
        return ""
    return buffer.value


def _format_device_name(raw_name: str) -> str:
    if not raw_name:
        return "Nieznane urządzenie"

    normalized = raw_name.replace("\\\\?\\", "").replace("#", " | ")
    if "RDP_KBD" in normalized:
        return "Klawiatura zdalna RDP"
    if len(normalized) > 90:
        return normalized[-90:]
    return normalized


def list_keyboard_devices() -> list[dict]:
    count = wintypes.UINT(0)
    result = user32.GetRawInputDeviceList(None, ctypes.byref(count), ctypes.sizeof(RAWINPUTDEVICELIST))
    if result == 0xFFFFFFFF:
        return []

    if count.value == 0:
        return []

    device_array = (RAWINPUTDEVICELIST * count.value)()
    result = user32.GetRawInputDeviceList(device_array, ctypes.byref(count), ctypes.sizeof(RAWINPUTDEVICELIST))
    if result == 0xFFFFFFFF:
        return []

    devices = []
    for device in device_array[: count.value]:
        if device.dwType != RIM_TYPEKEYBOARD:
            continue

        raw_name = _get_device_name(device.hDevice)
        handle_value = ctypes.cast(device.hDevice, ctypes.c_void_p).value or 0
        devices.append(
            {
                "handle": int(handle_value),
                "raw_name": raw_name,
                "display_name": f"{_format_device_name(raw_name)}  [0x{handle_value:X}]",
            }
        )

    return devices


class RawInputScanner:
    def __init__(self, hwnd: int, on_scan, on_devices_changed=None, max_gap_seconds: float = 0.08):
        self.hwnd = hwnd
        self.on_scan = on_scan
        self.on_devices_changed = on_devices_changed
        self.max_gap_seconds = max_gap_seconds
        self.selected_device_name = None
        self.enabled = False
        self.devices = []
        self._buffers = {}
        self._old_wndproc = None
        self._wndproc = WNDPROC(self._window_proc)
        self._installed = False
        self._install_wndproc()

    def _install_wndproc(self) -> None:
        if self._installed:
            return

        self._old_wndproc = _set_window_long(self.hwnd, GWL_WNDPROC, self._wndproc)
        self._installed = True

    def close(self) -> None:
        self.stop()
        if self._installed and self._old_wndproc:
            _set_window_long(self.hwnd, GWL_WNDPROC, self._old_wndproc)
            self._installed = False

    def start(self) -> None:
        self.enabled = True
        self._buffers.clear()
        self.refresh_devices()
        self._register_input(True)

    def stop(self) -> None:
        self.enabled = False
        self._buffers.clear()
        self._register_input(False)

    def refresh_devices(self) -> list[dict]:
        self.devices = list_keyboard_devices()
        if self.on_devices_changed is not None:
            self.on_devices_changed(self.devices)
        return self.devices

    def set_selected_device(self, raw_name: str | None) -> None:
        self.selected_device_name = raw_name or None
        self._buffers.clear()

    def _register_input(self, enable: bool) -> None:
        flags = (RIDEV_INPUTSINK | RIDEV_DEVNOTIFY) if enable else RIDEV_REMOVE
        hwnd_target = wintypes.HWND(self.hwnd if enable else 0)
        device = RAWINPUTDEVICE(
            usUsagePage=HID_USAGE_PAGE_GENERIC,
            usUsage=HID_USAGE_GENERIC_KEYBOARD,
            dwFlags=flags,
            hwndTarget=hwnd_target,
        )
        user32.RegisterRawInputDevices(ctypes.byref(device), 1, ctypes.sizeof(RAWINPUTDEVICE))

    def _window_proc(self, hwnd, msg, w_param, l_param):
        if msg == WM_INPUT:
            self._handle_raw_input(l_param)
        elif msg == WM_INPUT_DEVICE_CHANGE:
            self.refresh_devices()

        return user32.CallWindowProcW(self._old_wndproc, hwnd, msg, w_param, l_param)

    def _handle_raw_input(self, l_param) -> None:
        if not self.enabled:
            return

        size = wintypes.UINT(0)
        header_size = ctypes.sizeof(RAWINPUTHEADER)
        if user32.GetRawInputData(wintypes.HANDLE(l_param), RID_INPUT, None, ctypes.byref(size), header_size) == 0xFFFFFFFF:
            return

        buffer = ctypes.create_string_buffer(size.value)
        if user32.GetRawInputData(wintypes.HANDLE(l_param), RID_INPUT, buffer, ctypes.byref(size), header_size) == 0xFFFFFFFF:
            return

        raw_input = ctypes.cast(buffer, ctypes.POINTER(RAWINPUT)).contents
        if raw_input.header.dwType != RIM_TYPEKEYBOARD:
            return

        keyboard_data = raw_input.keyboard
        if keyboard_data.Flags & RI_KEY_BREAK:
            return

        device_name = _get_device_name(raw_input.header.hDevice)
        if self.selected_device_name and device_name != self.selected_device_name:
            return

        handle_id = ctypes.cast(raw_input.header.hDevice, ctypes.c_void_p).value or 0
        buffer_state = self._buffers.setdefault(int(handle_id), {"text": "", "time": 0.0})

        now = perf_counter()
        if now - buffer_state["time"] > self.max_gap_seconds:
            buffer_state["text"] = ""
        buffer_state["time"] = now

        translated = self._translate_vkey(keyboard_data.VKey)
        if translated is None:
            buffer_state["text"] = ""
            return

        if translated == "\n":
            if buffer_state["text"]:
                scanned_text = buffer_state["text"]
                buffer_state["text"] = ""
                self.on_scan(scanned_text, device_name)
            return

        if translated:
            buffer_state["text"] += translated
            if len(buffer_state["text"]) > 32:
                buffer_state["text"] = buffer_state["text"][-32:]

    @staticmethod
    def _translate_vkey(vkey: int) -> str | None:
        if 0x30 <= vkey <= 0x39:
            return chr(vkey)
        if 0x41 <= vkey <= 0x5A:
            return chr(vkey)
        if 0x60 <= vkey <= 0x69:
            return str(vkey - 0x60)
        if vkey == 0x0D:
            return "\n"
        if vkey in {0x10, 0x11, 0x12, 0x09, 0x14}:
            return ""
        return None
