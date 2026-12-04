#!/usr/bin/env python3
"""Regenerate the README screenshots in docs/screenshots/.

Builds a throwaway copy of the add-in, opens it in its own PowerPoint window and crops each ribbon group
from a screen capture. Needs an unlocked interactive Windows desktop, desktop PowerPoint, and the setup
described in CONTRIBUTING.md. Close PowerPoint first and leave the mouse alone while it runs.
"""
import contextlib
import ctypes
import gc
import sys
import time
import winreg
from pathlib import Path

import build

# Per-monitor DPI awareness, so UI Automation rectangles and screen grabs use the same pixels.
ctypes.windll.shcore.SetProcessDpiAwareness(2)

import uiautomation as auto  # noqa: E402  (must follow the DPI call)
import win32api  # noqa: E402
import win32con  # noqa: E402
import win32gui  # noqa: E402
from PIL import Image, ImageDraw, ImageFilter, ImageGrab  # noqa: E402

OUTPUT_DIR = build.ROOT / "docs" / "screenshots"

# Older than any release, so the Update group shows whatever the GitHub feed reports.
CAPTURE_VERSION = "0.0.0"
# AddIns.Add rejects file names with extra dots.
ADDIN_NAME = "All-in-one-capture"
TAB_NAME = "All-in-one"
FRAME_CLASS = "PPTFrameClass"
# Where the add-in (VBA SaveSetting) keeps its last check and "Remind me later" snooze.
UPDATE_SETTINGS_KEY = r"Software\VB and VBA Program Settings\All-in-one\Update"
INSTALLED_ADDIN_QUIET_SECONDS = 8
UPDATE_WAIT_SECONDS = 30
SETTLE_SECONDS = 1.5
BORDER_COLOR = "#d0d0d0"
CORNER_RADIUS = 8
FRAME_PADDING = 4
SHADOW_MARGIN = 10

PP_WINDOW_MAXIMIZED = 3
PP_VIEW_NORMAL = 9
PP_LAYOUT_BLANK = 12
MSO_SHAPE_ROUNDED_RECTANGLE = 5

# Ribbon label -> file name; the same labels are in src/ui/customUI.xml.
GROUPS = {
    "Update": "update",
    "Slides": "slides",
    "Shape": "shape",
    "Edit": "edit",
    "Text": "text",
    "Paragraph": "paragraph",
    "Size": "size",
    "Transform": "transform",
    "Arrange": "arrange",
    "Alignment": "alignment",
    "Formatting": "formatting",
    "Merge": "merge",
    "Table": "table",
    "Language": "language",
}
# Every other group is captured with all three shapes selected.
PAIR_GROUPS = {"Transform"}  # Switch Position needs exactly two shapes
TABLE_GROUPS = {"Table"}

SHAPE_NAMES = ("Shape A", "Shape B", "Shape C")
TABLE_NAME = "Table"


def build_addin(temp_dir: Path) -> Path:
    module_files = sorted(build.MODULES_DIR.glob("*.bas")) + sorted(build.CLASSES_DIR.glob("*.cls"))
    pptm_file = temp_dir / "capture.pptm"
    ppam_file = temp_dir / f"{ADDIN_NAME}.ppam"
    build.build_macro_presentation(module_files, CAPTURE_VERSION, build.DEFAULT_UPDATE_URL, pptm_file, temp_dir)
    build.inject_ribbon(pptm_file, ppam_file, CAPTURE_VERSION)
    build.verify_package(ppam_file)
    return ppam_file


def make_fixture(ppt):
    pres = ppt.Presentations.Add(-1)
    sections = pres.SectionProperties

    slide = pres.Slides.Add(1, PP_LAYOUT_BLANK)
    fills = (0xE2B07A, 0x7AC8A6, 0x7A9CE2)  # BGR
    for index, (name, fill) in enumerate(zip(SHAPE_NAMES, fills)):
        shape = slide.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECTANGLE, 60 + index * 280, 80, 240, 120)
        shape.Name = name
        shape.Fill.ForeColor.RGB = fill
        shape.TextFrame.TextRange.Text = name
    table = slide.Shapes.AddTable(2, 2, 60, 280, 520, 120)
    table.Name = TABLE_NAME
    sections.AddBeforeSlide(1, "Slides")

    pres.Slides.Add(2, PP_LAYOUT_BLANK)
    sections.AddBeforeSlide(2, "Archive")
    return pres


def bring_to_front():
    hwnd = win32gui.FindWindow(FRAME_CLASS, None)
    try:
        win32gui.SetForegroundWindow(hwnd)
    except win32gui.error:
        # Windows refuses focus changes from a background process until a key press has happened.
        win32api.keybd_event(win32con.VK_MENU, 0, 0, 0)
        win32api.keybd_event(win32con.VK_MENU, 0, win32con.KEYEVENTF_KEYUP, 0)
        win32gui.SetForegroundWindow(hwnd)


def select_shapes(ppt, pres, names):
    window = pres.Windows(1)
    window.Activate()
    bring_to_front()
    window.Panes(2).Activate()  # shapes can only be selected while the slide pane is active
    window.View.GotoSlide(1)
    pres.Slides(1).Shapes.Range(names).Select()


def disable_other_addins(ppt):
    """Turns off every other add-in for this session so only the capture build's tab and groups show; returns them."""
    unloaded, disconnected = [], []
    quiet_since = time.monotonic()
    while time.monotonic() - quiet_since < INSTALLED_ADDIN_QUIET_SECONDS:
        # PowerPoint keeps loading add-ins for a while after it starts, so one can appear after the others were turned off.
        for addin in ppt.AddIns:
            if addin.Loaded:
                addin.Loaded = False
                unloaded.append(addin)
                quiet_since = time.monotonic()
        for addin in ppt.COMAddIns:
            if addin.Connect and addin.ProgId not in disconnected:
                try:
                    addin.Connect = False
                except Exception:
                    build.status(f"Could not turn off '{addin.Description}' (probably managed by your administrator).")
                disconnected.append(addin.ProgId)
                quiet_since = time.monotonic()
        time.sleep(0.5)
    return unloaded, disconnected


@contextlib.contextmanager
def powerpoint_session():
    """Yields (ppt, pres): a dedicated PowerPoint with the add-in loaded and a fixture deck open."""
    with build.anonymous_temp_dir() as temp_dir:
        ppam_file = build_addin(temp_dir)
        ppt = build.launch_powerpoint(temp_dir)
        pres = addin = None
        unloaded, disconnected = [], []
        try:
            unloaded, disconnected = disable_other_addins(ppt)
            addin = ppt.AddIns.Add(str(ppam_file))
            addin.Loaded = True
            ppt.WindowState = PP_WINDOW_MAXIMIZED
            pres = make_fixture(ppt)
            for other in [p for p in ppt.Presentations if p.Name != pres.Name]:
                other.Close()  # the blank deck PowerPoint opens at startup
            pres.Windows(1).ViewType = PP_VIEW_NORMAL
            yield ppt, pres
        finally:
            with contextlib.suppress(Exception):
                pres.Saved = True
                pres.Close()
            with contextlib.suppress(Exception):
                addin.Loaded = False
            # Connect and Loaded can be saved as the user's preference, so put back exactly what was on before.
            for a in unloaded:
                with contextlib.suppress(Exception):
                    a.Loaded = True
            for prog_id in disconnected:
                with contextlib.suppress(Exception):
                    ppt.COMAddIns(prog_id).Connect = True
            with contextlib.suppress(Exception):
                ppt.Quit()
            del pres, addin, unloaded, disconnected, ppt
            gc.collect()


@contextlib.contextmanager
def update_settings_set_aside():
    """Hides a saved snooze and cached release from the capture, so the Update group shows; restores them afterwards."""
    saved = []
    with contextlib.suppress(FileNotFoundError):
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UPDATE_SETTINGS_KEY, 0, winreg.KEY_READ) as key:
            for index in range(winreg.QueryInfoKey(key)[1]):
                saved.append(winreg.EnumValue(key, index))
    clear_update_settings()
    try:
        yield
    finally:
        clear_update_settings()
        if saved:
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, UPDATE_SETTINGS_KEY) as key:
                for name, value, kind in saved:
                    winreg.SetValueEx(key, name, 0, kind, value)


def clear_update_settings():
    with contextlib.suppress(FileNotFoundError):
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UPDATE_SETTINGS_KEY, 0, winreg.KEY_SET_VALUE | winreg.KEY_READ) as key:
            for index in reversed(range(winreg.QueryInfoKey(key)[1])):
                winreg.DeleteValue(key, winreg.EnumValue(key, index)[0])


def select_table(ppt, pres):
    window = pres.Windows(1)
    window.Activate()
    window.Panes(2).Activate()
    pres.Slides(1).Shapes(TABLE_NAME).Select()


def ribbon_groups(win):
    """The All-in-one tab's groups; the QAT has its own 'Slides' control, so the search starts below the tab."""
    if win.TabItemControl(Name=TAB_NAME, foundIndex=2).Exists(0, 0):
        build.fail("The ribbon has two All-in-one tabs; an installed copy is still loaded.")
    strip = win.PaneControl(Name="Lower Ribbon").GroupControl(Name=TAB_NAME, searchDepth=1)
    if not strip.Exists(0, 0):
        win.TabItemControl(Name=TAB_NAME).GetSelectionItemPattern().Select()
        strip = win.PaneControl(Name="Lower Ribbon").GroupControl(Name=TAB_NAME, searchDepth=1)
        if not strip.Exists(5, 0.5):
            build.fail("The All-in-one tab did not open.")
    return strip


def park_mouse(win):
    rect = win.BoundingRectangle
    win32api.SetCursorPos((rect.xcenter(), rect.bottom - 100))  # away from the ribbon, so nothing shows a hover highlight


def grab(rect, what: str):
    image = ImageGrab.grab(bbox=(rect.left, rect.top, rect.right, rect.bottom), all_screens=True)
    low, high = image.convert("L").getextrema()
    if image.width < 20 or image.height < 20 or low == high:
        build.fail(f"Capture of {what} is empty ({image.size}).")
    return image


def trim_separator(image):
    """Cuts off the ribbon's group separator line at the right edge, if there is one."""
    gray = image.convert("L")
    background = max(gray.getcolors(256))[1]
    pixels = gray.load()
    for x in range(image.width - 1, image.width - 6, -1):
        if sum(abs(pixels[x, y] - background) > 8 for y in range(image.height)) > image.height // 2:
            return image.crop((0, 0, x, image.height))
    return image


def wait_for_update_group(ppt, pres, win):
    deadline = time.monotonic() + UPDATE_WAIT_SECONDS
    nudge = 0
    while time.monotonic() < deadline:
        if ribbon_groups(win).GroupControl(Name="Update", searchDepth=1).Exists(0, 0):
            return
        # The update check finishes in a selection-change handler, so keep changing the selection.
        select_shapes(ppt, pres, SHAPE_NAMES[: 1 + nudge % 2])
        nudge += 1
        time.sleep(1)
    build.fail("The Update group never appeared; check the internet connection.")


def top_left_button(group):
    """Custom buttons with showLabel="false" have no UI Automation name, so they can only be found by position."""
    buttons = [c for c, _ in auto.WalkControl(group, maxDepth=6) if c.ControlTypeName == "ButtonControl"]
    if not buttons:
        build.fail(f"The '{group.Name}' group has no buttons.")
    return min(buttons, key=lambda b: (b.BoundingRectangle.left, b.BoundingRectangle.top))


def capture_ribbon(ppt, pres, win) -> dict:
    images = {}
    wait_for_update_group(ppt, pres, win)

    # Copy Formatting only enables for one shape, and the Apply buttons then need the copied state.
    select_shapes(ppt, pres, SHAPE_NAMES[:1])
    time.sleep(SETTLE_SECONDS)
    top_left_button(ribbon_groups(win).GroupControl(Name="Formatting", searchDepth=1)).GetInvokePattern().Invoke()

    states = (
        (lambda: select_shapes(ppt, pres, SHAPE_NAMES), lambda label: label not in PAIR_GROUPS | TABLE_GROUPS),
        (lambda: select_shapes(ppt, pres, SHAPE_NAMES[:2]), lambda label: label in PAIR_GROUPS),
        (lambda: select_table(ppt, pres), lambda label: label in TABLE_GROUPS),
    )
    for select, wanted in states:
        select()
        park_mouse(win)
        time.sleep(SETTLE_SECONDS)
        strip = ribbon_groups(win)
        for label, name in GROUPS.items():
            if not wanted(label):
                continue
            group = strip.GroupControl(Name=label, searchDepth=1)
            if not group.Exists(0, 0):
                build.fail(f"The ribbon has no '{label}' group.")
            images[name] = trim_separator(grab(group.BoundingRectangle, label))
        if "slides" in images and "ribbon" not in images:
            chunks = [c.BoundingRectangle for c in strip.GetChildren()]
            bounds = strip.BoundingRectangle
            images["ribbon"] = trim_separator(grab(auto.Rect(min(c.left for c in chunks), bounds.top, max(c.right for c in chunks), bounds.bottom), "ribbon"))
    return images


def press(*keys):
    for key in keys:
        win32api.keybd_event(key, 0, 0, 0)
    for key in reversed(keys):
        win32api.keybd_event(key, 0, win32con.KEYEVENTF_KEYUP, 0)


def thumbnail_centers(pres):
    """Screen centres of the slide thumbnails, top to bottom.

    The thumbnail pane is invisible to UI Automation, so thumbnails are found as wide bands that differ from its background.
    """
    client = win32gui.GetWindowRect(win32gui.FindWindowEx(win32gui.FindWindow(FRAME_CLASS, None), 0, "MDIClient", None))
    width = (client[2] - client[0]) * pres.Windows(1).SplitHorizontal // 100
    pane = ImageGrab.grab(bbox=(client[0], client[1], client[0] + width, client[3]), all_screens=True).convert("L")
    background = max(pane.getcolors(256))[1]
    pixels = pane.load()
    rows = []
    for y in range(pane.height):
        content = [x for x in range(pane.width) if abs(pixels[x, y] - background) > 8]
        rows.append((min(content) + max(content)) // 2 if len(content) > pane.width // 3 else None)
    centers, start = [], None
    for y, x in enumerate(rows + [None]):
        if x is not None and start is None:
            start = y
        elif x is None and start is not None:
            if y - start > 20:
                centers.append((client[0] + rows[(start + y) // 2], client[1] + (start + y) // 2))
            start = None
    return centers


def visible_windows() -> set:
    handles = set()
    win32gui.EnumWindows(lambda h, _: handles.add(h) if win32gui.IsWindowVisible(h) else None, None)
    return handles


def open_menu_item(item: str, before: set):
    """Waits for a pop-up containing the item; returns the item and the pop-up.

    Office's thumbnail menu is missing from the UI Automation desktop children, so new windows are found with EnumWindows.
    """
    names = []
    deadline = time.monotonic() + 5
    while time.monotonic() < deadline:
        names = []
        for handle in visible_windows() - before:
            popup = auto.ControlFromHandle(handle)
            for control, _ in auto.WalkControl(popup, includeTop=True, maxDepth=10):
                if control.Name == item:
                    return control, popup
                if control.Name:
                    names.append(control.Name)
        time.sleep(0.5)
    build.fail(f"The slide thumbnail menu has no '{item}' item; found: {', '.join(names) or 'no new window'}")


def capture_thumbnail_menu(pres, slide_index: int, item: str):
    """Right-clicks a slide thumbnail and crops the menu around one item."""
    window = pres.Windows(1)
    window.Activate()
    bring_to_front()
    window.Panes(1).Activate()
    time.sleep(SETTLE_SECONDS)
    centers = thumbnail_centers(pres)
    if len(centers) < pres.Slides.Count:
        build.fail(f"Found {len(centers)} slide thumbnails, expected {pres.Slides.Count}.")
    before = visible_windows()
    auto.RightClick(*centers[slide_index - 1])
    try:
        control, popup = open_menu_item(item, before)
        time.sleep(SETTLE_SECONDS)
        bounds = popup.BoundingRectangle
        rows = sorted(
            {c.BoundingRectangle.top: c.BoundingRectangle for c, _ in auto.WalkControl(popup, maxDepth=10) if c.ControlTypeName == "MenuItemControl"}.values(),
            key=lambda r: r.top,
        )
        index = next(i for i, r in enumerate(rows) if r.top == control.BoundingRectangle.top)
        # A few neighbouring items, cut on item edges so no row is clipped.
        crop = auto.Rect(bounds.left, max(bounds.top, rows[max(0, index - 3)].top - 4), bounds.right, min(bounds.bottom, rows[min(len(rows) - 1, index + 1)].bottom + 4))
        return grab(crop, f"the {item} menu item")
    finally:
        press(win32con.VK_ESCAPE)


def side_by_side(left, right, gap=16):
    image = Image.new("RGB", (left.width + gap + right.width, max(left.height, right.height)), "white")
    image.paste(left, (0, 0))
    image.paste(right, (left.width + gap, 0))
    return image


def rounded_mask(size, radius, inset=0):
    scale = 4  # drawn large and scaled down for anti-aliased corners
    width, height = size
    mask = Image.new("L", (width * scale, height * scale), 0)
    ImageDraw.Draw(mask).rounded_rectangle(
        (inset * scale, inset * scale, (width - inset) * scale - 1, (height - inset) * scale - 1), (radius - inset) * scale, fill=255
    )
    return mask.resize(size, Image.LANCZOS)


def framed(image):
    """Puts the image on a white rounded card with a thin border and a soft drop shadow."""
    size = (image.width + 2 * (FRAME_PADDING + 1), image.height + 2 * (FRAME_PADDING + 1))
    card = Image.new("RGBA", size, BORDER_COLOR)
    body = Image.new("RGBA", size, "white")
    body.paste(image, (FRAME_PADDING + 1, FRAME_PADDING + 1))
    card.paste(body, (0, 0), rounded_mask(size, CORNER_RADIUS, inset=1))
    card.putalpha(rounded_mask(size, CORNER_RADIUS))

    canvas_size = (size[0] + 2 * SHADOW_MARGIN, size[1] + 2 * SHADOW_MARGIN)
    shadow = Image.new("RGBA", canvas_size, (0, 0, 0, 0))
    shadow.paste((0, 0, 0, 90), (SHADOW_MARGIN + 1, SHADOW_MARGIN + 3), card.getchannel("A"))
    canvas = shadow.filter(ImageFilter.GaussianBlur(6))
    canvas.alpha_composite(card, (SHADOW_MARGIN, SHADOW_MARGIN))
    return canvas


def main() -> int:
    with update_settings_set_aside(), powerpoint_session() as (ppt, pres):
        time.sleep(3)
        win = auto.WindowControl(searchDepth=1, ClassName=FRAME_CLASS)
        images = capture_ribbon(ppt, pres, win)
        park_mouse(win)
        images["context-menu"] = side_by_side(capture_thumbnail_menu(pres, 1, "Archive"), capture_thumbnail_menu(pres, 2, "Restore"))

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    for name, image in images.items():
        framed(image).save(OUTPUT_DIR / f"{name}.png")
    print(f"Wrote {len(images)} screenshots to {OUTPUT_DIR}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
