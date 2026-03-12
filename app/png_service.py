from __future__ import annotations

from pathlib import Path
import ctypes
from ctypes import POINTER, Structure, byref, c_void_p, sizeof, string_at
from ctypes.wintypes import BOOL, DWORD, INT, LONG, RECT, UINT
import struct
import sys
import zlib

from app.exceptions import ExportError
from app.models import QuoteDocument
from app.output_utils import build_output_filename, build_unique_output_path
from app.quote_service import format_currency
from app.template_registry import get_template


if sys.platform == "win32":
    gdi32 = ctypes.windll.gdi32
    user32 = ctypes.windll.user32

    gdi32.CreateCompatibleDC.argtypes = [c_void_p]
    gdi32.CreateCompatibleDC.restype = c_void_p
    gdi32.SelectObject.argtypes = [c_void_p, c_void_p]
    gdi32.SelectObject.restype = c_void_p
    gdi32.DeleteObject.argtypes = [c_void_p]
    gdi32.DeleteObject.restype = BOOL
    gdi32.DeleteDC.argtypes = [c_void_p]
    gdi32.DeleteDC.restype = BOOL
    gdi32.CreateSolidBrush.argtypes = [DWORD]
    gdi32.CreateSolidBrush.restype = c_void_p
    gdi32.CreatePen.argtypes = [INT, INT, DWORD]
    gdi32.CreatePen.restype = c_void_p
    gdi32.MoveToEx.argtypes = [c_void_p, INT, INT, c_void_p]
    gdi32.MoveToEx.restype = BOOL
    gdi32.LineTo.argtypes = [c_void_p, INT, INT]
    gdi32.LineTo.restype = BOOL
    gdi32.CreateFontW.argtypes = [INT, INT, INT, INT, INT, DWORD, DWORD, DWORD, DWORD, DWORD, DWORD, DWORD, DWORD, ctypes.c_wchar_p]
    gdi32.CreateFontW.restype = c_void_p
    gdi32.SetTextColor.argtypes = [c_void_p, DWORD]
    gdi32.SetTextColor.restype = DWORD
    gdi32.SetBkMode.argtypes = [c_void_p, INT]
    gdi32.SetBkMode.restype = INT
    user32.GetDC.argtypes = [c_void_p]
    user32.GetDC.restype = c_void_p
    user32.ReleaseDC.argtypes = [c_void_p, c_void_p]
    user32.ReleaseDC.restype = INT
    user32.FillRect.argtypes = [c_void_p, POINTER(RECT), c_void_p]
    user32.FillRect.restype = INT
    user32.DrawTextW.argtypes = [c_void_p, ctypes.c_wchar_p, INT, POINTER(RECT), UINT]
    user32.DrawTextW.restype = INT
else:  # pragma: no cover
    gdi32 = None
    user32 = None


BI_RGB = 0
DIB_RGB_COLORS = 0
TRANSPARENT = 1
PS_SOLID = 0
DT_TOP = 0x00000000
DT_LEFT = 0x00000000
DT_CENTER = 0x00000001
DT_RIGHT = 0x00000002
DT_VCENTER = 0x00000004
DT_WORDBREAK = 0x00000010
DT_SINGLELINE = 0x00000020
DT_CALCRECT = 0x00000400
DT_NOPREFIX = 0x00000800
FW_NORMAL = 400
FW_BOLD = 700
DEFAULT_CHARSET = 1
OUT_DEFAULT_PRECIS = 0
CLIP_DEFAULT_PRECIS = 0
CLEARTYPE_QUALITY = 5
DEFAULT_PITCH = 0


class BITMAPINFOHEADER(Structure):
    _fields_ = [
        ("biSize", DWORD),
        ("biWidth", LONG),
        ("biHeight", LONG),
        ("biPlanes", ctypes.c_ushort),
        ("biBitCount", ctypes.c_ushort),
        ("biCompression", DWORD),
        ("biSizeImage", DWORD),
        ("biXPelsPerMeter", LONG),
        ("biYPelsPerMeter", LONG),
        ("biClrUsed", DWORD),
        ("biClrImportant", DWORD),
    ]


class RGBQUAD(Structure):
    _fields_ = [
        ("rgbBlue", ctypes.c_ubyte),
        ("rgbGreen", ctypes.c_ubyte),
        ("rgbRed", ctypes.c_ubyte),
        ("rgbReserved", ctypes.c_ubyte),
    ]


class BITMAPINFO(Structure):
    _fields_ = [
        ("bmiHeader", BITMAPINFOHEADER),
        ("bmiColors", RGBQUAD * 1),
    ]


if sys.platform == "win32":
    gdi32.CreateDIBSection.argtypes = [c_void_p, POINTER(BITMAPINFO), UINT, POINTER(c_void_p), c_void_p, DWORD]
    gdi32.CreateDIBSection.restype = c_void_p


def _colorref(hex_color: str) -> int:
    value = hex_color.replace("#", "")
    red = int(value[0:2], 16)
    green = int(value[2:4], 16)
    blue = int(value[4:6], 16)
    return red | (green << 8) | (blue << 16)


class _GdiCanvas:
    def __init__(self, width: int, height: int) -> None:
        if sys.platform != "win32":
            raise ExportError("PNG 导出当前仅支持 Windows 桌面环境。")

        self.width = width
        self.height = height

        bitmap_info = BITMAPINFO()
        bitmap_info.bmiHeader.biSize = sizeof(BITMAPINFOHEADER)
        bitmap_info.bmiHeader.biWidth = width
        bitmap_info.bmiHeader.biHeight = -height
        bitmap_info.bmiHeader.biPlanes = 1
        bitmap_info.bmiHeader.biBitCount = 32
        bitmap_info.bmiHeader.biCompression = BI_RGB

        screen_dc = user32.GetDC(None)
        self.dc = gdi32.CreateCompatibleDC(screen_dc)
        self.bits = c_void_p()
        self.bitmap = gdi32.CreateDIBSection(screen_dc, byref(bitmap_info), DIB_RGB_COLORS, byref(self.bits), None, 0)
        self.previous_bitmap = gdi32.SelectObject(self.dc, self.bitmap)
        user32.ReleaseDC(None, screen_dc)

        self.fill_rect(0, 0, width, height, "#FFFFFF")

    def close(self) -> None:
        if getattr(self, "dc", None):
            gdi32.SelectObject(self.dc, self.previous_bitmap)
            gdi32.DeleteObject(self.bitmap)
            gdi32.DeleteDC(self.dc)
            self.dc = None

    def __enter__(self) -> "_GdiCanvas":
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.close()

    def _create_font(self, size: int, bold: bool) -> int:
        return gdi32.CreateFontW(
            -size,
            0,
            0,
            0,
            FW_BOLD if bold else FW_NORMAL,
            0,
            0,
            0,
            DEFAULT_CHARSET,
            OUT_DEFAULT_PRECIS,
            CLIP_DEFAULT_PRECIS,
            CLEARTYPE_QUALITY,
            DEFAULT_PITCH,
            "Microsoft YaHei UI",
        )

    def fill_rect(self, left: int, top: int, right: int, bottom: int, color: str) -> None:
        brush = gdi32.CreateSolidBrush(_colorref(color))
        rect = RECT(left, top, right, bottom)
        user32.FillRect(self.dc, byref(rect), brush)
        gdi32.DeleteObject(brush)

    def stroke_rect(self, left: int, top: int, right: int, bottom: int, color: str, width: int = 1) -> None:
        self.fill_rect(left, top, right, top + width, color)
        self.fill_rect(left, bottom - width, right, bottom, color)
        self.fill_rect(left, top, left + width, bottom, color)
        self.fill_rect(right - width, top, right, bottom, color)

    def draw_line(self, x1: int, y1: int, x2: int, y2: int, color: str, width: int = 1) -> None:
        pen = gdi32.CreatePen(PS_SOLID, width, _colorref(color))
        previous_pen = gdi32.SelectObject(self.dc, pen)
        gdi32.MoveToEx(self.dc, x1, y1, None)
        gdi32.LineTo(self.dc, x2, y2)
        gdi32.SelectObject(self.dc, previous_pen)
        gdi32.DeleteObject(pen)

    def measure_text(self, text: str, width: int, size: int, bold: bool = False, align: str = "left") -> int:
        flags = DT_NOPREFIX | DT_WORDBREAK
        if align == "center":
            flags |= DT_CENTER
        elif align == "right":
            flags |= DT_RIGHT

        font = self._create_font(size, bold)
        previous_font = gdi32.SelectObject(self.dc, font)
        rect = RECT(0, 0, width, 0)
        user32.DrawTextW(self.dc, text or " ", -1, byref(rect), flags | 0x00000400)
        gdi32.SelectObject(self.dc, previous_font)
        gdi32.DeleteObject(font)
        return max(rect.bottom - rect.top, size + 8)

    def draw_text(
        self,
        text: str,
        left: int,
        top: int,
        right: int,
        bottom: int,
        size: int,
        color: str,
        *,
        bold: bool = False,
        align: str = "left",
        single_line: bool = False,
        vertical_center: bool = False,
    ) -> None:
        flags = DT_NOPREFIX
        if single_line:
            flags |= DT_SINGLELINE
            if vertical_center:
                flags |= DT_VCENTER
        else:
            flags |= DT_WORDBREAK

        if align == "center":
            flags |= DT_CENTER
        elif align == "right":
            flags |= DT_RIGHT
        else:
            flags |= DT_LEFT
        if not vertical_center:
            flags |= DT_TOP

        font = self._create_font(size, bold)
        previous_font = gdi32.SelectObject(self.dc, font)
        gdi32.SetTextColor(self.dc, _colorref(color))
        gdi32.SetBkMode(self.dc, TRANSPARENT)
        rect = RECT(left, top, right, bottom)
        user32.DrawTextW(self.dc, text or " ", -1, byref(rect), flags)
        gdi32.SelectObject(self.dc, previous_font)
        gdi32.DeleteObject(font)

    def save_png(self, path: Path) -> None:
        stride = self.width * 4
        bitmap = string_at(self.bits, stride * self.height)
        scanlines = bytearray()
        for row_index in range(self.height):
            start = row_index * stride
            row = bitmap[start : start + stride]
            scanlines.append(0)
            for pixel_index in range(0, stride, 4):
                blue, green, red, _ = row[pixel_index : pixel_index + 4]
                scanlines.extend((red, green, blue, 255))

        compressed = zlib.compress(bytes(scanlines), level=9)
        with path.open("wb") as stream:
            stream.write(b"\x89PNG\r\n\x1a\n")
            stream.write(self._chunk(b"IHDR", struct.pack("!IIBBBBB", self.width, self.height, 8, 6, 0, 0, 0)))
            stream.write(self._chunk(b"IDAT", compressed))
            stream.write(self._chunk(b"IEND", b""))

    @staticmethod
    def _chunk(chunk_type: bytes, data: bytes) -> bytes:
        checksum = zlib.crc32(chunk_type + data) & 0xFFFFFFFF
        return struct.pack("!I", len(data)) + chunk_type + data + struct.pack("!I", checksum)


def _measure_layout(document: QuoteDocument, canvas: _GdiCanvas, page_width: int) -> dict[str, object]:
    margin = 64
    content_width = page_width - margin * 2
    info_height = max(
        canvas.measure_text("CUSTOMER\n" + "\n".join(document.customer), content_width // 2 - 40, 20, bold=True),
        canvas.measure_text("\n".join(f"{field.label}: {field.value}" for field in document.head), content_width // 2 - 40, 18),
    ) + 32

    item_name_width = 540
    quantity_width = 200
    unit_price_width = 250
    amount_width = content_width - item_name_width - quantity_width - unit_price_width

    item_heights: list[int] = []
    for item in document.items:
        name_height = canvas.measure_text(item.item_name, item_name_width - 24, 24, bold=True)
        description_height = canvas.measure_text(item.description, item_name_width - 24, 18)
        quantity_height = canvas.measure_text(f"{item.quantity.normalize()} {item.unit}", quantity_width - 20, 18, align="right")
        price_height = canvas.measure_text(format_currency(item.unit_price), unit_price_width - 20, 18, align="right")
        amount_height = canvas.measure_text(format_currency(item.amount), amount_width - 20, 18, align="right")
        item_heights.append(max(name_height + description_height + 28, quantity_height + 18, price_height + 18, amount_height + 18, 78))

    notes_height = canvas.measure_text("\n".join(document.notes), content_width - 32, 18) + 30
    acceptance_height = 122 if document.accept else 0

    total_height = (
        56
        + 110
        + info_height
        + 28
        + 52
        + sum(item_heights)
        + len(document.totals) * 44
        + 28
        + 36
        + notes_height
        + (28 + 34 + acceptance_height if document.accept else 0)
        + margin
    )

    return {
        "margin": margin,
        "content_width": content_width,
        "info_height": info_height,
        "item_name_width": item_name_width,
        "quantity_width": quantity_width,
        "unit_price_width": unit_price_width,
        "amount_width": amount_width,
        "item_heights": item_heights,
        "notes_height": notes_height,
        "acceptance_height": acceptance_height,
        "page_height": total_height,
    }


def _draw_quote(document: QuoteDocument, output_path: Path) -> None:
    theme = get_template(document.template_name)
    initial_width = 1240

    with _GdiCanvas(16, 16) as measurer:
        layout = _measure_layout(document, measurer, initial_width)

    with _GdiCanvas(initial_width, int(layout["page_height"])) as canvas:
        margin = int(layout["margin"])
        content_width = int(layout["content_width"])
        amount_width = int(layout["amount_width"])
        info_height = int(layout["info_height"])
        quantity_width = int(layout["quantity_width"])
        unit_price_width = int(layout["unit_price_width"])
        item_name_width = int(layout["item_name_width"])
        item_heights = list(layout["item_heights"])
        notes_height = int(layout["notes_height"])
        acceptance_height = int(layout["acceptance_height"])

        y = 48
        logo_size = 108
        canvas.fill_rect(margin, y, margin + logo_size, y + logo_size, theme.title_color)
        canvas.draw_text(
            document.company.logo_text or document.company.name[:3].upper(),
            margin,
            y,
            margin + logo_size,
            y + logo_size,
            30,
            "#FFFFFF",
            bold=True,
            align="center",
            single_line=True,
            vertical_center=True,
        )
        company_text = "\n".join(document.company.lines)
        canvas.draw_text(company_text, margin + 160, y + 4, margin + content_width, y + logo_size, 18, "#1A1A1A", align="right")

        y += logo_size + 28
        canvas.draw_text("QUOTATION", margin, y, margin + content_width, y + 42, 36, theme.title_color, bold=True, single_line=True)

        y += 64
        mid_x = margin + content_width // 2
        canvas.fill_rect(margin, y, mid_x, y + info_height, theme.info_background)
        canvas.fill_rect(mid_x, y, margin + content_width, y + info_height, theme.info_background)
        canvas.stroke_rect(margin, y, margin + content_width, y + info_height, theme.border_color)
        canvas.draw_line(mid_x, y, mid_x, y + info_height, theme.border_color)
        canvas.draw_text(
            "CUSTOMER\n" + "\n".join(document.customer),
            margin + 18,
            y + 14,
            mid_x - 18,
            y + info_height - 14,
            19,
            theme.info_text,
            bold=True,
        )
        canvas.draw_text(
            "\n".join(f"{field.label}: {field.value}" for field in document.head),
            mid_x + 18,
            y + 14,
            margin + content_width - 18,
            y + info_height - 14,
            18,
            theme.info_text,
        )

        y += info_height + 28
        table_left = margin
        column_2 = table_left + item_name_width
        column_3 = column_2 + quantity_width
        column_4 = column_3 + unit_price_width
        table_right = margin + content_width

        header_bottom = y + 52
        canvas.stroke_rect(table_left, y, table_right, header_bottom, theme.border_color)
        canvas.draw_line(column_2, y, column_2, header_bottom, theme.border_color)
        canvas.draw_line(column_3, y, column_3, header_bottom, theme.border_color)
        canvas.draw_line(column_4, y, column_4, header_bottom, theme.border_color)
        canvas.draw_text("Item", table_left + 14, y + 10, column_2 - 14, header_bottom - 10, 20, "#1A1A1A", bold=True)
        canvas.draw_text("Quantity", column_2 + 10, y + 10, column_3 - 10, header_bottom - 10, 18, "#1A1A1A", bold=True, align="right")
        canvas.draw_text("Unit Price", column_3 + 10, y + 10, column_4 - 10, header_bottom - 10, 18, "#1A1A1A", bold=True, align="right")
        canvas.draw_text("Amount", column_4 + 10, y + 10, table_right - 10, header_bottom - 10, 18, "#1A1A1A", bold=True, align="right")

        y = header_bottom
        for item, row_height in zip(document.items, item_heights, strict=True):
            row_bottom = y + row_height
            canvas.stroke_rect(table_left, y, table_right, row_bottom, theme.border_color)
            canvas.draw_line(column_2, y, column_2, row_bottom, theme.border_color)
            canvas.draw_line(column_3, y, column_3, row_bottom, theme.border_color)
            canvas.draw_line(column_4, y, column_4, row_bottom, theme.border_color)
            canvas.draw_text(item.item_name, table_left + 14, y + 10, column_2 - 14, y + 42, 22, "#1A1A1A", bold=True)
            canvas.draw_text(item.description, table_left + 14, y + 42, column_2 - 14, row_bottom - 10, 17, theme.muted_text)
            canvas.draw_text(
                f"{item.quantity.normalize()} {item.unit}",
                column_2 + 10,
                y + 12,
                column_3 - 10,
                row_bottom - 12,
                18,
                "#1A1A1A",
                align="right",
            )
            canvas.draw_text(
                format_currency(item.unit_price),
                column_3 + 10,
                y + 12,
                column_4 - 10,
                row_bottom - 12,
                18,
                "#1A1A1A",
                align="right",
            )
            canvas.draw_text(
                format_currency(item.amount),
                column_4 + 10,
                y + 12,
                table_right - 10,
                row_bottom - 12,
                18,
                "#1A1A1A",
                align="right",
            )
            y = row_bottom

        for total in document.totals:
            row_bottom = y + 44
            canvas.fill_rect(table_left, y, table_right, row_bottom, theme.totals_background)
            canvas.stroke_rect(table_left, y, table_right, row_bottom, theme.border_color)
            canvas.draw_line(column_2, y, column_2, row_bottom, theme.border_color)
            canvas.draw_line(column_3, y, column_3, row_bottom, theme.border_color)
            canvas.draw_line(column_4, y, column_4, row_bottom, theme.border_color)
            canvas.draw_text(total.label, column_3 + 10, y + 8, column_4 - 10, row_bottom - 8, 17, "#1A1A1A", bold=True, align="right")
            canvas.draw_text(
                format_currency(total.amount),
                column_4 + 10,
                y + 8,
                table_right - 10,
                row_bottom - 8,
                17,
                "#1A1A1A",
                bold=True,
                align="right",
            )
            y = row_bottom

        y += 28
        canvas.draw_text("Notes", margin, y, margin + content_width, y + 28, 20, "#1A1A1A", bold=True, single_line=True)
        y += 36
        canvas.fill_rect(margin, y, margin + content_width, y + notes_height, theme.notes_background)
        canvas.stroke_rect(margin, y, margin + content_width, y + notes_height, theme.border_color)
        canvas.draw_text("\n".join(document.notes), margin + 16, y + 14, margin + content_width - 16, y + notes_height - 14, 18, "#1A1A1A")
        y += notes_height

        if document.accept:
            y += 28
            canvas.draw_text("Customer Acceptance", margin, y, margin + content_width, y + 28, 20, "#1A1A1A", bold=True, single_line=True)
            y += 34
            third = content_width // 3
            box_right = margin + content_width
            canvas.stroke_rect(margin, y, box_right, y + acceptance_height, theme.border_color)
            canvas.draw_line(margin + third, y, margin + third, y + acceptance_height, theme.border_color)
            canvas.draw_line(margin + third * 2, y, margin + third * 2, y + acceptance_height, theme.border_color)
            labels = ("Signature", "Name", "Date")
            for index, label in enumerate(labels):
                left = margin + third * index
                right = box_right if index == 2 else margin + third * (index + 1)
                canvas.draw_text(label, left + 12, y + 10, right - 12, y + 28, 17, "#1A1A1A", bold=True, single_line=True)
            canvas.draw_line(margin, y + 36, box_right, y + 36, theme.border_color)

        canvas.save_png(output_path)


def export_quote_to_png(document: QuoteDocument, output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = build_unique_output_path(
        output_dir,
        build_output_filename(document.customer_name, document.template_name, "png"),
    )
    _draw_quote(document, output_path)
    return output_path
