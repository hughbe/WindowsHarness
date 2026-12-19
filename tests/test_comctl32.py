"""COMCTL32's image lists saved to and read from a stream (comctl32.py), as Wine's ImageList_Write writes them."""

import struct

from windowsharness import comctl32, gdi32, mapi, ole32
from windowsharness.emu import Emulator

RED, BLUE, GREEN, BLACK = (255, 0, 0), (0, 0, 255), (0, 255, 0), (0, 0, 0)


def test_an_image_list_is_written_with_its_pixels_and_mask_and_read_back():
    """ImageList_AddMasked turns the pixels of the mask colour black and sets their mask bits; ImageList_Write
    writes the header, then the image bitmap (four images a row, sized for the list's capacity) and the mask
    bitmap with those pixels; ImageList_Read gives the same images back."""
    emu = Emulator()
    bitmap = gdi32.CreateBitmap(emu, 4, 2, 1, 24, 0)
    gdi32.obj(emu, bitmap).data["image"] = [[RED, BLUE, GREEN, RED], [(10, 20, 30), RED, (1, 2, 3), (4, 5, 6)]]
    handle = comctl32.ImageList_Create(emu, 2, 2, 0x18 | comctl32.ILC_MASK, 2, 4)
    assert comctl32.ImageList_AddMasked(emu, handle, bitmap, 0x0000FF) == 0  # red, as a COLORREF
    gdi32.DeleteObject(emu, bitmap)
    out = emu.alloc(4)
    assert ole32.CreateStreamOnHGlobal(emu, 0, 1, out) == 0
    stream = mapi.objects(emu)[emu.u32(out)]
    assert comctl32.ImageList_Write(emu, handle, stream.address) == 1

    data = bytes(stream._get())
    bitmap_file = data[28:]
    width, height, _planes, bpp = struct.unpack_from("<iiHH", bitmap_file, 14 + 4)
    assert (width, height, bpp) == (8, 4, 24)

    stream.pos = 0
    copy = comctl32._list(emu, comctl32.ImageList_Read(emu, stream.address))
    first, second = copy["images"]
    assert first["rows"] == [[BLACK, BLUE], [(10, 20, 30), BLACK]]
    assert first["mask_rows"] == [[True, False], [False, True]]
    assert second["rows"] == [[GREEN, BLACK], [(1, 2, 3), (4, 5, 6)]]
    assert second["mask_rows"] == [[False, True], [False, False]]
