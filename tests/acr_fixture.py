"""A sample ACR distribution file for tests and for trying by hand: python tests/acr_fixture.py OUT.xlsx

Column A names the rows; from B on, a column per item:
  B-D  ACR 2345 merged, quantities 6, 12, 24      -> 6 labels: 1, 2, 4 each
  E    ACR 5000 on its own, quantity 3             -> 3 labels of 1
  F    ACR 6000, Bulk Y, quantity 40               -> 1 label of 40
  G-H  ACR 7000 merged, quantity 5 merged too      -> 5 labels: 1 and 1 each
  I-J  ACR 8000 merged, quantities 6 and 10        -> 6 labels; J doesn't split evenly (2, 2, 2, 2, 1, 1)
"""
import io
import sys

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from PIL import Image, ImageDraw

ROWS = ['Description', 'Size', 'Artwork', 'Job Number', 'Quantity', 'ACR Code', 'Item Number', 'Bulk']
ITEMS = [  # column, description, size, job, qty, acr, item, bulk
    ('B', 'Cold Drinks Magnet', '365x315', 'J483074-01', 6, '2345', '1', ''),
    ('C', 'Hot Food Wobbler', '200 dia', 'J483074-02', 12, None, '2', ''),
    ('D', 'Price Strip', '900x40', 'J483074-03', 24, None, '3', ''),
    ('E', 'Counter Card', 'A4', 'J483074-04', 3, '5000', '4', ''),
    ('F', 'Shelf Talker', '100x80', 'J483074-05', 40, '6000', '5', 'Y'),
    ('G', 'Door Decal Left', '600x900', 'J483074-06', 5, '7000', '6', ''),
    ('H', 'Door Decal Right', '600x900', 'J483074-07', None, None, '7', ''),
    ('I', 'Window Poster', 'A1', 'J483074-08', 6, '8000', '8', ''),
    ('J', 'Ceiling Hanger', '500x500', 'J483074-09', 10, None, '9', ''),
]


def _art(colour):
    img = Image.new('RGB', (120, 90), colour)
    ImageDraw.Draw(img).rectangle((10, 10, 110, 80), outline=(255, 255, 255), width=4)
    buf = io.BytesIO()
    img.save(buf, 'PNG')
    buf.seek(0)
    return buf


def build(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'ACR'
    for r, name in enumerate(ROWS, 1):
        ws.cell(r, 1, name)
    colours = [(214, 69, 65), (232, 126, 4), (41, 128, 185), (39, 174, 96), (142, 68, 173), (22, 160, 133),
               (243, 156, 18), (52, 73, 94), (192, 57, 43)]
    for (col, desc, size, job, qty, acr, item, bulk), colour in zip(ITEMS, colours):
        ws[f'{col}1'], ws[f'{col}2'], ws[f'{col}4'] = desc, size, job
        if qty is not None:
            ws[f'{col}5'] = qty
        if acr:
            ws[f'{col}6'] = acr
        ws[f'{col}7'], ws[f'{col}8'] = int(item), bulk or None
        pic = XLImage(_art(colour))
        pic.width, pic.height = 60, 45
        ws.add_image(pic, f'{col}3')
    ws.row_dimensions[3].height = 40
    ws.merge_cells('B6:D6')
    ws.merge_cells('G6:H6')
    ws.merge_cells('G5:H5')
    ws.merge_cells('I6:J6')
    wb.save(path)


if __name__ == '__main__':
    build(sys.argv[1])
