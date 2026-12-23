# -*- coding: utf-8 -*-
"""Small real PDFs for the BatchOut tests, written with the vendored pypdf. Not Revit's."""
import os
import sys

LIB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'lib')
VENDOR = os.path.join(LIB, 'vendor')
for _path in (VENDOR, LIB):
    if _path not in sys.path:
        sys.path.insert(0, _path)

FONT = b'%!PS-AdobeFont-1.0: same bytes in every sheet ' + bytes(range(256)) * 24


def content(seed='A1', lines=120, redundant=True):
    """A page: line work with the graphics state repeated before every line, and text."""
    out = ['q', '1 0 0 1 10 10 cm']
    for i in range(lines):
        if redundant or i == 0:
            out += ['0.25 w', '0 0 0 RG', '1 J']
        out += ['{} {} m'.format(i * 3, len(seed)), '{} {} l'.format(i * 3 + 100, 700), 'S']
    out += ['BT', '/F1 12 Tf', '50 50 Td', '({}) Tj'.format(seed), 'ET', 'Q']
    return ('\n'.join(out) + '\n').encode('latin-1', 'replace')


def write(path, pages=('A1',), layers=0, size=(2384, 1684), data=None, link=None, compress=False):
    """One page per entry of `pages`; `layers`: optional content groups per file."""
    from pypdf import PdfWriter
    from pypdf.generic import (ArrayObject, DecodedStreamObject, DictionaryObject, FloatObject,
                               NameObject, NumberObject, TextStringObject)
    N = NameObject
    writer = PdfWriter()
    font_file = DecodedStreamObject()
    font_file.set_data(FONT)
    font = writer._add_object(DictionaryObject({
        N('/Type'): N('/Font'), N('/Subtype'): N('/Type1'), N('/BaseFont'): N('/Helvetica'),
        N('/T3Data'): writer._add_object(font_file)}))
    ocgs = [writer._add_object(DictionaryObject({
        N('/Type'): N('/OCG'), N('/Name'): TextStringObject('Layer')})) for _ in range(layers)]
    for seed in pages:
        page = writer.add_blank_page(*size)
        stream = DecodedStreamObject()
        stream.set_data(content(seed) if data is None else data)
        page[N('/Contents')] = writer._add_object(stream.flate_encode() if compress else stream)
        resources = DictionaryObject({N('/Font'): DictionaryObject({N('/F1'): font})})
        if ocgs:
            resources[N('/Properties')] = DictionaryObject(
                dict((N('/MC{}'.format(i)), o) for i, o in enumerate(ocgs)))
        page[N('/Resources')] = resources
        if link:
            page[N('/Annots')] = ArrayObject([writer._add_object(DictionaryObject({
                N('/Type'): N('/Annot'), N('/Subtype'): N('/Link'),
                N('/Rect'): ArrayObject([NumberObject(v) for v in (0, 0, 50, 50)]),
                N('/A'): DictionaryObject({N('/S'): N('/URI'), N('/URI'): TextStringObject(link)})}))])
    if ocgs:
        writer._root_object[N('/OCProperties')] = DictionaryObject({
            N('/OCGs'): ArrayObject(ocgs),
            N('/D'): DictionaryObject({N('/Order'): ArrayObject(ocgs), N('/ON'): ArrayObject(ocgs)})})
    with open(str(path), 'wb') as f:
        writer.write(f)
    return str(path)
