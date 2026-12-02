"""Copy submitted pages and retain link geometry in the pages' native PDF coordinates."""

import pymupdf


def append_pages(output, source, first, last, *, final=True, on_link_page=None):
    """Copy the range, reporting one-based source page numbers while restoring links."""
    start = len(output)
    output.insert_pdf(source, from_page=first, to_page=last, final=int(final))
    source_pdf = pymupdf._as_pdf_document(source)
    output_pdf = pymupdf._as_pdf_document(output)
    for offset, index in enumerate(range(first, last + 1)):
        if on_link_page is not None:
            on_link_page(index + 1)
        copied = output[start + offset].get_links()
        if not copied:
            continue
        # insert_pdf rebuilds supported links in source order. GoTo links
        # outside the copied range do not belong to the returned document.
        originals = []
        for link in source[index].get_links():
            kind = link["kind"]
            if kind == pymupdf.LINK_GOTO and first <= link["page"] <= last:
                originals.append(link)
            elif kind in (pymupdf.LINK_URI, pymupdf.LINK_GOTOR, pymupdf.LINK_LAUNCH):
                originals.append(link)
        if len(originals) != len(copied):
            continue  # Keep the library's copy when malformed links cannot be paired.
        for original, new in zip(originals, copied):
            if not original["xref"] or not new["xref"]:
                continue
            old_obj = source_pdf.pdf_load_object(original["xref"])
            new_obj = output_pdf.pdf_load_object(new["xref"])
            for key in ("Rect", "QuadPoints"):
                geometry = old_obj.pdf_dict_gets(key)
                if geometry.pdf_is_array():
                    new_obj.pdf_dict_puts(key, output_pdf.pdf_graft_object(geometry))
            if original["kind"] == pymupdf.LINK_GOTO:
                # insert_pdf converts the target point using the clickable
                # page's geometry, which differs for mixed page sizes/crops.
                dest = old_obj.pdf_dict_gets("Dest")
                if not dest.pdf_is_array():
                    dest = old_obj.pdf_dict_getp("A/D")
                new_dest = new_obj.pdf_dict_getp("A/D")
                if dest.pdf_is_array() and new_dest.pdf_is_array():
                    coords = dest.pdf_copy_array()
                    coords.pdf_array_delete(0)
                    coords = output_pdf.pdf_graft_object(coords)
                    coords.pdf_array_insert(new_dest.pdf_array_get(0), 0)
                    new_obj.pdf_dict_putp("A/D", coords)
