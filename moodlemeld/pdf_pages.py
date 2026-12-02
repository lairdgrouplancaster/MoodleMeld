"""Copy submitted pages and retain link geometry in the pages' native PDF coordinates."""

import pymupdf


def _restore_comment_threads(source_page, target_page, graft_map):
    """Restore page-local reply and popup relationships omitted by insert_pdf."""
    items = source_page.pdf_dict_gets("Annots")
    annotations = [items.pdf_array_get(i) for i in range(items.pdf_array_len())]
    replies = {a.pdf_to_num(): a for a in annotations if not a.pdf_dict_gets("IRT").pdf_is_null()}
    if not replies:
        return

    parents = {xref: reply.pdf_dict_gets("IRT").pdf_to_num() for xref, reply in replies.items()}
    root_ids = set(parents.values()) - replies.keys()
    targets = {}
    dest_items = target_page.pdf_dict_gets("Annots")
    copied_ids = {dest_items.pdf_array_get(i).pdf_to_num() for i in range(dest_items.pdf_array_len())}
    for annot in annotations:
        xref = annot.pdf_to_num()
        if xref in root_ids and annot.pdf_dict_gets("Subtype").pdf_to_name() not in ("Link", "Widget", "Popup"):
            # Use the copier's mapping: annotation names are optional and need not be unique.
            copied = graft_map.pdf_graft_mapped_object(annot)
            if copied.pdf_to_num() in copied_ids:
                targets[xref] = copied
    if not root_ids or root_ids != targets.keys():
        raise ValueError("A comment reply has no matching parent annotation on its page.")

    # Copy only the comment dictionaries and their resources. Importing /P,
    # /IRT or /Popup across documents could pull in unrelated packet pages.
    dest_pdf = target_page.pdf_get_bound_document()

    def copy_comment(annot):
        data = annot.pdf_copy_dict()
        for key in ("P", "IRT", "Popup", "Parent"):
            data.pdf_dict_dels(key)
        copied = dest_pdf.pdf_add_object(graft_map.pdf_graft_mapped_object(data))
        copied.pdf_dict_puts("P", target_page)
        dest_items.pdf_array_push(copied)
        return copied

    # Allocate every reply before wiring the thread: children can precede
    # parents in the page array and a conversation may have several branches.
    for xref, reply in replies.items():
        targets[xref] = copy_comment(reply)
    for xref, parent in parents.items():
        targets[xref].pdf_dict_puts("IRT", targets[parent])
    for annot in annotations:
        if annot.pdf_dict_gets("Subtype").pdf_to_name() == "Popup":
            parent = annot.pdf_dict_gets("Parent").pdf_to_num()
            if parent in targets:
                popup = copy_comment(annot)
                popup.pdf_dict_puts("Parent", targets[parent])
                targets[parent].pdf_dict_puts("Popup", popup)


def append_pages(output, source, first, last, *, final=True, links=True, widgets=True, on_link_page=None):
    """Copy pages with their comment threads and original link geometry."""
    start = len(output)
    source_pdf = pymupdf._as_pdf_document(source)
    output_pdf = pymupdf._as_pdf_document(output)
    # Keep the native source-to-destination object map until replies have
    # been reconnected, even for the last range copied from this source.
    try:
        output.insert_pdf(source, from_page=first, to_page=last, final=False, links=links, widgets=widgets)
        graft_map = output.Graftmaps[source._graft_id].this
        for offset, index in enumerate(range(first, last + 1)):
            if on_link_page is not None:
                on_link_page(index + 1)
            _restore_comment_threads(source_pdf.pdf_lookup_page_obj(index),
                                     output_pdf.pdf_lookup_page_obj(start + offset), graft_map)
            if links:
                _restore_links(source[index], output[start + offset], first, last)
    finally:
        if final:
            output.Graftmaps.pop(source._graft_id, None)


def _restore_links(source_page, output_page, first, last):
    copied = output_page.get_links()
    if not copied:
        return
    # insert_pdf rebuilds supported links in source order. GoTo links
    # outside the copied range do not belong to the returned document.
    originals = []
    for link in source_page.get_links():
        kind = link["kind"]
        if kind == pymupdf.LINK_GOTO and first <= link["page"] <= last:
            originals.append(link)
        elif kind in (pymupdf.LINK_URI, pymupdf.LINK_GOTOR, pymupdf.LINK_LAUNCH):
            originals.append(link)
    if len(originals) != len(copied):
        return  # Keep the library's copy when malformed links cannot be paired.
    source_pdf = pymupdf._as_pdf_document(source_page.parent)
    output_pdf = pymupdf._as_pdf_document(output_page.parent)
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
