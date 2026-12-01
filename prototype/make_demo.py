"""Rebuild the small Reader/iPad test packet from excerpts of the repository samples."""

from pathlib import Path
from tempfile import TemporaryDirectory

import pymupdf

from prototype.packet import create_packet


def main(destination: Path | None = None) -> None:
    root = Path(__file__).resolve().parents[1]
    if destination is None:
        destination = root / "Prototype demo" / "Compact page code sample.pdf"
    destination.parent.mkdir(exist_ok=True)
    if destination.exists():
        raise FileExistsError(f"Keep any marked copies before rebuilding {destination.name}.")
    sources = sorted((root / "Sample data").glob("*/*.pdf"))[:2]
    if len(sources) != 2:
        raise ValueError("The demo needs two of the repository's sample submissions.")
    with TemporaryDirectory() as work:
        submissions = []
        for source in sources:
            path = Path(work) / source.name
            with pymupdf.open(source) as original, pymupdf.open() as excerpt:
                excerpt.insert_pdf(original, from_page=0, to_page=min(1, len(original) - 1))
                excerpt.save(path)
            submissions.append((source.parent.name, [path]))
        create_packet(submissions, [("Q1", 10), ("Q2", 5)], destination)
    print(destination)


if __name__ == "__main__":
    main()
