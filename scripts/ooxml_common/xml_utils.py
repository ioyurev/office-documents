"""Shared hardened XML parsing helpers for OOXML parts."""

from __future__ import annotations

from lxml import etree


def parse_xml_bytes(data: bytes) -> etree._Element:
    """Parse raw XML bytes safely without resolving external entities."""
    parser = etree.XMLParser(
        remove_blank_text=False,
        resolve_entities=False,
        no_network=True,
    )
    return etree.fromstring(data, parser)
