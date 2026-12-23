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


def serialize_xml(root: etree._Element) -> bytes:
    """Serialize an lxml element with UTF-8 standalone XML declaration."""
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
