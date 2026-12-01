"""Namespace-preserving Office package access for equation replacement."""
from __future__ import annotations

import posixpath
import uuid
import zipfile
from copy import copy
from urllib.parse import unquote
from xml.dom import Node, minidom

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
PPT = "http://schemas.openxmlformats.org/presentationml/2006/main"
V = "http://schemas.microsoft.com/office/visio/2012/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
VML = "urn:schemas-microsoft-com:vml"
OLE = "urn:schemas-microsoft-com:office:office"
XML = "http://www.w3.org/XML/1998/namespace"
XMLNS = "http://www.w3.org/2000/xmlns/"

PREFIX = {W: "w", M: "m", A: "a", A14: "a14", PPT: "p", R: "r",
          MC: "mc", VML: "v", OLE: "o", XML: "xml"}


def elements(node, ns="*", name="*"):
    return [child for child in node.childNodes if child.nodeType == Node.ELEMENT_NODE
            and (ns == "*" or child.namespaceURI == ns) and (name == "*" or child.localName == name)]


def first(node, ns, name):
    return next(iter(elements(node, ns, name)), None)


def text(node):
    return "".join(n.data for n in node.childNodes if n.nodeType in (Node.TEXT_NODE, Node.CDATA_SECTION_NODE))


def element(document, ns, name, attrs=None, value=None):
    prefix = PREFIX.get(ns)
    result = document.createElementNS(ns, f"{prefix}:{name}" if prefix else name)
    for attribute, item in (attrs or {}).items():
        if isinstance(attribute, tuple):
            uri, local = attribute
            result.setAttributeNS(uri, f"{PREFIX[uri]}:{local}", str(item))
        else:
            result.setAttribute(attribute, str(item))
    if value is not None:
        result.appendChild(document.createTextNode(value))
    return result


def ensure_prefix(document, namespace, prefix=None):
    prefix = prefix or PREFIX[namespace]
    root = document.documentElement
    current = root.getAttributeNS(XMLNS, prefix)
    if current and current != namespace:
        raise ValueError(f"Conflicting document namespace for {prefix}")
    root.setAttributeNS(XMLNS, f"xmlns:{prefix}", namespace)


def rel_part(part):
    folder, name = posixpath.split(part)
    return posixpath.join(folder, "_rels", name + ".rels")


def resolve_part(part, target):
    target = unquote(target)
    resolved = posixpath.normpath(target.lstrip("/") if target.startswith("/") else
                                  posixpath.join(posixpath.dirname(part), target))
    if resolved in (".", "..") or resolved.startswith("../") or is_external_target(target):
        raise ValueError(f"Invalid package relationship from {part}")
    return resolved


def is_external_target(target):
    return not target or "\\" in target or ":" in target or "#" in target


def relationship_attributes(node):
    for item in [node, *node.getElementsByTagName("*")]:
        for attr in list(item.attributes.values()):
            if attr.namespaceURI == R and attr.value:
                yield item, attr


class Package:
    def __init__(self, archive):
        self.archive = archive
        self.names = set(archive.namelist())
        if len(self.names) != len(archive.namelist()):
            raise ValueError("Duplicate package entries")
        self.documents = {}
        self.modified = set()
        self.added = {}
        self.orphans = set()

    def document(self, part):
        if part not in self.documents:
            self.documents[part] = minidom.parseString(self.archive.read(part))
        return self.documents[part]

    def relationships(self, part):
        path = rel_part(part)
        if path not in self.names and path not in self.documents:
            self.documents[path] = minidom.parseString(f'<Relationships xmlns="{REL}"/>')
        return self.document(path)

    def entries(self, part):
        return {item.getAttribute("Id"): item
                for item in elements(self.relationships(part).documentElement, REL, "Relationship")}

    def target(self, part, rid):
        relation = self.entries(part).get(rid)
        if relation is None or relation.getAttribute("TargetMode") == "External":
            raise ValueError(f"Missing or external relationship {rid} in {part}")
        target = resolve_part(part, relation.getAttribute("Target"))
        if target not in self.names:
            raise ValueError(f"Missing relationship part {target}")
        return target

    def add_relation(self, part, relation_type, target):
        relations = self.relationships(part)
        rid = "rIdMathType" + uuid.uuid4().hex
        relations.documentElement.appendChild(element(relations, REL, "Relationship", {
            "Id": rid, "Type": relation_type, "Target": posixpath.relpath(target, posixpath.dirname(part))}))
        self.modified.add(rel_part(part))
        return rid

    def content_type(self, part):
        suffix = posixpath.splitext(part)[1].lstrip(".")
        root = self.document("[Content_Types].xml").documentElement
        override = next((entry.getAttribute("ContentType") for entry in elements(root, CT, "Override")
                         if entry.getAttribute("PartName") == "/" + part), None)
        return override or next((entry.getAttribute("ContentType") for entry in elements(root, CT, "Default")
                                 if entry.getAttribute("Extension").lower() == suffix.lower()), None)

    def copy_resources(self, donor, source_part, target_part, node):
        """Copy only referenced donor resources, including Visio's OLE preview sidecar."""
        sources = {}
        donor_entries = donor.entries(source_part)
        for owner, attribute in list(relationship_attributes(node)):
            original = attribute.value
            if original not in sources:
                asset = donor.target(source_part, original)
                destination = self.copy_asset(donor, asset)
                sources[original] = self.add_relation(target_part, donor_entries[original].getAttribute("Type"), destination)
            owner.setAttributeNS(R, attribute.name, sources[original])

    def copy_asset(self, donor, part, parents=()):
        if part in parents or len(parents) >= 8:
            raise ValueError("Cyclic or deep donor asset relationships")
        folder, name = posixpath.split(part)
        destination = posixpath.join(folder, "mathtype-" + uuid.uuid4().hex + "-" + name)
        self.added[destination] = donor.archive.read(part)
        mime_type = donor.content_type(part)
        if not mime_type:
            raise ValueError(f"Missing content type for donor part {part}")
        types = self.document("[Content_Types].xml")
        types.documentElement.appendChild(element(types, CT, "Override", {
            "PartName": "/" + destination, "ContentType": mime_type}))
        self.modified.add("[Content_Types].xml")
        for rid, relation in donor.entries(part).items():
            asset = self.copy_asset(donor, donor.target(part, rid), (*parents, part))
            relations = self.relationships(destination)
            relations.documentElement.appendChild(element(relations, REL, "Relationship", {
                "Id": rid, "Type": relation.getAttribute("Type"),
                "Target": posixpath.relpath(asset, posixpath.dirname(destination))}))
            self.modified.add(rel_part(destination))
        return destination

    def remove_unused_relations(self, part, removed):
        document = self.document(part)
        used = {attr.value for _, attr in relationship_attributes(document.documentElement)}
        by_id = self.entries(part)
        for rid in removed - used:
            if rid in by_id:
                relation = by_id[rid]
                if relation.getAttribute("TargetMode") != "External":
                    target = resolve_part(part, relation.getAttribute("Target"))
                    if target.split("/")[:2] in (["word", "embeddings"], ["word", "media"],
                                                  ["ppt", "embeddings"], ["ppt", "media"],
                                                  ["visio", "embeddings"], ["visio", "media"]):
                        self.orphans.add(target)
                relation.parentNode.removeChild(relation)
                self.modified.add(rel_part(part))

    def _unreferenced_assets(self):
        if not self.orphans:
            return set()
        references = {}
        for path in self.names | self.modified:
            if not path.endswith(".rels"):
                continue
            directory, name = posixpath.split(path)
            owner = posixpath.join(posixpath.dirname(directory), name[:-5])
            for relation in elements(self.document(path).documentElement, REL, "Relationship"):
                if relation.getAttribute("TargetMode") == "External":
                    continue
                target = resolve_part(owner, relation.getAttribute("Target"))
                references.setdefault(target, set()).add(path)
        pending, removed = set(self.orphans), set()
        while pending:
            obsolete = {asset for asset in pending if not references.get(asset, set()) - removed}
            if not obsolete:
                break
            sidecars = {rel_part(asset) for asset in obsolete} & self.names
            removed.update(obsolete | sidecars)
            pending.difference_update(obsolete)
            pending.update(asset for asset, owners in references.items() if asset not in removed
                           and owners & sidecars and "/media/" in asset)
        if removed:
            types = self.document("[Content_Types].xml")
            for entry in elements(types.documentElement, CT, "Override"):
                if entry.getAttribute("PartName").lstrip("/") in removed:
                    types.documentElement.removeChild(entry)
            self.modified.add("[Content_Types].xml")
        return removed

    def write(self, output):
        removed = self._unreferenced_assets()
        replacements = {key: self.documents[key].toxml(encoding="utf-8") for key in self.modified}
        replacements.update(self.added)
        with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as result:
            for info in self.archive.infolist():
                if info.filename in removed:
                    continue
                replacement = replacements.pop(info.filename, None)
                result.writestr(copy(info), self.archive.read(info.filename) if replacement is None else replacement)
            for part, data in replacements.items():
                result.writestr(part, data)
