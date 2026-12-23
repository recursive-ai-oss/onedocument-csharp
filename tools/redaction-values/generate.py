#!/usr/bin/env python3
"""Writes src/OneDocument/Redaction/FormatValues.Generated.cs from the pinned schemas.

For every attribute (and for numbers held as element text in drawing and extended-property namespaces) whose schema type
admits no free text - an enumeration, a boolean, a number, a hexadecimal number, a GUID, a cell reference, a language tag -
the table records which of those forms a value may take. Redaction leaves such a value alone. An element and attribute
that is declared with a text type anywhere is left out, so it stays redactable.

Run from the repository root: python3 tools/redaction-values/generate.py
"""
import glob
import xml.etree.ElementTree as ET

XS = "{http://www.w3.org/2001/XMLSchema}"
XSD = "http://www.w3.org/2001/XMLSchema"

NUMERIC = {"int", "integer", "long", "short", "byte", "unsignedInt", "unsignedLong", "unsignedShort", "unsignedByte",
           "nonNegativeInteger", "positiveInteger", "decimal", "double", "float"}

# Types declared as strings whose name says what the string holds.
NAMED = {"ST_Ref": "R", "ST_RefA": "R", "ST_CellRef": "R", "ST_Guid": "G", "ST_Lang": "L"}

# Numbers that are data a reader is shown, not settings of the format: cached pivot values and axis limits.
CONTENT = {
    ("n", "v"), ("sharedItems", "minValue"), ("sharedItems", "maxValue"), ("rangePr", "startNum"), ("rangePr", "endNum"),
    ("rangePr", "groupInterval"), ("top10", "val"), ("top10", "filterVal"), ("dynamicFilter", "val"),
    ("dynamicFilter", "maxVal"), ("max", "val"), ("min", "val"),
}

# Namespaces whose elements hold numbers or enumerations as text that place or count things.
TEXT_NAMESPACES = ("wordprocessingDrawing", "spreadsheetDrawing", "extended-properties", "extendedProperties",
                   "wordprocessingml/2010/wordprocessingDrawing", "office:excel")

types = {}       # (namespace, name) -> ("simple"|"complex", node, document)
groups = {}      # attribute groups
attributes = {}  # global attributes
elements = []    # (namespace, element name, declaration node, document)


class Document:
    def __init__(self, path):
        self.prefixes = {}
        for event, value in ET.iterparse(path, events=("start-ns",)):
            self.prefixes[value[0]] = value[1]
        self.root = ET.parse(path).getroot()
        self.ns = self.root.get("targetNamespace", "")

    def resolve(self, qname):
        prefix, _, local = qname.rpartition(":")
        return (self.prefixes.get(prefix, ""), local)


documents = [Document(p) for p in sorted(glob.glob("schemas/**/*.xsd", recursive=True))]
for doc in documents:
    for node in doc.root:
        name = node.get("name")
        if node.tag == XS + "simpleType":
            types[(doc.ns, name)] = ("simple", node, doc)
        elif node.tag == XS + "complexType":
            types[(doc.ns, name)] = ("complex", node, doc)
        elif node.tag == XS + "attributeGroup":
            groups[(doc.ns, name)] = (node, doc)
        elif node.tag == XS + "attribute":
            attributes[(doc.ns, name)] = (node, doc)
    for node in doc.root.iter(XS + "element"):
        if node.get("name"):
            elements.append((doc.ns, node.get("name"), node, doc))

enums = []


def enum_id(tokens):
    key = " ".join(sorted(tokens))
    if key not in enums:
        enums.append(key)
    return enums.index(key)


def simple(ref, doc, node=None, seen=frozenset()):
    """The set of forms a simple type admits, or None when it admits free text."""
    if ref is not None:
        ns, local = doc.resolve(ref)
        if ns == XSD:
            if local in NUMERIC:
                return {"N"}
            if local == "boolean":
                return {"B"}
            if local == "hexBinary":
                return {"H"}
            return None
        if local in NAMED:
            return {NAMED[local]}
        if (ns, local) in seen or (ns, local) not in types:
            return None
        kind, node, doc = types[(ns, local)]
        if kind != "simple":
            return None
        seen = seen | {(ns, local)}
    restriction = node.find(XS + "restriction")
    if restriction is not None:
        values = [e.get("value") for e in restriction.findall(XS + "enumeration")]
        if values:
            base = restriction.get("base")
            if base is not None and doc.resolve(base)[0] == XSD and doc.resolve(base)[1] in NUMERIC:
                return {"N"}
            if any(v is None or v == "" or " " in v for v in values):
                return None
            return {"E%d" % enum_id(values)}
        patterns = [p.get("value") for p in restriction.findall(XS + "pattern")]
        if patterns and all(p.startswith("-?[0-9]") or p.startswith("[0-9]") or p.startswith("((100)|") or p.startswith("(-?[0-9]") or p.startswith("0*(") for p in patterns) or patterns and all("[0-9]" in p and p.endswith("%") for p in patterns):
            return {"N"}
        base = restriction.get("base")
        if base is not None:
            return simple(base, doc, None, seen)
        inner = restriction.find(XS + "simpleType")
        return simple(None, doc, inner, seen) if inner is not None else None
    union = node.find(XS + "union")
    if union is not None:
        result = set()
        members = [simple(m, doc, None, seen) for m in union.get("memberTypes", "").split()]
        members += [simple(None, doc, inner, seen) for inner in union.findall(XS + "simpleType")]
        for m in members:
            if m is None:
                return None
            result |= m
        return result or None
    listed = node.find(XS + "list")
    if listed is not None:
        item = listed.get("itemType")
        result = simple(item, doc, None, seen) if item else simple(None, doc, listed.find(XS + "simpleType"), seen)
        return None if result is None else result | {"S"}
    return None


def attribute_of(node, doc):
    ref = node.get("ref")
    if ref is not None:
        key = doc.resolve(ref)
        if key not in attributes:
            return None
        node, doc = attributes[key]
    name = node.get("name")
    if node.get("type") is not None:
        forms = simple(node.get("type"), doc)
    else:
        inner = node.find(XS + "simpleType")
        forms = simple(None, doc, inner) if inner is not None else None
    return name, forms


def foreign(node, doc, own):
    ref = node.get("ref")
    return ref is not None and doc.resolve(ref)[0] != own


def declared(node, doc, seen):
    """Yields (attribute name, forms) for everything a complex type declares, and ("#", forms) for its text."""
    for child in node:
        if child.tag == XS + "attribute":
            # An attribute of another namespace (r:id) is not the unqualified attribute of the same name.
            if foreign(child, doc, doc.ns):
                continue
            found = attribute_of(child, doc)
            if found:
                yield found
        elif child.tag == XS + "attributeGroup" and child.get("ref"):
            key = doc.resolve(child.get("ref"))
            if key in groups and key not in seen:
                yield from declared(*groups[key], seen | {key})
        elif child.tag in (XS + "complexContent", XS + "simpleContent"):
            for derived in child:
                base = derived.get("base")
                if base:
                    key = doc.resolve(base)
                    if key in types and types[key][0] == "complex" and key not in seen:
                        yield from declared(types[key][1], types[key][2], seen | {key})
                    elif child.tag == XS + "simpleContent":
                        yield "#", simple(base, doc)
                yield from declared(derived, doc, seen)


table = {}   # (namespace, element, attribute) -> forms or None
for ns, name, node, doc in elements:
    found = []
    ref = node.get("type")
    if ref is not None:
        key = doc.resolve(ref)
        if key in types and types[key][0] == "complex":
            found = list(declared(types[key][1], types[key][2], frozenset([key])))
        else:
            found = [("#", simple(ref, doc))]
    else:
        inner = node.find(XS + "complexType")
        if inner is not None:
            found = list(declared(inner, doc, frozenset()))
        elif node.find(XS + "simpleType") is not None:
            found = [("#", simple(None, doc, node.find(XS + "simpleType")))]
    for attribute, forms in found:
        if attribute == "#" and not ns.endswith(TEXT_NAMESPACES):
            continue
        if (name, attribute) in CONTENT:
            forms = None
        key = (ns, name, attribute)
        if key not in table:
            table[key] = forms
        elif table[key] is not None:
            table[key] = None if forms is None else table[key] | forms

# Attributes other vocabularies place on elements, such as the paragraph identifiers of later Word versions.
for (ns, name), (node, doc) in attributes.items():
    found = attribute_of(node, doc)
    if found and found[1]:
        table[(ns, "*", name)] = found[1]

kept = {k: v for k, v in table.items() if v}
namespaces = sorted({k[0] for k in kept})
form_sets = sorted({" ".join(sorted(v)) for v in kept.values()})
by_namespace = {}
for (ns, element, attribute), forms in kept.items():
    by_namespace.setdefault(ns, []).append("%s/%s=%d" % (element, attribute, form_sets.index(" ".join(sorted(forms)))))


def quoted(text):
    return '"' + text.replace("\\", "\\\\").replace('"', '\\"') + '"'


out = [
    "// <auto-generated/>",
    "// Written by tools/redaction-values/generate.py from the pinned schemas; do not edit.",
    "// The names and enumeration values come from ECMA-376 and the Microsoft extension schemas (see THIRD-PARTY-NOTICES.md).",
    "namespace RecursiveAI.OneDocument.Redaction;",
    "",
    "internal static partial class FormatValues",
    "{",
    "    // Per namespace: element/attribute=index into Forms; the attribute \"#\" is the element's text.",
    "    private static readonly (string Namespace, string Entries)[] Declarations =",
    "    [",
]
for ns in namespaces:
    out.append("        (%s, %s)," % (quoted(ns), quoted(";".join(sorted(by_namespace[ns])))))
out += ["    ];", "", "    private static readonly string[] Forms =", "    ["]
out += ["        %s," % quoted(f) for f in form_sets]
out += ["    ];", "", "    private static readonly string[] Enumerations =", "    ["]
out += ["        %s," % quoted(e) for e in enums]
out += ["    ];", "}", ""]
with open("src/OneDocument/Redaction/FormatValues.Generated.cs", "w", encoding="utf-8", newline="\n") as f:
    f.write("\n".join(out))
print(len(namespaces), "namespaces", len(kept), "entries", len(form_sets), "form sets", len(enums), "enumerations")
