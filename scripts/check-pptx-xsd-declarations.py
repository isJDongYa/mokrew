#!/usr/bin/env python3
"""Join authored PPTX attributes to schema declarations.

Requires xmlschema==4.3.2, lxml==6.1.0, Node, and a built Mokrew tree. Supply the
published ECMA-376 Part 2 OpenPackagingConventions-XMLSchema.zip and a local
dependency directory with W3C xml.xsd and DCMI dc.xsd/dcterms.xsd/dcmitype.xsd. The bridge and
XSD loader have no network access. Results describe observations, not complete
checklist acceptance.
"""
import argparse
from base64 import b64encode
from collections import Counter, defaultdict
from csv import DictReader
from functools import lru_cache
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import re
from subprocess import PIPE, Popen
from urllib.parse import unquote, urlsplit
from xml.parsers import expat
from zipfile import BadZipFile, ZipFile

from lxml import etree
import xmlschema
from xmlschema.validators import XsdAttribute

THIS = Path(__file__).resolve()
XSD = "{http://www.w3.org/2001/XMLSchema}"
XML = "http://www.w3.org/XML/1998/namespace"
MCE = "http://schemas.openxmlformats.org/markup-compatibility/2006"
ASSETS = THIS.parents[1] / "packages/document/assets/ooxml-schemas"
ARCHIVES = {
    "Strict": "73fab4b04ddd93da020ed07583f755466dcaf69f115b2ff6649af7ae16a816f7",
    "Transitional": "d34187520749998af306faf1b730e568b0ca6d88ad24638a407c0a9bb4ca04fc",
    "OPC": "e5a0a7c1f43ac8b8f66d850f48545c2ead09f6d632bb8539fab79962c7fd55df",
}
DEPENDENCIES = ("xml.xsd", "dc.xsd", "dcterms.xsd", "dcmitype.xsd")


def digest(data):
    return sha256(data).hexdigest()


def read_xml(data):
    node = etree.fromstring(data, etree.XMLParser(no_network=True, resolve_entities=False))
    if node.getroottree().docinfo.doctype:
        raise ValueError("Document type declarations are outside this audit")
    return node


def opening_tags(raw):
    # A multiline start tag's last line from lxml does not identify the opening
    # declaration line used by the normative position catalog.
    parser = expat.ParserCreate(namespace_separator="}")
    parser.SetParamEntityParsing(expat.XML_PARAM_ENTITY_PARSING_NEVER)
    markers = []

    def start(name, _attributes):
        markers.append(("{" + name if "}" in name else name, parser.CurrentLineNumber))

    parser.StartElementHandler = start
    parser.Parse(raw, True)
    return markers


def namespace(qname):
    return qname[1:].split("}", 1)[0] if qname.startswith("{") else ""


def qname(uri, name):
    return "{" + uri + "}" + name if uri else name


def xml_paths(root):
    paths = {}

    def visit(element, path):
        paths[element] = path
        counts = Counter()
        for child in element:
            if not isinstance(child.tag, str):
                continue
            counts[child.tag] += 1
            visit(child, f"{path}/{child.tag}[{counts[child.tag]}]")

    visit(root, f"/{root.tag}[1]")
    return paths


def uses_mce(root):
    prefix = "{" + MCE + "}"
    return any(element.tag.startswith(prefix) or any(key.startswith(prefix) for key in element.attrib)
               for element in root.iter() if isinstance(element.tag, str))


def prepared_schema(raw, family, name):
    normalized = raw
    # Keep XSD element order and lines so authoritative source locations still refer to the original archive.
    if name == "opc-coreProperties.xsd":
        normalized = re.sub(rb'schemaLocation="https?://[^"]*/(dc|dcterms)\.xsd"', rb'schemaLocation="\1.xsd"', normalized)
        normalized = normalized.replace(
            b'<xs:import id="xml" namespace="http://www.w3.org/XML/1998/namespace"/>',
            b'<xs:import id="xml" namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="xml.xsd"/>',
        )
    normalized = re.sub(rb'schemaLocation="https?://[^"]*/xml\.xsd"', b'schemaLocation="xml.xsd"', normalized)
    normalized = normalized.replace(
        b'<xsd:import namespace="http://www.w3.org/XML/1998/namespace"/>',
        b'<xsd:import namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="xml.xsd"/>',
    )
    if family == "Strict" and name == "wml.xsd":
        # Match the existing product's interpretation of the three invalid optional ST_OnOff defaults.
        normalized = normalized.replace(
            b'type="s:ST_OnOff" use="optional" default="off"',
            b'type="s:ST_OnOff" use="optional" default="false"',
        )
    return normalized


class SchemaProfile:
    def __init__(self, family, archive, directory, dependencies):
        self.family = family
        self.original = {}
        self.parts = {}
        self.declaration_nodes = {}
        self.archive_hash = digest(archive.read_bytes())
        if self.archive_hash != ARCHIVES[family]:
            raise ValueError(f"Wrong {family} schema archive SHA-256: {self.archive_hash}")
        self.directory = directory / family
        self.directory.mkdir(parents=True, exist_ok=True)
        with ZipFile(archive) as zipped:
            for filename in zipped.namelist():
                if not filename.endswith(".xsd") or "/" in filename:
                    continue
                raw = zipped.read(filename)
                document = read_xml(raw)
                self.original[filename] = (document, digest(raw), opening_tags(raw))
                self.parts[document.get("targetNamespace")] = filename
                (self.directory / filename).write_bytes(prepared_schema(raw, family, filename))
        for filename, raw in dependencies.items():
            (self.directory / filename).write_bytes(prepared_schema(raw, family, filename))

    @lru_cache(maxsize=100)
    def schema(self, uri):
        return xmlschema.XMLSchema10(self.directory / self.parts[uri], allow="local", defuse="always")

    def location(self, component):
        if component is None or component.schema.url is None:
            return None
        filename = Path(unquote(urlsplit(component.schema.url).path)).name
        if filename not in self.original:
            return None
        if component.schema not in self.declaration_nodes:
            published, published_hash, starts = self.original[filename]
            authoritative = [node for node in published.iter() if isinstance(node.tag, str)]
            effective = [node for node in component.schema.root.iter() if isinstance(node.tag, str)]
            paths = xml_paths(published)
            mapped = {}
            for original, parsed, (start_tag, start_line) in zip(authoritative, effective, starts, strict=True):
                assert original.tag == parsed.tag == start_tag, filename
                assert original.get("ref") == parsed.get("ref") and original.get("name") == parsed.get("name"), filename
                mapped[id(parsed)] = {
                    "xsd": filename, "xsdSha256": published_hash, "line": start_line,
                    "position": paths[original],
                    "context": next((n.get("name") for n in original.iterancestors() if n.get("name")), None),
                    "xsdTag": original.tag,
                }
            self.declaration_nodes[component.schema] = mapped
        return self.declaration_nodes[component.schema].get(id(component.elem))

    @lru_cache(maxsize=20000)
    def bindings(self, declaration, effective_type):
        result = {}
        for name, attribute in declaration.get_attributes(effective_type).items():
            if not isinstance(attribute, XsdAttribute) or attribute.use == "prohibited":
                continue
            bound = self.location(attribute)
            ref = self.location(attribute.ref)
            actual = tuple({(row["xsd"], row["line"], row["position"]): row for row in (bound, ref)
                            if row and row["xsdTag"] == XSD + "attribute"}.values())
            lineage = []
            current = effective_type
            while current is not None:
                lineage.append({"type": current.name, "location": self.location(current)})
                base = getattr(current, "base_type", None)
                if base is None or (getattr(base, "attributes", None) or {}).get(name) is not attribute:
                    break
                current = base
            result[name] = (attribute, actual, lineage)
        return result

    def key(self, location, name):
        return (self.family, location["xsd"], location["line"], name)


class Bridge:
    def __enter__(self):
        self.process = Popen(["node", str(THIS.with_suffix(".mjs")), "bridge"], stdin=PIPE, stdout=PIPE,
                             text=True, encoding="utf-8")
        self.seq = 0
        return self

    def ask(self, **kwargs):
        self.seq += 1
        self.process.stdin.write(json.dumps(dict(id=self.seq, **kwargs)) + "\n")
        self.process.stdin.flush()
        line = self.process.stdout.readline()
        if not line:
            raise RuntimeError("Mokrew XML bridge closed without a reply")
        response = json.loads(line)
        assert response["id"] == self.seq
        return response

    def __exit__(self, kind, error, trace):
        self.process.stdin.close()
        status = self.process.wait(timeout=15)
        if error is None and status:
            raise RuntimeError("Mokrew XML bridge exited " + str(status))


def catalog_rows(path, extensions):
    with path.open(encoding="utf-8", newline="") as file:
        items = [item for item in DictReader(file, delimiter="\t") if item["kind"] == "attribute"]
    selected = {(item["profile"], item["schema"], int(item["line"]), qname(item["namespace"], item["local"])): item
                for item in items}
    if len(selected) != len(items) or any(item[0] not in ARCHIVES for item in selected):
        raise ValueError("Applicable declaration index does not have unique official attribute positions")
    with extensions.open(encoding="utf-8", newline="") as file:
        unbound_extensions = [item for item in DictReader(file, delimiter="\t") if item["kind"] == "attribute"]
    return selected, unbound_extensions


def validation_errors(schema, root, **hooks):
    resource = xmlschema.XMLResource(root, allow="local", defuse="always")
    return [{"path": item.path, "reason": item.reason}
            for item in schema.iter_decode(resource, validation="lax", use_defaults=False, use_location_hints=False, **hooks)
            if isinstance(item, xmlschema.XMLSchemaValidationError)]


def analyze(profile, root, source_root, mapping, known, gather_candidates=False):
    schema = profile.schema(namespace(root.tag))
    stack = []
    raw_paths = xml_paths(source_root)
    original_by_path = {path: element for element, path in raw_paths.items()}
    projected_paths = raw_paths if root is source_root else xml_paths(root)
    observations = {}
    unbound = Counter()
    owner_candidates = []

    def entering(element, declared):
        stack.append((element, declared))

    def typed(data, declared, effective):
        element, source_declared = stack.pop()
        assert element.tag == data.tag and source_declared is declared, element.tag
        projected = projected_paths[element]
        original = mapping.get(projected, projected)
        authored = original_by_path[original]
        attributes = profile.bindings(declared, effective) if effective is not None else {}
        for name, value in element.attrib.items():
            candidate = attributes.get(name)
            if not candidate or name not in authored.attrib or authored.attrib[name] != value:
                unbound[name] += 1
                continue
            attribute, locations, lineage = candidate
            for location in locations:
                key = profile.key(location, name)
                if key not in known or key in observations:
                    continue
                # Lax decoding can see anchors in an invalid part. Insist that the whole part passed
                # before counting them and note only the single authentic occurrence for each position.
                observations[key] = {
                    "owner": authored.tag, "path": original, "projectedPath": projected,
                    "line": authored.sourceline, "attribute": name, "value": value,
                    "elementDeclaration": profile.location(declared), "declaration": location,
                    "activeType": effective.name, "lineage": lineage, "attributeType": attribute.type.name,
                }
        if gather_candidates:
            for name, (attribute, locations, lineage) in attributes.items():
                if name in element.attrib:
                    continue
                joined = [profile.key(location, name) for location in locations if profile.key(location, name) in known]
                if joined:
                    owner_candidates.append((original, authored.tag, name, attribute, joined))
        return data

    errors = validation_errors(schema, root, validation_hook=entering, element_hook=typed)
    assert not stack
    if errors:
        return {}, errors, unbound, []
    return observations, errors, unbound, owner_candidates


def analyze_vml(profile, envelope, known, source_envelope=None, source_mapping=None):
    # ECMA-376 Part 4 §8.2 uses a no-namespace xml envelope. The normative
    # VML schema applies to the enclosed markup and does not declare that root.
    if profile.family != "Transitional" or envelope.tag != "xml" or uses_mce(envelope):
        return {}, [{"path": "/xml[1]", "reason": "Unsupported raw VML envelope"}], Counter(), []
    if envelope.attrib or (envelope.text or "").strip():
        return {}, [{"path": "/xml[1]", "reason": "Unexpected envelope attributes or text"}], Counter(), []
    physical = xml_paths(envelope)
    raw_envelope = source_envelope if source_envelope is not None else envelope
    observations = {}
    failures = []
    unbound = Counter()
    for child in envelope:
        if not isinstance(child.tag, str):
            continue
        owner_schema = profile.parts.get(namespace(child.tag), "")
        if not owner_schema.startswith("vml-") or (child.tail or "").strip():
            failures.append({"path": physical[child], "reason": "Unvalidated VML envelope content"})
            continue
        mapping = {local: physical[node] if source_mapping is None else source_mapping[physical[node]]
                   for node, local in xml_paths(child).items()}
        data, errors, outside, _ = analyze(profile, child, raw_envelope, mapping, known)
        failures.extend({"path": physical[child], "schemaPath": error["path"], "reason": error["reason"]} for error in errors)
        unbound.update(outside)
        for key, record in data.items():
            observations.setdefault(key, dict(record, validation="official VML payload within native xml envelope"))
    return ({} if failures else observations), failures, unbound, []


def authored_vml(profile, native, known, bridge, part, payload):
    if not uses_mce(native):
        return analyze_vml(profile, native, known)
    effective = bridge.ask(mode="effective", part=part, base64=b64encode(payload).decode(),
                           supported=sorted(uri for uri in (*profile.parts, XML) if uri))
    if "error" in effective:
        return {}, [{"path": "/xml[1]", "reason": effective["error"]}], Counter(), []
    projection = effective["value"]
    return analyze_vml(profile, read_xml(projection["xml"].encode()), known, native, projection["mapping"])


def write_json(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def file_is_xml(info):
    return not info.is_dir() and info.filename.lower().endswith((".xml", ".rels", ".vml"))


def scan(root, known, extensions, profiles, bridge, paths, report_path):
    supported = {label: sorted(uri for uri in (*profile.parts, XML) if uri) for label, profile in profiles.items()}
    witnesses = defaultdict(dict)
    packages = []
    issues = []
    unmatched = Counter()
    for number, file in enumerate(paths, 1):
        name = file.relative_to(root).as_posix()
        graph = bridge.ask(mode="graph", file=str(file))
        if "error" in graph:
            packages.append({"file": name, "status": "invalid package graph", "error": graph["error"]})
            continue
        info = graph["value"]
        label = info["family"]
        package_profile = profiles[label]
        admitted = set(info["reachable"])
        vml_parts = set(info["vmlParts"])
        parts = Counter()
        packages.append({"file": name, "sha256": info["sha256"], "profile": label, "parts": parts})
        with ZipFile(file) as archive:
            for member in archive.infolist():
                part = member.filename
                if not file_is_xml(member):
                    continue
                if part not in admitted:
                    parts["unreachable XML part"] += 1
                    continue
                try:
                    payload = archive.read(member)
                    native = read_xml(payload)
                    uri = namespace(native.tag)
                    profile = profiles["OPC"] if uri in profiles["OPC"].parts else package_profile
                    has_mce = uses_mce(native)
                    if part in vml_parts and has_mce:
                        records, failures, unbound = {}, [], Counter()
                        status = "authored MCE VML envelope"
                    elif part in vml_parts:
                        records, failures, unbound, _ = analyze_vml(profile, native, known)
                        status = "invalid VML payload XSD" if failures else "valid VML payload XSD"
                    else:
                        if uri not in profile.parts:
                            parts["root namespace not indexed"] += 1
                            continue
                        records, failures, unbound, _ = analyze(profile, native, native, {}, known)
                        status = "invalid raw XSD" if failures else "valid raw XSD"
                    unmatched.update(unbound)
                    parts[status] += 1
                    if failures:
                        issues.append({"file": name, "part": part, "lane": "raw", "errors": failures[:5]})
                    for key, event in records.items():
                        witnesses[key].setdefault("raw", dict(file=name, sha256=info["sha256"], part=part, **event))

                    if part in vml_parts and has_mce:
                        records, failures, unbound, _ = authored_vml(profile, native, known, bridge, part, payload)
                        status = "invalid MCE-effective VML payload XSD" if failures else "valid MCE-effective VML payload XSD"
                        unmatched.update(unbound)
                        parts[status] += 1
                        if failures:
                            issues.append({"file": name, "part": part, "lane": "mce-effective", "errors": failures[:5]})
                        for key, event in records.items():
                            witnesses[key].setdefault("mce-effective", dict(file=name, sha256=info["sha256"], part=part, **event))
                    elif has_mce:
                        effective = bridge.ask(mode="effective", part=part, base64=b64encode(payload).decode(),
                                               supported=supported[label])
                        if "error" in effective:
                            parts["MCE projection failed"] += 1
                            issues.append({"file": name, "part": part, "lane": "mce-effective", "error": effective["error"]})
                            continue
                        projection = effective["value"]
                        records, failures, unbound, _ = analyze(profile, read_xml(projection["xml"].encode()),
                                                               native, projection["mapping"], known)
                        status = "invalid MCE-effective XSD" if failures else "valid MCE-effective XSD"
                        parts[status] += 1
                        if failures:
                            issues.append({"file": name, "part": part, "lane": "mce-effective", "errors": failures[:5]})
                        for key, event in records.items():
                            witnesses[key].setdefault("mce-effective", dict(file=name, sha256=info["sha256"], part=part, **event))
                except (BadZipFile, etree.XMLSyntaxError, ValueError, xmlschema.XMLSchemaException) as issue:
                    parts["could not validate part"] += 1
                    issues.append({"file": name, "part": part, "lane": "schema load/parse", "error": str(issue)[:1800]})
        if number % 12 == 0:
            print(f"Scanned {number}/{len(paths)} packages; {len(witnesses)} distinct XSD attribute declarations", flush=True)

    summary = defaultdict(Counter)
    for key in known:
        schema = f"{key[0]} {key[1]}"
        summary[schema]["applicable"] += 1
        if key not in witnesses:
            summary[schema]["missing"] += 1
        else:
            summary[schema]["observed"] += 1
            for lane in witnesses[key]:
                summary[schema][lane] += 1
    extension_summary = defaultdict(Counter)
    for row in extensions:
        extension_summary[row["schema_namespace"]]["not independently typed"] += 1
    report = {
        "scope": "All reachable XML parts in the supplied test1 PPTX corpus. Invalid whole parts do not count.",
        "coverageComplete": len(witnesses) == len(known) and not extensions,
        "schemaEngine": xmlschema.__version__,
        "archives": {key: profile.archive_hash for key, profile in profiles.items()},
        "packageCount": len(paths), "packages": packages,
        "observedUnique": len(witnesses), "applicableBase": len(known),
        "observedRaw": sum("raw" in items for items in witnesses.values()),
        "observedMceEffective": sum("mce-effective" in items for items in witnesses.values()),
        "mceEffectiveOnly": sum(set(items) == {"mce-effective"} for items in witnesses.values()),
        "bySchema": dict(sorted(summary.items())),
        "witnesses": [{"key": list(key), "catalog": known[key], "observations": witness}
                      for key, witness in sorted(witnesses.items())],
        "missing": [known[key] for key in sorted(known.keys() - witnesses.keys())],
        "extensionStatus": "The base ECMA join does not assign Microsoft extension declarations.",
        "extensionBySchema": dict(extension_summary), "extensionRemaining": extensions,
        "untypedAttributesInBaseParts": unmatched.most_common(),
        "issues": issues,
    }
    write_json(report_path, report)
    print(f"Observed {len(witnesses)}/{len(known)} base declaration positions; {len(known) - len(witnesses)} base and {len(extensions)} extension attributes remain.")
    return report



def scalar_string(value):
    if isinstance(value, bool):
        return "true" if value else "false"
    if value is not None:
        return str(value)


def candidate_values(attribute, owner):
    name = attribute.name
    uri = namespace(name)
    raw_name = name.rsplit("}", 1)[-1]
    local = raw_name.lower()
    if uri and (uri != XML or local != "lang"):
        return []
    if local in {"id", "uri", "url", "ref", "target", "href", "src", "macro", "path"} or raw_name.endswith(
        ("Id", "ID", "Uri", "URI", "Ref", "Target", "Path"),
    ):
        return []
    accepted = {}
    data_type = attribute.type
    chain = []
    cursor = data_type
    while cursor is not None:
        chain.append(cursor)
        cursor = getattr(cursor, "base_type", None)
    basic = {str(item.name).rsplit("}", 1)[-1] for item in chain}
    if basic & {"ID", "IDREF", "IDREFS", "QName", "anyURI", "languageRange"}:
        return []

    def offer(values, basis):
        for value in values:
            raw = scalar_string(value)
            if raw is not None and len(raw) <= 120:
                accepted.setdefault(raw, basis)

    if attribute.fixed is not None:
        offer([attribute.fixed], "fixed schema value")
    elif local in {"lang", "altlang"}:
        offer(["en-US"], "BCP 47 language tag")
    else:
        for datatype in chain:
            enum = getattr(datatype, "enumeration", None)
            if enum:
                offer(enum, "schema enumeration")
        if "boolean" in basic or any(local_type.endswith(("OnOff", "TrueFalse")) for local_type in basic):
            offer(["true", "false"], "boolean lexical value")
        if any("Percentage" in name for name in basic):
            offer(["50%", "50000", "0%", "0"], "bounded percentage")
        if basic & {"integer", "int", "unsignedInt", "positiveInteger", "nonNegativeInteger", "decimal",
                    "long", "short", "unsignedShort", "unsignedLong", "double", "float"}:
            offer([1, 0, 120, 12700], "bounded numeric value")
        if attribute.default is not None:
            offer([attribute.default], "explicitly authored schema default")
    nsmap = {prefix or "": uri for prefix, uri in owner.nsmap.items()}
    return [(value, basis) for value, basis in accepted.items() if data_type.is_valid(value, namespaces=nsmap)]


def complete_opc_keywords(native, missing, profile, known):
    cp = "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}"
    lang = "{" + XML + "}lang"
    key = ("OPC", "opc-coreProperties.xsd", 45, lang)
    keywords = native.find(cp + "keywords")
    if key not in missing or native.tag != cp + "coreProperties" or keywords is None or keywords.find(cp + "value") is not None:
        return []
    # The standardized local value particle provides the second language owner while retaining the existing keywords.
    child = etree.SubElement(keywords, cp + "value", {lang: "fr-CA"})
    child.text = "présentation de contrôle"
    chosen = xml_paths(native)[child]
    actual, failures, _, _ = analyze(profile, native, native, {}, known)
    if failures or key not in actual or actual[key]["path"] != chosen:
        keywords.remove(child)
        return []
    return [(key, "CP CT_Keywords/value child with BCP 47 language tag")]


def generate(root, seeds, witness_dir, limit, observed, profiles, known, bridge, output):
    missing = set(known) - {tuple(item["key"]) for item in observed["witnesses"]}
    index = {"sourceAuditSha256": observed["auditSha256"], "fixtures": []}
    folder = (root / witness_dir).resolve()
    if not folder.is_relative_to(root) or folder == root:
        raise ValueError("Witness directory must be a dedicated subdirectory of test1")
    folder.mkdir(parents=True, exist_ok=True)
    for seed in seeds:
        original = bridge.ask(mode="graph", file=str(seed))
        if "error" in original:
            raise ValueError(seed.name + ": " + original["error"])
        package = original["value"]
        if package["signed"]:
            raise ValueError("Witness seeds must be unsigned packages: " + seed.name)
        changed = {}
        witnesses = {}
        with ZipFile(seed) as archive:
            for member in archive.infolist():
                if len(witnesses) >= limit or not file_is_xml(member) or member.filename not in package["reachable"]:
                    continue
                part = member.filename
                native = read_xml(archive.read(member))
                uri = namespace(native.tag)
                profile = profiles["OPC"] if uri in profiles["OPC"].parts else profiles[package["family"]]
                if uri not in profile.parts or uses_mce(native):
                    continue
                try:
                    original_observations, original_errors, _, available = analyze(
                        profile, native, native, {}, known, gather_candidates=True,
                    )
                except xmlschema.XMLSchemaException:
                    continue
                if original_errors:
                    continue
                authored = {path: node for node, path in xml_paths(native).items()}
                selected = {}
                if profile.family == "OPC":
                    selected.update(complete_opc_keywords(native, missing - witnesses.keys(), profile, known))
                for path, owner, name, attribute, declared_keys in available:
                    if len(witnesses) + len(selected) >= limit:
                        break
                    proposed_keys = [key for key in declared_keys
                                     if key in missing and key not in witnesses and key not in selected and key not in original_observations]
                    if not proposed_keys:
                        continue
                    element = authored[path]
                    for value, basis in candidate_values(attribute, element):
                        element.set(name, value)
                        typed, errors, _, _ = analyze(profile, native, native, {}, known)
                        if not errors and all(key in typed and typed[key]["path"] == path and typed[key]["value"] == value
                                              for key in proposed_keys):
                            selected.update((key, basis) for key in proposed_keys)
                            break
                        del element.attrib[name]
                if not selected:
                    continue
                payload = etree.tostring(native, encoding="UTF-8", xml_declaration=True)
                reparsed = read_xml(payload)
                checked, errors, _, _ = analyze(profile, reparsed, reparsed, {}, known)
                if errors or not all(key in checked for key in selected):
                    raise ValueError("Re-serialized witness XML failed schema validation: " + part)
                changed[part] = payload
                for key, basis in selected.items():
                    expected = checked[key]
                    witnesses[key] = {"key": list(key), "part": part, "basis": basis, **expected}
            if not witnesses:
                print("No new safely authorable declaration for " + seed.name)
                continue
            name = "pptx-v004-" + seed.stem.removeprefix("pptx-") + ".pptx"
            target = folder / name
            buffer = BytesIO()
            with ZipFile(buffer, "w") as result:
                for item in archive.infolist():
                    result.writestr(item, changed[item.filename] if item.filename in changed else archive.read(item))
            data = buffer.getvalue()
            if target.exists() and target.read_bytes() != data:
                raise FileExistsError("Refusing to replace a distinct test1 witness: " + str(target))
            if not target.exists():
                target.write_bytes(data)
        file = target.relative_to(root).as_posix()
        record = {"file": file, "seed": seed.relative_to(root).as_posix(), "seedSha256": package["sha256"],
                  "sha256": digest(data), "modifiedParts": sorted(changed), "observations": list(witnesses.values())}
        index["fixtures"].append(record)
        witness_info = target.with_suffix(".json")
        write_json(witness_info, record)
        missing.difference_update(witnesses)
        print(f"{file}: {len(witnesses)} new declaration keys")
    index["newDeclarationKeys"] = sum(len(fixture["observations"]) for fixture in index["fixtures"])
    write_json(output / "generated-witnesses.json", index)


def verify_generated(root, witness_path, profiles, known, bridge, output, native_verification=None):
    index = json.loads(witness_path.read_text())
    claimed = set()
    native = {item["file"]: item["savedSha256"] for item in native_verification["fixtures"]} if native_verification else {}
    artifacts = []
    for fixture in index["fixtures"]:
        file = fixture["file"]
        source = root / file
        graph = bridge.ask(mode="graph", file=str(source))
        assert "value" in graph, graph
        package = graph["value"]
        assert package["sha256"] == (native[file] if native else fixture["sha256"]), file
        observed = defaultdict(list)
        for item in fixture["observations"]:
            observed[item["part"]].append(item)
        verified = []
        with ZipFile(source) as archive:
            for part, known_witnesses in observed.items():
                assert part in package["reachable"], part
                payload = archive.read(part)
                node = read_xml(payload)
                uri = namespace(node.tag)
                profile = profiles["OPC"] if uri in profiles["OPC"].parts else profiles[package["family"]]
                if part in package["vmlParts"]:
                    all_sites, errors, _, _ = authored_vml(profile, node, known, bridge, part, payload)
                else:
                    all_sites, errors, _, _ = analyze(profile, node, node, {}, known)
                if errors:
                    raise ValueError(f"{file} {part}: {errors}")
                for witness in known_witnesses:
                    key = tuple(witness["key"])
                    authored = all_sites[key]
                    for detail in ("path", "owner", "attribute", "value", "activeType", "declaration", "attributeType"):
                        assert authored[detail] == witness[detail], (file, part, key, detail)
                    assert key not in claimed, key
                    claimed.add(key)
                    verified.append({"key": witness["key"], "part": part, "path": authored["path"],
                                     "value": authored["value"]})
        artifacts.append({"file": file, "sha256": package["sha256"], "observations": verified})
    assert len(claimed) == index["newDeclarationKeys"] and len(claimed) > 0
    name = "witness-independent-cold.json" if native else "witness-independent-source.json"
    write_json(output / name, {"verifiedDeclarationKeys": len(claimed), "fixtures": artifacts})
    print(f"Independently verified {len(claimed)} exact authored declaration sites in {len(artifacts)} packages.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--test1", type=Path, required=True)
    parser.add_argument("--catalog", type=Path, required=True)
    parser.add_argument("--extensions", type=Path, required=True)
    parser.add_argument("--opc", type=Path, required=True)
    parser.add_argument("--dependencies", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--only", action="append", help="Limit corpus by filename or relative path, repeatable")
    parser.add_argument("--baseline", type=Path, help="Generate witnesses against a completed base attribute audit")
    parser.add_argument("--witness-dir", type=Path, help="New fixture directory relative to test1")
    parser.add_argument("--limit-per-seed", type=int, default=24)
    parser.add_argument("--verify-witnesses", type=Path, help="Reindex exact generated attribute occurrences")
    parser.add_argument("--native-verification", type=Path, help="Link a cold fixture to Mokrew's saved SHA-256")
    args = parser.parse_args()
    if args.baseline and (not args.only or not args.witness_dir or args.limit_per_seed < 1):
        parser.error("--baseline requires explicit --only seeds, --witness-dir and a positive --limit-per-seed")
    if args.baseline and args.verify_witnesses:
        parser.error("Generate or verify witnesses in one run")
    if args.native_verification and not args.verify_witnesses:
        parser.error("--native-verification is specific to --verify-witnesses")
    root = args.test1.resolve()
    args.output.mkdir(parents=True, exist_ok=True)
    dependencies = {name: (args.dependencies / name).read_bytes() for name in DEPENDENCIES}
    profiles = {family: SchemaProfile(
        family,
        args.opc if family == "OPC" else ASSETS / f"OfficeOpenXML-XMLSchema-{family}.zip",
        args.output / "schemas", dependencies,
    ) for family in ARCHIVES}
    known, extensions = catalog_rows(args.catalog, args.extensions)
    paths = sorted(file for file in root.rglob("*.pptx") if file.is_file() and (
        not args.only or file.name in args.only or file.relative_to(root).as_posix() in args.only
    ))
    if not paths:
        raise ValueError("No PPTX source files selected from test1")
    with Bridge() as bridge:
        if args.baseline:
            snapshot = json.loads(args.baseline.read_text())
            snapshot["auditSha256"] = digest(args.baseline.read_bytes())
            generate(root, paths, args.witness_dir, args.limit_per_seed, snapshot, profiles, known, bridge, args.output)
        elif args.verify_witnesses:
            native = json.loads(args.native_verification.read_text()) if args.native_verification else None
            verify_generated(root, args.verify_witnesses, profiles, known, bridge, args.output, native)
        else:
            scan(root, known, extensions, profiles, bridge, paths, args.output / "attribute-declaration-audit.json")
    write_json(args.output / "inputs.json", {
        "catalog": digest(args.catalog.read_bytes()),
        "extensionCatalog": digest(args.extensions.read_bytes()),
        "dependencySha256": {name: digest(data) for name, data in dependencies.items()},
    })


if __name__ == "__main__":
    main()
