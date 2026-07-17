from __future__ import annotations

import re
from typing import Any

from .redaction import redact_connection_string, redact_external_target
from .xmlutil import local_name

_M_SOURCE_FUNCTIONS = {
    "Access.Database",
    "AzureStorage.Blobs",
    "Csv.Document",
    "Excel.CurrentWorkbook",
    "Excel.Workbook",
    "File.Contents",
    "Folder.Files",
    "Json.Document",
    "OData.Feed",
    "Odbc.DataSource",
    "Odbc.Query",
    "OleDb.DataSource",
    "SharePoint.Files",
    "SharePoint.Tables",
    "Sql.Database",
    "Sql.Databases",
    "Table.FromRows",
    "Web.Contents",
}
_IDENTIFIER = re.compile(r'#"(?:[^"]|"")+"|[A-Za-z_][A-Za-z0-9_.]*')
_QUERY_HEADER = re.compile(
    r'(?:\A|;)\s*(?:shared\s+)?(?P<name>#"(?:[^"]|"")+"|[A-Za-z_][A-Za-z0-9_. ]*)\s*=',
    re.IGNORECASE,
)
_SECTION = re.compile(r"\bsection\s+(?P<name>[A-Za-z_][A-Za-z0-9_.]*)\s*;", re.IGNORECASE)
_SOURCE_CALL = re.compile(r"(?P<name>[A-Za-z_][A-Za-z0-9_.]*)\s*\(", re.MULTILINE)
_STRING = re.compile(r'"(?:[^"\\]|""|\\.)*"')
_SECRET_RE = re.compile(
    r"(?i)(password|pwd|token|api[_-]?key|secret|client[_-]?secret)\s*[=:]\s*([^,;\]\}\s]+)"
)


def _unquote_identifier(value: str) -> str:
    value = value.strip()
    if value.startswith('#"') and value.endswith('"'):
        return value[2:-1].replace('""', '"')
    return value


def _strip_comments(text: str) -> str:
    output: list[str] = []
    index = 0
    while index < len(text):
        if text[index] == '"':
            match = _STRING.match(text, index)
            if match:
                output.append(match.group(0))
                index = match.end()
                continue
        if text.startswith("//", index):
            end = text.find("\n", index)
            index = len(text) if end < 0 else end
            continue
        if text.startswith("/*", index):
            end = text.find("*/", index + 2)
            index = len(text) if end < 0 else end + 2
            continue
        output.append(text[index])
        index += 1
    return "".join(output)


def _balanced_end(text: str, start: int, terminators: set[str]) -> int:
    stack: list[str] = []
    pairs = {"(": ")", "[": "]", "{": "}"}
    index = start
    while index < len(text):
        char = text[index]
        if char == '"':
            match = _STRING.match(text, index)
            index = match.end() if match else index + 1
            continue
        if char in pairs:
            stack.append(pairs[char])
        elif stack and char == stack[-1]:
            stack.pop()
        elif not stack and char in terminators:
            return index
        index += 1
    return len(text)


def _redact_m_text(text: str) -> tuple[str, bool]:
    changed = False

    def secret(match: re.Match[str]) -> str:
        nonlocal changed
        changed = True
        return f"{match.group(1)}=<redacted>"

    redacted = _SECRET_RE.sub(secret, text)
    pieces: list[str] = []
    cursor = 0
    for match in _STRING.finditer(redacted):
        pieces.append(redacted[cursor : match.start()])
        raw = match.group(0)
        literal = raw[1:-1].replace('""', '"')
        value = literal
        if "://" in literal or literal.lower().startswith(("file:", "http:", "https:")):
            value, did_change = redact_external_target(literal)
        elif any(marker in literal.lower() for marker in ("password=", "pwd=", "token=", "user id=")):
            value, did_change = redact_connection_string(literal)
        else:
            did_change = False
        if did_change:
            changed = True
        pieces.append('"' + str(value).replace('"', '""') + '"')
        cursor = match.end()
    pieces.append(redacted[cursor:])
    return "".join(pieces), changed


def _extract_strings(data: bytes, *, minimum: int = 16, max_strings: int = 5000) -> list[str]:
    candidates: list[str] = []
    for match in re.finditer(rb"[\x09\x0a\x0d\x20-\x7e]{%d,}" % minimum, data):
        try:
            value = match.group(0).decode("utf-8")
        except UnicodeDecodeError:
            value = match.group(0).decode("latin1", errors="ignore")
        candidates.append(value)
        if len(candidates) >= max_strings:
            return candidates
    pattern = rb"(?:[\x09\x0a\x0d\x20-\x7e]\x00){%d,}" % minimum
    for match in re.finditer(pattern, data):
        candidates.append(match.group(0).decode("utf-16le", errors="ignore"))
        if len(candidates) >= max_strings:
            break
    return candidates


def _query_chunks(text: str) -> list[tuple[str, str]]:
    cleaned = _strip_comments(text)
    matches = list(_QUERY_HEADER.finditer(cleaned))
    chunks: list[tuple[str, str]] = []
    for index, match in enumerate(matches):
        name = _unquote_identifier(match.group("name"))
        start = match.end()
        limit = matches[index + 1].start() if index + 1 < len(matches) else len(cleaned)
        end = _balanced_end(cleaned[:limit], start, {";"})
        expression = cleaned[start:end].strip()
        if expression:
            chunks.append((name, expression))
    if not chunks and re.search(r"\blet\b", cleaned, re.IGNORECASE) and re.search(r"\bin\b", cleaned, re.IGNORECASE):
        chunks.append(("<anonymous>", cleaned.strip()))
    return chunks


def _let_bindings(expression: str) -> list[dict[str, Any]]:
    let_match = re.search(r"\blet\b", expression, re.IGNORECASE)
    if not let_match:
        return []
    in_matches = list(re.finditer(r"\bin\b", expression, re.IGNORECASE))
    if not in_matches:
        return []
    body = expression[let_match.end() : in_matches[-1].start()]
    bindings: list[dict[str, Any]] = []
    cursor = 0
    while cursor < len(body):
        while cursor < len(body) and body[cursor] in " \t\r\n,":
            cursor += 1
        name_match = _IDENTIFIER.match(body, cursor)
        if not name_match:
            break
        name = _unquote_identifier(name_match.group(0))
        cursor = name_match.end()
        while cursor < len(body) and body[cursor].isspace():
            cursor += 1
        if cursor >= len(body) or body[cursor] != "=":
            break
        value_start = cursor + 1
        value_end = _balanced_end(body, value_start, {","})
        value = body[value_start:value_end].strip()
        bindings.append({"name": name, "expression": value[:20_000], "truncated": len(value) > 20_000})
        cursor = value_end + 1
    return bindings


def _source_calls(expression: str) -> list[dict[str, Any]]:
    results: list[dict[str, Any]] = []
    for match in _SOURCE_CALL.finditer(expression):
        name = match.group("name")
        if name not in _M_SOURCE_FUNCTIONS:
            continue
        end = _balanced_end(expression, match.end(), {")"})
        args_text = expression[match.end() : end]
        literals = [item.group(0)[1:-1].replace('""', '"') for item in _STRING.finditer(args_text)][:5]
        redacted_literals: list[str] = []
        changed = False
        for literal in literals:
            if "://" in literal or any(sep in literal for sep in ("\\", "/")):
                value, did_change = redact_external_target(literal)
            else:
                value, did_change = redact_connection_string(literal)
            redacted_literals.append(str(value))
            changed = changed or did_change
        results.append(
            {
                "function": name,
                "literal_arguments": redacted_literals,
                "redacted": changed,
                "source_kind": "derived_fact",
            }
        )
    return results


def parse_m_document(text: str, *, source: str | None = None) -> dict[str, Any]:
    section_match = _SECTION.search(text)
    queries: list[dict[str, Any]] = []
    for name, expression in _query_chunks(text):
        redacted_expression, changed = _redact_m_text(expression)
        bindings = _let_bindings(redacted_expression)
        local_names = {item["name"].casefold() for item in bindings}
        identifiers = [_unquote_identifier(item.group(0)) for item in _IDENTIFIER.finditer(redacted_expression)]
        queries.append(
            {
                "name": name,
                "expression": redacted_expression[:50_000],
                "expression_truncated": len(redacted_expression) > 50_000,
                "redacted": changed,
                "bindings": bindings,
                "identifiers": sorted(set(identifiers)),
                "local_identifiers": sorted(local_names),
                "source_calls": _source_calls(redacted_expression),
                "source": source,
            }
        )
    names = {query["name"].casefold(): query["name"] for query in queries if query["name"] != "<anonymous>"}
    for query in queries:
        local = set(query.get("local_identifiers", []))
        dependencies = []
        for identifier in query.get("identifiers", []):
            normalized = identifier.casefold()
            if normalized in names and normalized != query["name"].casefold() and normalized not in local:
                dependencies.append(names[normalized])
        query["query_dependencies"] = sorted(set(dependencies))
    return {"section": section_match.group("name") if section_match else None, "query_count": len(queries), "queries": queries}


def analyze_power_query(package, parts: list[dict[str, Any]], connections: list[dict[str, Any]]) -> dict[str, Any]:
    candidate_parts: list[dict[str, Any]] = []
    documents: list[dict[str, Any]] = []
    markers = ("datamashup", "mashup", "/customxml/", "/customdata/", "queries", "powerquery")
    for part in parts:
        uri = str(part.get("uri") or part.get("part") or "")
        content_type = str(part.get("content_type") or "")
        lower = f"{uri} {content_type}".lower()
        if not any(marker in lower for marker in markers):
            continue
        candidate = {**part, "analysis": "inventory_only"}
        candidate_parts.append(candidate)
        try:
            data = package.read_part(uri, max_bytes=8 * 1024 * 1024)
        except Exception as exc:
            candidate["error"] = str(exc)
            continue
        texts: list[str] = []
        if uri.lower().endswith(".xml") or "xml" in content_type.lower():
            try:
                root = package.parse_xml(uri)
                combined = "\n".join(item.strip() for item in root.itertext() if item and item.strip())
                if combined:
                    texts.append(combined)
            except Exception:
                texts.extend(_extract_strings(data))
        else:
            texts.extend(_extract_strings(data))
        parsed_count = 0
        for text in texts:
            if not (re.search(r"\blet\b", text, re.IGNORECASE) and re.search(r"\bin\b", text, re.IGNORECASE)):
                continue
            parsed = parse_m_document(text, source=uri)
            if parsed["query_count"]:
                documents.append(parsed)
                parsed_count += parsed["query_count"]
        if parsed_count:
            candidate["analysis"] = "heuristic_m_parsed" if not uri.lower().endswith(".xml") else "m_parsed"
            candidate["query_count"] = parsed_count

    # Some producers retain query fragments in connection commands/descriptions.
    for connection in connections:
        candidates = [connection.get("description")]
        properties = connection.get("properties", {})
        if isinstance(properties, dict):
            db_pr = properties.get("dbPr", {})
            if isinstance(db_pr, dict):
                candidates.append(db_pr.get("command"))
        for text in candidates:
            if not isinstance(text, str):
                continue
            parsed = parse_m_document(text, source=f"connection:{connection.get('id') or connection.get('name')}")
            if parsed["query_count"]:
                documents.append(parsed)

    all_queries = [query for document in documents for query in document.get("queries", [])]
    dependency_edges = [
        {"from": query["name"], "to": dependency}
        for query in all_queries
        for dependency in query.get("query_dependencies", [])
    ]
    source_count = sum(len(query.get("source_calls", [])) for query in all_queries)
    parsed_parts = [item for item in candidate_parts if item.get("query_count")]
    if all_queries:
        state = "partially_parsed" if any(item.get("analysis") == "heuristic_m_parsed" for item in parsed_parts) else "parsed"
    elif candidate_parts or any("power query" in str(item.get("name", "")).lower() for item in connections):
        state = "inventory_only"
    else:
        state = "not_present"
    return {
        "state": state,
        "candidate_parts": candidate_parts,
        "documents": documents,
        "queries": all_queries,
        "query_dependencies": dependency_edges,
        "statistics": {
            "candidate_part_count": len(candidate_parts),
            "document_count": len(documents),
            "query_count": len(all_queries),
            "source_call_count": source_count,
        },
        "execution": "not_executed",
    }


def analyze_data_model(package, parts: list[dict[str, Any]]) -> dict[str, Any]:
    candidates: list[dict[str, Any]] = []
    relationships: list[dict[str, Any]] = []
    tables: set[str] = set()
    for part in parts:
        uri = str(part.get("uri") or "")
        content_type = str(part.get("content_type") or "")
        lower = f"{uri} {content_type}".lower()
        if not any(marker in lower for marker in ("/model/", "datamodel", "powerpivot", "model+data", "item.data")):
            continue
        record = {**part, "analysis": "inventory_only"}
        candidates.append(record)
        if not (uri.lower().endswith(".xml") or "xml" in content_type.lower()):
            continue
        try:
            root = package.parse_xml(uri)
        except Exception as exc:
            record["error"] = str(exc)
            continue
        parsed = 0
        for element in root.iter():
            name = local_name(element.tag).casefold()
            attrs = {key.casefold(): value for key, value in element.attrib.items()}
            if name in {"table", "entity", "entitytype"}:
                table_name = attrs.get("name") or attrs.get("tablename")
                if table_name:
                    tables.add(table_name)
            if "relationship" not in name and name not in {"association", "reference"}:
                continue
            from_table = attrs.get("fromtable") or attrs.get("table1") or attrs.get("from")
            to_table = attrs.get("totable") or attrs.get("table2") or attrs.get("to")
            if from_table or to_table:
                relationships.append(
                    {
                        "from_table": from_table,
                        "from_column": attrs.get("fromcolumn") or attrs.get("column1"),
                        "to_table": to_table,
                        "to_column": attrs.get("tocolumn") or attrs.get("column2"),
                        "active": attrs.get("active") or attrs.get("isactive"),
                        "cross_filter_direction": attrs.get("crossfilterdirection"),
                        "part": uri,
                        "attributes": dict(element.attrib),
                    }
                )
                parsed += 1
        if parsed:
            record["analysis"] = "relationships_parsed"
            record["relationship_count"] = parsed
    state = "partially_parsed" if relationships else "inventory_only" if candidates else "not_present"
    return {
        "state": state,
        "candidate_parts": candidates,
        "tables": sorted(tables),
        "relationships": relationships,
        "statistics": {
            "candidate_part_count": len(candidates),
            "table_count": len(tables),
            "relationship_count": len(relationships),
        },
        "execution": "not_executed",
    }
