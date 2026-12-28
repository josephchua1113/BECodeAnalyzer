#!/usr/bin/env python3
"""
Java data object analyzer for self-hosted Bitbucket (Server / Data Center).

For every repository in PROJECTS it checks out the master branch, reads the Java
source, saves a small index, deletes the checkout and moves to the next one.
When all repositories are done, the indexes are linked together and written to
one Excel workbook plus a JSON file with the same data.

It only reads. Nothing is pushed or changed in Bitbucket, and the only server it
contacts is BITBUCKET_URL (and the clone address that server returns).

Setup:  Python 3.10+, git 2.31+
        python -m pip install tree-sitter tree-sitter-java openpyxl
Run:    python object_analyzer.py
"""

# =============================================================================
# CONFIGURATION
# =============================================================================

BITBUCKET_URL = "https://bitbucket.example.com"   # base address, no /projects/...
BITBUCKET_TOKEN = "PUT-YOUR-TOKEN-HERE"           # HTTP access token, read permission

OUTPUT_FILE = "data_objects.xlsx"                 # a .json copy is saved beside it
WORKING_FOLDER = "work"                           # temporary checkouts go here

PARALLEL_REPOS = 4                                # repositories processed at once

# "PROJ"       scans every repository in the project
# "PROJ/repo"  scans only that repository
PROJECTS = [
    "PROJ",
    # "OTHER/some-repo",
]

BRANCH = "master"

# --- Which objects are listed ------------------------------------------------
# Every class, record, enum and interface inside a folder with one of these names,
# at any level (model/customer/Address.java counts). Upper or lower case is ignored.
DATA_FOLDERS = ["model"]

# True also lists classes and records outside those folders that match a rule below.
INCLUDE_OBJECTS_OUTSIDE_FOLDERS = False

# --- Rules for objects outside the folders -----------------------------------
DATA_ANNOTATIONS = ["Entity", "Embeddable", "Document"]
DATA_NAME_ENDINGS = ["DTO", "Dto", "VO", "Vo", "Request", "Response", "Model"]
# Classes that implement or extend a type whose name ends like this (Model,
# ApiDataModel, ServiceModel), directly or through a parent class or interface:
DATA_PARENT_ENDINGS = ["Model"]
INCLUDE_RECORDS = True
INCLUDE_FIELD_AND_ACCESSOR_CLASSES = True         # only fields + getters/setters

# --- Compare tab -------------------------------------------------------------
COMPARE_MORE_THAN_FIELDS = 5     # lists every two objects that share more fields than this
MAX_COMPARE_ROWS = 500_000       # if there are more, those sharing the most fields are kept

# --- When objects are highlighted as a group in the Objects tab --------------
# The same name, or similar fields:
SIMILARITY_PERCENT = 70     # shared field names / all field names of both objects
MIN_SHARED_FIELDS = 3       # fewer shared fields than this is not flagged
LARGE_OBJECT_FIELDS = 30    # objects with at least this many fields are reported

# --- What to leave out -------------------------------------------------------
SKIP_TESTS = True
SKIP_GENERATED = True       # not used inside DATA_FOLDERS: generated objects there are read
# Classes from these packages are not listed when their source is not found.
IGNORED_LIBRARY_PACKAGES = ["java", "javax", "jakarta", "org.springframework"]

# --- Reading files -----------------------------------------------------------
LEGACY_ENCODING = "cp1252"  # for files that are not UTF-8 or UTF-16, for example
                            # "shift_jis", "gbk" or "cp1251"

# --- Connection --------------------------------------------------------------
CA_BUNDLE = ""              # path to a .pem file if Bitbucket uses an internal CA
GIT_TIMEOUT_MINUTES = 60    # per git command

# =============================================================================
# END OF CONFIGURATION
# =============================================================================

import codecs
import collections
import gzip
import heapq
import json
import math
import multiprocessing
import os
import platform
import re
import shutil
import ssl
import stat
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

try:
    import tree_sitter_java
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from tree_sitter import Language, Parser
except ImportError as error:
    broken = not isinstance(error, ModuleNotFoundError) or "." in (error.name or "")
    sys.exit(
        f"Cannot load a required package: {error}\n\n"
        + ("The package is installed, but its compiled part does not work with this Python.\n"
           "This happens when it was installed by another Python version or copied from another\n"
           "computer. Reinstall it with the same Python that runs this file:\n"
           if broken else "Install the packages with the same Python that runs this file:\n")
        + f'\n  "{sys.executable}" -m pip install --force-reinstall --no-cache-dir '
          "--only-binary :all: tree-sitter tree-sitter-java openpyxl\n\n"
        + f"Python {sys.version.split()[0]}, {platform.system()} {platform.machine()}, "
          f"{sys.maxsize.bit_length() + 1}-bit")

NOT_FOUND = "-"


class AnalyzerError(Exception):
    """An expected problem with a message that is fit to show the user."""


_print_lock = threading.Lock()


def log(message):
    with _print_lock:
        print(f"{datetime.now():%H:%M:%S}  {message}", flush=True)


# =============================================================================
# 1. BITBUCKET: find the repositories
# =============================================================================

class _NoRedirect(urllib.request.HTTPRedirectHandler):
    """Never follow redirects, so the token cannot be sent to another server."""

    def redirect_request(self, *args, **kwargs):
        return None


class Bitbucket:
    def __init__(self):
        self.base = BITBUCKET_URL.rstrip("/")
        context = ssl.create_default_context(cafile=CA_BUNDLE or None)
        self.opener = urllib.request.build_opener(
            _NoRedirect, urllib.request.HTTPSHandler(context=context))

    def get(self, path, **query):
        url = f"{self.base}/rest/api/1.0{path}"
        if query:
            url += "?" + urllib.parse.urlencode(query)
        request = urllib.request.Request(url, headers={
            "Authorization": f"Bearer {BITBUCKET_TOKEN}",
            "Accept": "application/json"})
        for attempt in range(4):
            try:
                with self.opener.open(request, timeout=60) as response:
                    return json.load(response)
            except urllib.error.HTTPError as error:
                if error.code in (429, 500, 502, 503, 504) and attempt < 3:
                    time.sleep(2 ** (attempt + 1))
                    continue
                reasons = {401: "token was rejected", 403: "token has no access",
                           404: "not found, or token has no access"}
                reason = reasons.get(error.code, error.reason)
                if 300 <= error.code < 400:
                    reason = f"redirected to {error.headers.get('Location')}; check BITBUCKET_URL"
                raise AnalyzerError(f"Bitbucket HTTP {error.code}: {reason}") from None
            except json.JSONDecodeError:
                raise AnalyzerError("Bitbucket did not answer with JSON; check BITBUCKET_URL") from None
            except OSError as error:
                if attempt < 3:
                    time.sleep(2 ** (attempt + 1))
                    continue
                raise AnalyzerError(f"Cannot reach Bitbucket: {error}") from None

    def repositories(self, entry):
        """All repositories for one PROJECTS entry."""
        project, _, slug = entry.strip().strip("/").partition("/")
        path = f"/projects/{urllib.parse.quote(project, safe='~')}/repos"
        if slug:
            return [self._repository(self.get(f"{path}/{urllib.parse.quote(slug)}"))]
        found, start = [], 0
        while True:
            page = self.get(path, start=start, limit=100)
            found += [self._repository(item) for item in page["values"]]
            if page.get("isLastPage", True):
                return found
            start = page["nextPageStart"]

    @staticmethod
    def _repository(item):
        links = item.get("links", {})
        clone = [link["href"] for link in links.get("clone", [])
                 if link["href"].startswith(("http://", "https://"))]
        browse = [link["href"] for link in links.get("self", [])]
        key = item["project"]["key"]
        return {"id": f"{key}/{item['slug']}", "project": key, "slug": item["slug"],
                "clone": clone[0] if clone else None,
                "browse": browse[0] if browse else None}


# =============================================================================
# 2. GIT: check out and delete
# =============================================================================

def git_environment(clone_url):
    """Pass the token through the environment, so it is not visible in the
    process list and is not written to the checkout's config."""
    parts = urllib.parse.urlsplit(clone_url)
    settings = [
        (f"http.{parts.scheme}://{parts.netloc}/.extraHeader",
         f"Authorization: Bearer {BITBUCKET_TOKEN}"),
        ("credential.helper", ""),
        ("core.longpaths", "true"),
        ("core.symlinks", "false"),
        ("core.autocrlf", "false"),
    ]
    if CA_BUNDLE:
        settings.append(("http.sslCAInfo", str(Path(CA_BUNDLE).resolve())))
    env = dict(os.environ, GIT_TERMINAL_PROMPT="0", GCM_INTERACTIVE="never",
               GIT_LFS_SKIP_SMUDGE="1", LC_ALL="C")
    offset = int(env.get("GIT_CONFIG_COUNT") or 0)
    for index, (key, value) in enumerate(settings, offset):
        env[f"GIT_CONFIG_KEY_{index}"] = key
        env[f"GIT_CONFIG_VALUE_{index}"] = value
    env["GIT_CONFIG_COUNT"] = str(offset + len(settings))
    return env


def git(arguments, env):
    try:
        done = subprocess.run(["git", *arguments], env=env, stdin=subprocess.DEVNULL,
                              capture_output=True, timeout=GIT_TIMEOUT_MINUTES * 60)
    except subprocess.TimeoutExpired:
        raise AnalyzerError(f"git took longer than {GIT_TIMEOUT_MINUTES} minutes") from None
    if done.returncode:
        text = done.stderr.decode("utf-8", "replace").replace(BITBUCKET_TOKEN, "***")
        lines = [line.strip() for line in text.splitlines()
                 if line.strip() and not line.startswith("Cloning into")]
        raise AnalyzerError("git: " + (" | ".join(lines[-3:]) or f"exit code {done.returncode}"))
    return done.stdout


def check_out(repo, folder):
    """Check out the Java files of BRANCH. Returns (commit, java file paths)."""
    if not repo["clone"]:
        raise AnalyzerError("Bitbucket returned no HTTP clone address for this repository")
    env = git_environment(repo["clone"])
    git(["clone", "--quiet", "--depth", "1", "--single-branch", "--no-tags", "--no-checkout",
         "--branch", BRANCH, "--", repo["clone"], str(folder)], env)
    commit = git(["-C", str(folder), "rev-parse", "HEAD"], env).decode().strip()
    java_files = []
    for entry in git(["-C", str(folder), "ls-tree", "-r", "-z", "HEAD"], env).split(b"\0"):
        meta, _, path = entry.partition(b"\t")
        if meta.startswith(b"100") and path.endswith(b".java"):   # regular files only
            java_files.append(path.decode("utf-8", "surrogateescape"))
    if java_files:
        git(["-C", str(folder), "checkout", "--quiet", "HEAD", "--", "*.java"], env)
    return commit, java_files


def delete_folder(folder):
    """Delete a folder, including the read-only files git creates on Windows."""
    def make_writable_and_retry(function, path, _):
        os.chmod(path, stat.S_IWRITE)
        function(path)

    option = "onexc" if sys.version_info >= (3, 12) else "onerror"
    for attempt in range(5):
        if not os.path.lexists(folder):
            return True
        try:
            shutil.rmtree(folder, **{option: make_writable_and_retry})
            return True
        except OSError:
            time.sleep(1 + attempt)
    return not os.path.lexists(folder)


# =============================================================================
# 3. JAVA: read one repository into an index
# =============================================================================

TYPE_DECLARATIONS = {
    "class_declaration": "class", "record_declaration": "record",
    "interface_declaration": "interface", "enum_declaration": "enum",
    "annotation_type_declaration": "annotation"}

# What a type is being used as, by the syntax node that has it as its "type".
USED_AS = {
    "method_declaration": "Return type",
    "annotation_type_element_declaration": "Return type",
    "field_declaration": "Field", "constant_declaration": "Field",
    "formal_parameter": "Parameter", "spread_parameter": "Parameter",
    "local_variable_declaration": "Local variable",
    "enhanced_for_statement": "Local variable", "resource": "Local variable",
    "object_creation_expression": "Created with new",
    "array_creation_expression": "Array created",
    "cast_expression": "Cast"}

# Nodes where every type inside is used the same way.
USED_AS_INSIDE = {
    "superclass": "Extends", "super_interfaces": "Implements",
    "extends_interfaces": "Extends", "permits": "Permits",
    "instanceof_expression": "instanceof", "type_pattern": "Pattern",
    "record_pattern": "Pattern", "class_literal": "Class literal",
    "catch_type": "Catch", "throws": "Throws", "type_bound": "Type bound",
    "method_reference": "Method reference"}

LOMBOK_ACCESSORS = {"Data", "Value", "Getter", "Setter"}
OBJECT_METHODS = {"equals", "hashCode", "toString", "canEqual"}
TEST_IMPORT = re.compile(r"(org\.junit|junit\.framework|org\.testng)(\.|$)")


def text_of(node):
    return node.text.decode("utf-8", "replace")


def one_line(node):
    return " ".join(text_of(node).split())


def type_text(node):
    """A type as written, without comments and with [] closed up."""
    text = re.sub(r"/\*.*?\*/|//[^\n]*", " ", text_of(node), flags=re.S)
    return re.sub(r"\s*\[\s*\]", "[]", " ".join(text.split()))


def decode_source(raw):
    """File content as UTF-8 with plain line ends, which is what the parser needs."""
    if raw.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        text = raw.decode("utf-16", "replace")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode(LEGACY_ENCODING, "replace")
    text = text.replace("\r\n", "\n").replace("\r", "\n").rstrip("\x1a")

    def letter(match):                 # Java allows \u0061 in names; quotes etc. stay as written
        character = chr(int(match.group(2), 16))
        return match.group(1) + character if character.isalnum() else match.group()

    text = re.sub(r"(?<!\\)((?:\\\\)*)\\u+([0-9a-fA-F]{4})", letter, text)
    return text.encode("utf-8", "replace")


def line_of(node):
    return node.start_point[0] + 1


def children(node, *types):
    return [child for child in node.named_children if child.type in types]


def is_test_path(path):
    parts = path.lower().split("/")[:-1]
    for index, part in enumerate(parts[:-1]):
        if part == "src":
            if parts[index + 1] == "main":
                return False
            if "test" in parts[index + 1]:
                return True
    return "test" in parts or "tests" in parts


def is_generated_path(path):
    parts = path.lower().split("/")[:-1]
    if any(part.startswith("generated") for part in parts):
        return True
    outside_source = parts[:parts.index("src")] if "src" in parts else parts[:1]
    return "target" in outside_source or "build" in outside_source


def is_data_folder(parts):
    """The matching DATA_FOLDERS name if one of these folder names is in the list."""
    names = {part.lower() for part in parts}
    return next((name for name in DATA_FOLDERS if name.lower() in names), None)


def modifiers_of(node):
    """(keywords, [(annotation name, annotation text)])"""
    keywords, annotations = [], []
    for block in children(node, "modifiers"):
        for child in block.children:
            if child.type in ("marker_annotation", "annotation"):
                name = text_of(child.child_by_field_name("name"))
                annotations.append((name, one_line(child)))
            elif not child.is_extra:
                keywords.append(text_of(child))
    return keywords, annotations


def type_parameters_of(node):
    block = node.child_by_field_name("type_parameters")
    if block is None:
        block = next(iter(children(node, "type_parameters")), None)
    if block is None:
        return []
    names = []
    for parameter in children(block, "type_parameter"):
        name = children(parameter, "type_identifier", "identifier")
        if name:
            names.append(text_of(name[0]))
    return names


def field_record(name, type_text, node, keywords, annotations):
    return {"name": name, "type": type_text, "line": line_of(node), "mods": keywords,
            "ann": [text for _, text in annotations]}


def read_fields(declaration, body):
    fields = []
    if declaration.type == "record_declaration":
        parameters = declaration.child_by_field_name("parameters")
        for item in children(parameters, "formal_parameter", "spread_parameter"):
            keywords, annotations = modifiers_of(item)
            name = item.child_by_field_name("name")
            type_node = item.child_by_field_name("type")
            suffix = ""
            if item.type == "spread_parameter":
                name = children(item, "variable_declarator")[0].child_by_field_name("name")
                type_node = next(c for c in item.named_children if c.type != "modifiers")
                suffix = "..."
            fields.append(field_record(text_of(name), type_text(type_node) + suffix, item,
                                       ["component", *keywords], annotations))
    declarations = children(body, "field_declaration", "constant_declaration")
    for constant in children(body, "enum_constant"):
        fields.append(field_record(text_of(constant.child_by_field_name("name")),
                                   text_of(declaration.child_by_field_name("name")), constant,
                                   ["static", "enum constant"], modifiers_of(constant)[1]))
    for block in children(body, "enum_body_declarations"):
        declarations += children(block, "field_declaration")
    for item in declarations:
        keywords, annotations = modifiers_of(item)
        if item.type == "constant_declaration" and "static" not in keywords:
            keywords.append("static")              # always the case in an interface
        declared_type = type_text(item.child_by_field_name("type"))
        for declarator in item.children_by_field_name("declarator"):
            dimensions = declarator.child_by_field_name("dimensions")
            fields.append(field_record(
                text_of(declarator.child_by_field_name("name")),
                declared_type + (type_text(dimensions) if dimensions else ""),
                declarator, keywords, annotations))
    # JPA, JAXB and Jackson also accept these annotations on the getter or setter.
    accessors = {}
    for method in children(body, "method_declaration"):
        count = len(children(method.child_by_field_name("parameters"), "formal_parameter", "spread_parameter"))
        accessors[text_of(method.child_by_field_name("name")), count] = [
            text for name, text in modifiers_of(method)[1] if name != "Override"]
    for field in fields:
        if "static" not in field["mods"]:
            for name in sorted(bean_methods(field["name"])):
                place, count = ("setter", 1) if name.startswith("set") else ("getter", 0)
                if not name.startswith("with"):
                    field["ann"] = field["ann"] + [
                        f"{text} (on {place})" for text in accessors.get((name, count), [])]
    return fields


def bean_methods(field_name):
    """Method names that read or write a field by the JavaBean / Lombok conventions."""
    stems = {field_name, field_name[:1].upper() + field_name[1:]}
    if re.match(r"is[A-Z]", field_name):
        stems.add(field_name[2:])
    return {prefix + stem for prefix in ("get", "is", "set", "with") for stem in stems}


def accessor_names(field_name):
    """The above, plus the field itself and record or builder style methods."""
    return {field_name} | bean_methods(field_name)


def only_fields_and_accessors(body, fields, annotations):
    """True for a class that has instance fields and no behavior besides accessors."""
    instance = [field for field in fields if "static" not in field["mods"]]
    if not instance:
        return False
    readers, writers = set(), set()
    for field in instance:
        for name in bean_methods(field["name"]):
            if name.startswith(("get", "is")):
                readers.add(name)
            elif name.startswith("set"):
                writers.add(name)
    has_accessor = any(name.split(".")[-1] in LOMBOK_ACCESSORS for name, _ in annotations)
    has_accessor |= any("private" not in field["mods"] for field in instance)
    has_accessor |= any(re.match(r"@(lombok\.)?(Getter|Setter)\b", text)
                        for field in instance for text in field["ann"])
    for method in children(body, "method_declaration"):
        name = text_of(method.child_by_field_name("name"))
        count = len(children(method.child_by_field_name("parameters"),
                             "formal_parameter", "spread_parameter"))
        if (name in readers and count == 0) or (name in writers and count == 1):
            has_accessor = True
        elif name not in OBJECT_METHODS:
            return False
    return has_accessor


def matched_rules(kind, name, body, fields, annotations, imports):
    """(kind label, rules that matched); no rules means it is not a data object."""
    if kind not in ("class", "record"):
        return None, []
    labels, rules = [], []
    for annotation, _ in annotations:
        simple = annotation.split(".")[-1]
        if simple in DATA_ANNOTATIONS:
            labels.append(simple)
            origin = annotation if "." in annotation else imports.get(simple)
            rules.append(f"@{simple}" + (f" ({origin})" if origin else ""))
    if kind == "record" and INCLUDE_RECORDS:
        rules.append("Java record")
    ending = next((e for e in DATA_NAME_ENDINGS if name.endswith(e)), None)
    if ending:
        labels.append(ending.upper() if len(ending) <= 3 else ending)
        rules.append(f"Name ends with {ending}")
    if kind == "record":
        labels.append("Record")
    elif INCLUDE_FIELD_AND_ACCESSOR_CLASSES and only_fields_and_accessors(body, fields, annotations):
        labels.append("Fields and accessors")
        rules.append("Only fields and getters/setters")
    return (labels[0] if labels else None), rules


def bare_type_name(node):
    """The dotted name of a type without generics, arrays or annotations."""
    if node.type == "type_identifier":
        return text_of(node)
    if node.type == "scoped_type_identifier":
        return ".".join(filter(None, (bare_type_name(c) for c in node.named_children)))
    if node.type in ("generic_type", "annotated_type", "array_type"):
        for child in node.named_children:
            name = bare_type_name(child)
            if name:
                return name
    return ""


def dotted_expression(node):
    """'a.b.C' if the expression is only names and dots, else None."""
    if node.type == "identifier":
        return text_of(node)
    if node.type == "field_access":
        left = dotted_expression(node.child_by_field_name("object"))
        right = node.child_by_field_name("field")
        if left and right is not None and right.type == "identifier":
            return f"{left}.{text_of(right)}"
    return None


# Where the walk currently is. "place" is (label, line, is_function).
Context = collections.namedtuple("Context", "scope owner place used_as written type_vars")


def read_java_file(source, tree):
    """Everything the linking step needs from one file."""
    root = tree.root_node
    package, imports, static_imports, wildcards = "", {}, {}, []
    for node in root.named_children:
        if node.type == "package_declaration":
            package = "".join(text_of(children(node, "scoped_identifier", "identifier")[0]).split())
        elif node.type == "import_declaration":
            names = children(node, "scoped_identifier", "identifier")
            if not names:
                continue
            name = "".join(text_of(names[0]).split())
            if children(node, "asterisk"):
                wildcards.append(name)     # a static one also brings in nested classes
            elif any(child.type == "static" for child in node.children):
                static_imports[name.split(".")[-1]] = name      # a class, method or constant
            else:
                imports[name.split(".")[-1]] = name

    types, references, variables, members = [], [], set(), set()

    def add_reference(name, node, context, is_expression=False):
        if name.split(".")[0] in context.type_vars:
            return
        references.append((name, context.scope, context.owner, *context.place,
                           context.used_as, context.written, line_of(node), is_expression))

    def add_expression(node, context, used_as, written=""):
        """Record 'Name.something' and return True if the node is only names and dots."""
        name = dotted_expression(node) if node is not None else None
        if not name:
            return False
        members.update(name.split(".")[1:])
        add_reference(name, node, context._replace(used_as=used_as, written=written), True)
        return True

    start = Context(package, "", ("", 0, False), "Referenced", "", frozenset())
    stack = [(root, start)]
    while stack:                       # a loop, because generated-style code can nest deeply
        node, context = stack.pop()
        kind, handled = node.type, None

        if kind in ("import_declaration", "package_declaration", "line_comment", "block_comment"):
            continue

        if kind in ("type_identifier", "scoped_type_identifier"):
            add_reference(bare_type_name(node), node, context)
            continue

        if kind in TYPE_DECLARATIONS:
            name = text_of(node.child_by_field_name("name"))
            type_vars = type_parameters_of(node)
            full_name = f"{context.scope}.{name}" if context.scope else name
            owner = f"{context.owner}.{name}" if context.owner else name
            body = node.child_by_field_name("body")
            keywords, annotations = modifiers_of(node)
            fields = read_fields(node, body)
            label, rules = matched_rules(TYPE_DECLARATIONS[kind], name, body, fields,
                                         annotations, imports)
            parent = node.child_by_field_name("superclass")
            parent = parent.named_children[-1] if parent is not None and parent.named_children else None
            arguments = []
            if parent is not None and parent.type == "generic_type":
                arguments = [one_line(a) for block in children(parent, "type_arguments")
                             for a in block.named_children]
            interfaces = node.child_by_field_name("interfaces")
            listed = interfaces or next(iter(children(node, "extends_interfaces")), None)
            interface_names = [bare_type_name(item) for block in (children(listed, "type_list") if listed else [])
                               for item in block.named_children]
            types.append({
                "fqn": full_name, "name": owner, "java": TYPE_DECLARATIONS[kind], "scope": context.scope,
                "line": line_of(node.child_by_field_name("name")), "label": label, "rules": rules,
                "extends": bare_type_name(parent) if parent is not None else "",
                "extends_text": one_line(parent) if parent is not None else "",
                "extends_args": arguments, "interfaces": [name for name in interface_names if name], "type_vars": type_vars,
                "implements": one_line(listed).partition(" ")[2] if listed else "",
                "ann": [text for _, text in annotations], "fields": fields,
                "nested": bool(context.owner)})
            context = Context(full_name, owner, ("", line_of(node), False), "Referenced", "",
                              context.type_vars | set(type_vars))

        elif kind in ("method_declaration", "constructor_declaration",
                      "compact_constructor_declaration", "static_initializer"):
            # Methods of an anonymous class are reported under the method that holds it.
            if not context.place[2]:
                name = node.child_by_field_name("name")
                label = text_of(name) if name is not None else "static block"
                context = context._replace(
                    place=(label, line_of(name if name is not None else node), True))
            variables_here = type_parameters_of(node)
            if variables_here:
                context = context._replace(type_vars=context.type_vars | set(variables_here))

        elif kind in ("field_declaration", "constant_declaration") and not context.place[2]:
            names = [text_of(d.child_by_field_name("name"))
                     for d in node.children_by_field_name("declarator")]
            context = context._replace(place=(", ".join(names), line_of(node), False))

        elif kind == "method_invocation":
            members.add(text_of(node.child_by_field_name("name")))
            target = node.child_by_field_name("object")
            if add_expression(target, context, "Static call"):
                handled = target
        elif kind == "field_access":
            members.add(text_of(node.child_by_field_name("field")))
            if add_expression(node, context, "Static access"):
                continue
        elif kind == "method_reference":
            members.add(text_of(node.children[-1]))
            if add_expression(node.named_children[0], context, "Method reference", one_line(node)[:200]):
                continue
        elif kind == "record_pattern":
            first = node.named_children[0]
            if first.type == "identifier":
                add_reference(text_of(first), first, context._replace(used_as="Pattern", written=""))
        elif kind in ("variable_declarator", "formal_parameter", "catch_formal_parameter",
                      "enhanced_for_statement", "resource", "instanceof_expression"):
            name = node.child_by_field_name("name")
            if name is not None:
                variables.add(text_of(name))
        elif kind == "lambda_expression":
            parameters = node.child_by_field_name("parameters")
            if parameters is not None and parameters.type == "identifier":
                variables.add(text_of(parameters))
        elif kind in ("inferred_parameters", "type_pattern"):
            variables.update(text_of(c) for c in children(node, "identifier"))

        inside = USED_AS_INSIDE.get(kind)
        used_as = USED_AS.get(kind)
        type_node = node.child_by_field_name("type") if used_as else None
        plain = context._replace(used_as="Referenced", written="") if context.written else context
        # Local types are scoped to their method, so equal names do not collide.
        if kind in ("block", "constructor_body") and context.place[2]:
            marker = f"{context.place[0]}()@{context.place[1]}"
            if not plain.scope.endswith(marker):
                plain = plain._replace(scope=f"{plain.scope}.{marker}")

        for child in node.named_children:
            if child == handled:
                continue
            if inside and child.type != "type_list":
                child_context = context._replace(used_as=inside, written=one_line(child)[:200])
            elif used_as and (child == type_node or (kind == "spread_parameter"
                                                     and child.type != "modifiers")):
                child_context = context._replace(used_as=used_as, written=one_line(child)[:200])
            elif inside:                       # "implements A, B": one entry each
                child_context = context._replace(used_as=inside, written="")
            elif kind == "type_list":
                child_context = context._replace(written=one_line(child)[:200])
            elif kind in ("generic_type", "type_arguments", "array_type", "wildcard",
                          "annotated_type"):
                child_context = context        # still inside the same written type
            else:
                child_context = plain
            stack.append((child, child_context))

    # A name that is also a variable in this file cannot be proven to be a class.
    references = [r for r in references
                  if not (r[-1] and r[0].split(".")[0] in variables)]
    # Record components are fields of the record.
    records = {t["fqn"] for t in types if t["java"] == "record"}
    for index, reference in enumerate(references):
        if reference[6] == "Parameter" and reference[1] in records and not reference[5]:
            references[index] = (*reference[:6], "Field", *reference[7:])
    # Same object, same function, same use: one entry with a count.
    merged = {}
    for reference in references:
        key = (*reference[:8], reference[9])
        first, count = merged.get(key, (reference[8], 0))
        merged[key] = (min(first, reference[8]), count + 1)
    for item in types:
        if item["fields"]:
            wanted = {name for field in item["fields"] for name in accessor_names(field["name"])}
            item["own_members"] = sorted(wanted & members)
    return {"package": package, "imports": imports,
            "static_imports": static_imports, "wildcards": wildcards}, types, \
        [(*key, *value) for key, value in merged.items()], members


def index_checkout(folder, list_file, index_file):
    """Runs in its own process: one crash or memory problem costs one repository."""
    parser = Parser(Language(tree_sitter_java.language()))
    paths = json.loads(Path(list_file).read_text())
    files, member_files = [], collections.Counter()
    stats = {"java_files": len(paths), "scanned": 0, "tests_skipped": 0, "generated_skipped": 0,
             "syntax_errors": [], "unreadable": []}
    for path in paths:
        shown = path.encode("utf-8", "surrogateescape").decode("utf-8", "replace")
        if SKIP_TESTS and is_test_path(path):
            stats["tests_skipped"] += 1
            continue
        data_folder = is_data_folder(shown.split("/")[:-1])
        if SKIP_GENERATED and not data_folder and is_generated_path(path):
            stats["generated_skipped"] += 1
            continue
        try:
            source = decode_source((Path(folder) / path).read_bytes())
        except OSError as error:
            stats["unreadable"].append(f"{shown} ({error.strerror})")
            continue
        tree = parser.parse(source)
        try:
            context, types, references, members = read_java_file(source, tree)
        except (AttributeError, IndexError, StopIteration, TypeError):
            if not tree.root_node.has_error:
                raise
            stats["unreadable"].append(f"{shown} (syntax not understood)")
            continue
        imported = [*context["imports"].values(), *context["static_imports"].values(),
                    *context["wildcards"]]
        if SKIP_TESTS and any(TEST_IMPORT.match(name) for name in imported):
            stats["tests_skipped"] += 1
            continue
        if SKIP_GENERATED and not data_folder and any(re.match(r"@([\w.]+\.)?Generated\b", text)
                                  for item in types if not item["nested"] for text in item["ann"]):
            stats["generated_skipped"] += 1
            continue
        stats["scanned"] += 1
        if tree.root_node.has_error:
            stats["syntax_errors"].append(shown)
        member_files.update(members)
        folder_path = shown.rpartition("/")[0]
        package_path = context["package"].replace(".", "/")
        context["root"] = folder_path.removesuffix(package_path) if package_path else folder_path
        context["broken"] = tree.root_node.has_error
        context["folder"] = data_folder
        files.append({"path": shown, **context, "types": types, "references": references})
    with gzip.open(index_file, "wt", encoding="utf-8") as stream:
        # Two lines, so linking can load the types without the larger references.
        references = [item.pop("references") for item in files]
        stream.write(json.dumps({"stats": stats, "files": files, "members": member_files}) + "\n")
        stream.write(json.dumps(references) + "\n")


# =============================================================================
# 4. QUEUE: check out, index, delete, next
# =============================================================================

def process_repository(repo, number, run_folder, stop):
    checkout = run_folder / f"checkout-{number}"
    list_file = run_folder / f"files-{number}.json"
    index_file = run_folder / f"index-{number}.gz"
    result = {"repo": repo["id"], "browse": repo["browse"], "status": "Failed", "commit": "",
              "detail": "", "index": None, "seconds": 0, "stats": {}}
    if stop.is_set():
        result["detail"] = "Stopped before it started"
        return result
    began = time.time()
    try:
        result["commit"], java_files = check_out(repo, checkout)
        list_file.write_text(json.dumps(java_files))
        worker = multiprocessing.get_context("spawn").Process(
            target=index_checkout, args=(str(checkout), str(list_file), str(index_file)))
        worker.start()
        while worker.is_alive():
            worker.join(1)
            if stop.is_set():
                worker.terminate()
        if worker.exitcode:
            raise AnalyzerError(f"Reading the Java code stopped with exit code {worker.exitcode}; "
                                "see the messages above")
        result["status"], result["index"] = "Scanned", index_file
        if not java_files:
            result["detail"] = "No Java files"
    except AnalyzerError as error:
        result["detail"] = str(error)
    except Exception as error:            # one repository must not stop the queue
        result["detail"] = f"{type(error).__name__}: {error}"
    finally:
        if not delete_folder(checkout):
            result["detail"] = f"{result['detail']} Could not delete {checkout}".strip()
        list_file.unlink(missing_ok=True)
        result["seconds"] = round(time.time() - began, 1)
    return result


def process_all(repos, run_folder):
    results, stop = [], threading.Event()
    pool = ThreadPoolExecutor(max_workers=PARALLEL_REPOS)
    futures = [pool.submit(process_repository, repo, number, run_folder, stop)
               for number, repo in enumerate(repos)]
    try:
        for done, future in enumerate(as_completed(futures), 1):
            result = future.result()
            results.append(result)
            log(f"[{done}/{len(repos)}] {result['repo']}: {result['status']} "
                f"in {result['seconds']}s. {result['detail']}".rstrip())
    except KeyboardInterrupt:
        log("Stopping...")
        stop.set()
        pool.shutdown(wait=True, cancel_futures=True)
        raise
    pool.shutdown()
    return sorted(results, key=lambda item: item["repo"])


# =============================================================================
# 5. LINK: match names to classes across all repositories
# =============================================================================

class JavaType:
    """One class, record, interface or enum found in source."""
    __slots__ = ("data", "file", "repo", "browse", "commit", "fqn", "functions", "elsewhere",
                 "ambiguous", "fields", "chain", "group", "similar", "found_by",
                 "notes")

    def __init__(self, data, file, result):
        self.data, self.file, self.fqn = data, file, data["fqn"]
        self.repo, self.browse, self.commit = result["repo"], result["browse"], result["commit"]
        self.functions, self.elsewhere, self.ambiguous = set(), set(), set()
        self.fields = self.chain = self.group = None
        self.similar = 0
        self.notes = []                # why the list of fields may be incomplete
        self.found_by = ""             # why it is listed; empty means it is not

    name = property(lambda self: self.data["name"])
    is_data_object = property(lambda self: bool(self.found_by))
    kind = property(lambda self: self.data["label"] or self.data["java"].capitalize())
    folder = property(lambda self: self.file["path"].rpartition("/")[0])
    location = property(lambda self: f"{self.file['path']}:{self.data['line']}")

    @property
    def link(self):
        return source_link(self.browse, self.commit, self.file["path"], self.data["line"])


def source_link(browse, commit, path, line):
    if not browse:
        return None
    return f"{browse}/{urllib.parse.quote(path)}?at={commit}#{line}"


class Linker:
    """Finds the class a name refers to, following Java's own lookup order."""

    def __init__(self, results):
        self.types = collections.defaultdict(list)
        self.members = collections.Counter()
        self.cache = {}
        for result in results:
            if not result["index"]:
                continue
            with gzip.open(result["index"], "rt", encoding="utf-8") as stream:
                index = json.loads(stream.readline())
            result["stats"] = index["stats"]
            self.members.update(index["members"])
            for file in index["files"]:
                file["repo"] = result["repo"]
                for data in file.pop("types"):
                    self.types[data["fqn"]].append(JavaType(data, file, result))
        self.interfaces_without_source = set()
        self._apply_parent_rule()
        for item in (item for group in self.types.values() for item in group):
            if item.file["folder"]:
                item.found_by = f"{item.file['folder'].capitalize()} folder"
            elif INCLUDE_OBJECTS_OUTSIDE_FOLDERS:
                item.found_by = "; ".join(item.data["rules"])
        self.data_objects = sorted(
            (item for group in self.types.values() for item in group if item.is_data_object),
            key=lambda item: (item.name.lower(), item.repo, item.location))
        found = collections.Counter(item.repo for item in self.data_objects)
        for result in results:
            result["stats"]["objects"] = found[result["repo"]]

    def _apply_parent_rule(self):
        """Classes that are data objects because of what they implement or extend.
        This needs all repositories, because the parent can be in another one."""
        for item in [item for group in self.types.values() for item in group]:
            for written in item.data["interfaces"]:
                types, full = self.resolve(written, item.data["scope"], item.file)
                if not types:
                    self.interfaces_without_source.add((written.rpartition(".")[2], full))
            if item.data["java"] not in ("class", "record"):
                continue
            match = self._data_parent(item, set())
            if match:
                full, through = match
                name = full.rpartition(".")[2]
                rule = f"Implements or extends {name}" + (f" ({full})" if "." in full else "")
                item.data["rules"].append(rule + (f" through {through}" if through else ""))
                item.data["label"] = item.data["label"] or name

    def _data_parent(self, item, seen):
        """(name of the DATA_PARENT_ENDINGS type, parent it comes through) or None."""
        seen.add(id(item))
        resolved = []
        extends = [item.data["extends"]] if item.data["extends"] else []
        for written in [*extends, *item.data["interfaces"]]:
            types, full = self.resolve(written, item.data["scope"], item.file)
            if written.endswith(tuple(DATA_PARENT_ENDINGS)):
                return full or written, ""
            resolved.append((written, types))
        for written, types in resolved:
            matches = [self._data_parent(parent, seen) for parent in types if id(parent) not in seen]
            if matches and all(matches):      # with several sources, all must agree
                return matches[0][0], written
        return None

    def nearest(self, fqn, file):
        """Types with this full name: same source folder first, then same
        repository, then anywhere. More than one means it is ambiguous."""
        found = self.types.get(fqn)
        if not found or len(found) == 1:
            return found or []
        same_repo = [item for item in found if item.repo == file["repo"]]
        same_root = [item for item in same_repo if item.file["root"] == file["root"]]
        return same_root or same_repo or found

    def resolve(self, name, scope, file):
        """(matching types, full name if known). No types means no source was found."""
        key = (file["repo"], file["path"], scope, name)
        if key not in self.cache:
            self.cache[key] = self._resolve(name, scope, file)
        return self.cache[key]

    def _resolve(self, name, scope, file):
        first, *rest = name.split(".")
        found, full = self._simple(first, scope, file)
        if not found and not full and rest:
            # Not a class in scope, so the name may start with a package.
            parts = [first, *rest]
            for end in range(2, len(parts) + 1):
                found = self.nearest(".".join(parts[:end]), file)
                if found:
                    rest = parts[end:]
                    break
            else:
                return [], name
        if not found:
            return [], ".".join([full, *rest]) if full else None
        for part in rest:                       # Outer.Inner
            inner = self.nearest(f"{found[0].fqn}.{part}", found[0].file)
            if not inner:
                break
            found = inner
        return found, found[0].fqn

    def _simple(self, name, scope, file):
        package = file["package"]
        while scope and scope != package:       # enclosing types, inside out
            if scope.rpartition(".")[2] == name and self.types.get(scope):
                return self.nearest(scope, file), scope
            found = self._member_type(name, scope, file, set())
            if found:
                return found, found[0].fqn
            scope = scope.rpartition(".")[0]
        if name in file["imports"]:
            full = file["imports"][name]
            return self.nearest(full, file), full
        if name in file["static_imports"]:
            found = self.nearest(file["static_imports"][name], file)
            if found:
                return found, found[0].fqn
        for prefix in [package, *file["wildcards"]]:
            found = self.nearest(f"{prefix}.{name}" if prefix else name, file)
            if found:
                return found, found[0].fqn
        return [], None

    def _member_type(self, name, owner, file, seen):
        """A type nested in owner, or inherited from its superclasses."""
        found = self.nearest(f"{owner}.{name}", file)
        if found or owner in seen:
            return found
        seen.add(owner)
        holders = self.nearest(owner, file)
        if len(holders) != 1 or not holders[0].data["extends"]:
            return []
        holder = holders[0]
        if holder.data["extends"] == name:      # "class X extends name" is not nested in X
            return []
        parents, _ = self.resolve(holder.data["extends"], holder.data["scope"], holder.file)
        if len(parents) != 1:
            return []
        return self._member_type(name, parents[0].fqn, parents[0].file, seen)

    def load_fields(self, item, active=frozenset()):
        """Fill item.fields with declared and inherited instance fields:
        {name: (field, declaring type, type text)}, and item.chain."""
        if item.fields is not None:
            return
        own = {field["name"]: (field, item, field["type"]) for field in item.data["fields"]
               if "static" not in field["mods"]}
        chain, notes = [], []
        if item.data["extends"]:
            parents, _ = self.resolve(item.data["extends"], item.data["scope"], item.file)
            parents = [p for p in parents if p is not item and id(p) not in active]
            label = item.data["extends_text"]
            for parent in parents:
                self.load_fields(parent, active | {id(item)})
            if len(parents) == 1:
                chain = [f"{label} [{parents[0].repo}]", *(parents[0].chain or [])]
                notes = list(parents[0].notes)
            elif parents:
                places = ", ".join(sorted({parent.repo for parent in parents}))
                chain = [f"{label} [several sources: {places}]"]
            else:
                chain = [f"{label} [{NOT_FOUND}]"]
                notes = [f"Source of parent {label} not found, so its fields are not listed"]
            inherited, differs = self._fields_of_parents(parents, item.data["extends_args"])
            if differs:
                notes.append(f"The sources of parent {label} differ in: {', '.join(differs)}")
            for name, value in inherited.items():
                own.setdefault(name, value)
        if item.file["broken"]:
            notes.insert(0, "The file has syntax errors, so fields can be missing or wrong")
        item.notes = notes
        item.fields, item.chain = own, chain

    @staticmethod
    def _fields_of_parents(parents, arguments):
        """(fields every possible parent has with the same type, names that differ)"""
        versions = []
        for parent in parents:
            variables = parent.data["type_vars"]
            values = dict(zip(variables, arguments)) if len(variables) == len(arguments) else {}
            versions.append({name: (field, origin, re.sub(
                r"\w+", lambda m: values.get(m.group(), m.group()), text) if values else text)
                for name, (field, origin, text) in (parent.fields or {}).items()})
        if not versions:
            return {}, []
        same = {name: value for name, value in versions[0].items()
                if all(name in other and other[name][2] == value[2] for other in versions[1:])}
        return same, sorted({name for version in versions for name in version} - same.keys())

    def references(self, results):
        """Yield every reference, one repository at a time to limit memory."""
        for result in results:
            if not result["index"]:
                continue
            with gzip.open(result["index"], "rt", encoding="utf-8") as stream:
                files = json.loads(stream.readline())["files"]
                per_file = json.loads(stream.readline())
            for file, references in zip(files, per_file):
                file["repo"] = result["repo"]
                for reference in references:
                    yield result, file, reference
            self.cache.clear()


class MissingObject:
    """An object that the code uses, but whose source was not found."""

    def __init__(self, name, full, found_by):
        self.name, self.found_by = name, found_by
        self.package = full.rpartition(".")[0] if full else NOT_FOUND
        self.functions, self.elsewhere = set(), set()
        self.places = []
        self.wildcards = set()


def link_usage(linker, results, write_row):
    """Match references to data objects. Returns the objects without source."""
    missing = {}
    for result, file, reference in linker.references(results):
        (name, scope, owner, place, place_line, is_function, used_as, written,
         is_expression, line, count) = reference
        found, full = linker.resolve(name, scope, file)
        outer = name
        while found and "." in outer and not any(item.is_data_object for item in found):
            # OrderRequest.Builder names OrderRequest too.
            outer = outer.rpartition(".")[0]
            holders, holder_name = linker.resolve(outer, scope, file)
            if not holders:
                break
            found, full = holders, holder_name
        targets = [item for item in found if item.is_data_object]
        location = f"{file['path']}:{line}"
        where = f"{owner}.{place}" if place else f"{owner or NOT_FOUND} (class)"
        if place and not is_function:
            where += " (field)"
        site = (result["repo"], file["path"], owner, place, place_line)
        if targets:
            # A class naming itself is not a use of it.
            targets = [item for item in targets if not (
                item.repo == result["repo"] and item.file["path"] == file["path"]
                and (scope == item.fqn or scope.startswith(item.fqn + ".")))]
            if not targets:
                continue
            if len(found) == 1:
                defined, shown = targets[0].repo, targets[0].name
                (targets[0].functions if is_function else targets[0].elsewhere).add(site)
            else:
                shown = targets[0].name
                defined = "Several sources: " + ", ".join(sorted({t.repo for t in targets}))
                for item in targets:
                    item.ambiguous.add(site)
        elif not found and not (is_expression and not full):
            shown = name.split(".")[-1]
            if is_expression and "." in name:
                # A constant or package path cannot be proven to be a class.
                if name.split(".")[0] not in file["imports"]:
                    continue
                shown, full = name.split(".")[0], file["imports"][name.split(".")[0]]
            if full and any(full.startswith(p + ".") for p in IGNORED_LIBRARY_PACKAGES):
                continue
            in_folder = is_data_folder(full.split(".")[:-1]) if full else None
            ending = next((e for e in DATA_NAME_ENDINGS if shown.endswith(e)), None)
            if in_folder:                       # the package is the folder
                found_by = f"{in_folder.capitalize()} folder"
            elif (INCLUDE_OBJECTS_OUTSIDE_FOLDERS and ending
                  and (shown, full) not in linker.interfaces_without_source):
                found_by = f"Name ends with {ending}"
            else:
                continue
            item = missing.setdefault((shown, full), MissingObject(shown, full, found_by))
            (item.functions if is_function else item.elsewhere).add(site)
            item.places.append((result["repo"], location, result, file["path"], line))
            if not full:
                item.wildcards.update(file["wildcards"])
            defined = NOT_FOUND
        else:
            continue
        write_row([shown, defined, result["repo"], where, used_as, written, count, location],
                  source_link(result["browse"], result["commit"], file["path"], line))
    return sorted(missing.values(), key=lambda item: (item.name.lower(), item.package))


# =============================================================================
# 6. COMPARE: flag similar objects
# =============================================================================

def plain_type(text):
    """java.lang.String and String are the same for comparing."""
    return re.sub(r"\b(?:[a-z_]\w*\.)+(?=[A-Z])", "", text).replace(" ", "")


def compare(first, second):
    a, b = first.fields, second.fields
    shared = a.keys() & b.keys()
    # Fields both get from the same parent class are already shared in the code.
    from_parent = {name for name in shared if a[name][1] is b[name][1]}
    shared -= from_parent
    union = len(a.keys() | b.keys()) - len(from_parent)
    conflicts = [f"{name}: {a[name][2]} vs {b[name][2]}" for name in sorted(shared)
                 if plain_type(a[name][2]) != plain_type(b[name][2])]
    return {"first": first, "second": second, "shared": sorted(shared),
            "only_first": sorted(a.keys() - b.keys()), "only_second": sorted(b.keys() - a.keys()),
            "conflicts": conflicts, "from_parent": sorted(from_parent),
            "overlap": len(shared) / union if union else None}


def candidate_pairs(objects, needed_for):
    """Pairs that can share enough fields, without comparing every object with
    every other (prefix filtering on the rarest field names). needed_for(size) is
    the number of fields an object of that size must share."""
    frequency = collections.Counter(name for item in objects for name in item.fields)
    order = sorted(range(len(objects)), key=lambda i: len(objects[i].fields))
    index = collections.defaultdict(list)
    for i in order:
        size = len(objects[i].fields)
        needed = needed_for(size)
        if needed > size:
            continue
        names = sorted(objects[i].fields, key=lambda name: (frequency[name], name))
        seen = set()
        for name in names[:size - needed + 1]:
            seen.update(j for j in index[name] if len(objects[j].fields) >= needed)
            index[name].append(i)
        for j in seen:
            yield min(i, j), max(i, j)


def similar_enough(size):
    """Shared fields an object of this size needs to reach SIMILARITY_PERCENT."""
    return max(1, MIN_SHARED_FIELDS, math.ceil(SIMILARITY_PERCENT / 100 * size - 1e-9))


def pairs_to_compare(objects):
    """Every two objects that share more than COMPARE_MORE_THAN_FIELDS fields, most
    shared first. Returns (pairs, number left out because of MAX_COMPARE_ROWS)."""
    minimum = COMPARE_MORE_THAN_FIELDS + 1

    def matches():
        for i, j in candidate_pairs(objects, lambda size: minimum):
            a, b = objects[i].fields, objects[j].fields
            names = a.keys() & b.keys()
            if len(names) >= minimum:
                shared = sum(1 for name in names if a[name][1] is not b[name][1])
                if shared >= minimum:
                    counter[0] += 1
                    yield -shared, i, j

    counter = [0]
    kept = heapq.nsmallest(MAX_COMPARE_ROWS, matches())
    return [(objects[i], objects[j]) for _, i, j in kept], counter[0] - len(kept)


def find_similar(objects):
    """Pairs with the same name or similar fields. Sets group and similar on the objects."""
    threshold = SIMILARITY_PERCENT / 100
    by_name = collections.defaultdict(list)
    for index, item in enumerate(objects):
        by_name[item.name].append(index)
    same_name = {(i, j) for group in by_name.values() for n, i in enumerate(group)
                 for j in group[n + 1:]}
    pairs = []
    for i, j in same_name.union(candidate_pairs(objects, similar_enough)):
        pair = compare(objects[i], objects[j])
        if (i, j) in same_name or ((pair["overlap"] or 0) >= threshold - 1e-9
                                   and len(pair["shared"]) >= MIN_SHARED_FIELDS):
            pairs.append((i, j, pair))

    leader = list(range(len(objects)))

    def find(i):
        while leader[i] != i:
            leader[i] = leader[leader[i]]
            i = leader[i]
        return i

    for i, j, _ in pairs:
        objects[i].similar += 1
        objects[j].similar += 1
        a, b = sorted((find(i), find(j)))
        leader[b] = a
    numbers = {}
    for i, item in enumerate(objects):
        if item.similar:
            item.group = numbers.setdefault(find(i), len(numbers) + 1)
    pairs.sort(key=lambda p: p[:2])
    return [pair for _, _, pair in pairs]


def find_facts(objects, pairs, linker, incomplete):
    """Measurable facts only: no advice and no judgement."""
    note = " Some code could not be read, see Scan log in the JSON file." if incomplete else ""
    twins, by_name = collections.defaultdict(list), collections.defaultdict(list)
    signature = {}
    for item in objects:
        signature[id(item)] = frozenset((n, plain_type(v[2])) for n, v in item.fields.items())
        by_name[item.name].append(item)
    for pair in pairs:
        if pair["overlap"] == 1 and not pair["conflicts"]:
            twins[id(pair["first"])].append(pair)
            twins[id(pair["second"])].append(pair)

    def listed(items):
        names = [f"{item.repo} {item.name}" for item in items]
        return ", ".join(names[:10]) + (f" and {len(names) - 10} more" if len(names) > 10 else "")

    facts = []
    for item in objects:
        if id(item) in twins:
            others = [pair["second"] if pair["first"] is item else pair["first"]
                      for pair in twins[id(item)]]
            facts.append(("Exact duplicate", item, f"Same field names and types as {listed(others)}"))
    for group in by_name.values():
        versions = len({signature[id(item)] for item in group})
        for item in group if versions > 1 else []:
            others = [o for o in group if signature[id(o)] != signature[id(item)]]
            facts.append(("Same name, different fields", item, f"Differs from {listed(others)}"))
    used_inside = set()                 # Customer.Builder being used also names Customer
    for item in objects:
        if item.functions or item.elsewhere or item.ambiguous:
            parts = item.name.split(".")
            used_inside.update((item.repo, item.file["path"], ".".join(parts[:end]))
                               for end in range(1, len(parts)))
    for item in objects:
        if (item.repo, item.file["path"], item.name) in used_inside and not (
                item.functions or item.elsewhere or item.ambiguous):
            continue
        if not (item.functions or item.elsewhere or item.ambiguous):
            facts.append(("No usage found", item, "Its name is not used outside itself in any "
                          "scanned repository." + note))
        elif not (item.functions or item.elsewhere):
            facts.append(("Usage cannot be tied to one source", item,
                          "It is used, but several repositories define the same full name"))
    for item in objects:
        own = set(item.data.get("own_members", ()))
        for field in item.data["fields"]:
            if "static" in field["mods"] or not {"private", "component"} & set(field["mods"]):
                continue
            names = accessor_names(field["name"])
            if all(linker.members[name] - (name in own) <= 0 for name in names):
                facts.append(("Field not used outside its file", item,
                              f"{field['name']}: no getter, setter or direct access with a matching "
                              "name. Use by JSON, JPA or other reflection is not visible." + note))
    for item in objects:
        if len(item.fields) >= LARGE_OBJECT_FIELDS:
            facts.append(("Large object", item, f"{len(item.fields)} fields"))
    return facts


# =============================================================================
# 7. OUTPUT: Excel and JSON
# =============================================================================

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF")
GROUP_FILLS = [PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="DDEBF7")]
LINK_FONT = Font(name="Calibri", color="0563C1", underline="single")
CONTROL_CHARACTERS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_LINKS = 65_000

SHEETS = {
    "Objects": [("Group", 8), ("Object", 32), ("Kind", 20), ("Found by", 26), ("Project/Repo", 26),
                ("Package", 34), ("Folder", 44), ("Inheritance", 40), ("Implements", 24), ("Fields", 9),
                ("Inherited fields", 10), ("Fields check", 44), ("Used in functions", 11), ("Used elsewhere", 11),
                ("Unclear uses", 10), ("Same name in other repos", 13), ("Similar objects", 10),
                ("File:line", 70)],
    "Fields": [("Object", 32), ("Project/Repo", 26), ("Field", 26), ("JSON name", 26), ("Type", 30), ("Annotations", 50),
               ("Modifiers", 18), ("Declared or inherited", 36), ("File:line", 70)],
    "Usage": [("Object", 32), ("Defined in", 26), ("Used in repo", 26), ("Class.function", 48),
              ("Used as", 20), ("Type as written", 36), ("Times", 8), ("File:line", 70)],
    "Compare": [("Object A", 30), ("Repo A", 24), ("Object B", 30), ("Repo B", 24),
                ("Shared fields", 9), ("Overlap", 9), ("Shared field names", 40),
                ("Only in A", 34), ("Only in B", 34), ("Type conflicts", 40),
                ("From same parent", 24), ("Location A", 60), ("Location B", 60)],
    "Findings": [("Finding", 32), ("Object", 32), ("Project/Repo", 26), ("Group", 8), ("Detail", 90),
                 ("File:line", 70)],
}


def clean(value):
    if not isinstance(value, str):
        return value
    value = CONTROL_CHARACTERS.sub("?", value)
    if len(value) > 32_000:
        value = value[:32_000] + "... (cut, see JSON)"
    return "'" + value if value.startswith("=") else value


class Report:
    """Streams rows to the workbook and to the JSON file as they are produced."""

    def __init__(self, json_path):
        self.book = Workbook(write_only=True)
        self.pages = {title: [] for title in SHEETS}
        self.rows, self.links, self.totals = {}, {}, collections.Counter()
        for title in SHEETS:
            self._add_page(title)
        self.json_path = json_path         # written under another name until complete
        self.json_part = json_path.with_name(json_path.name + ".part")
        self.json = open(self.json_part, "w", encoding="utf-8")
        self.json.write("{")
        self.section = None

    def _add_page(self, title):
        number = len(self.pages[title]) + 1
        name = title if number == 1 else f"{title} {number}"
        position = sum(len(pages) for t, pages in self.pages.items()
                       if list(SHEETS).index(t) <= list(SHEETS).index(title))
        sheet = self.book.create_sheet(name, position)
        self.pages[title].append(sheet)
        sheet.freeze_panes = "C2"
        for index, (_, width) in enumerate(SHEETS[title], 1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        header = []
        for label, _ in SHEETS[title]:
            cell = WriteOnlyCell(sheet, label)
            cell.fill, cell.font = HEADER_FILL, HEADER_FONT
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            header.append(cell)
        sheet.append(header)
        self.rows[title], self.links[title] = 1, 0

    def write(self, title, values, fill=None, links=None, percent=None):
        """links: {column index: address}"""
        if self.rows[title] >= EXCEL_MAX_ROWS:
            self._add_page(title)
        sheet = self.pages[title][-1]
        cells = [clean(value) for value in values]
        for index, value in enumerate(cells):
            link = (links or {}).get(index)
            if link and (self.links[title] >= EXCEL_MAX_LINKS or len(link) > 2000):
                link = None
            if fill or link or index == percent:
                cell = WriteOnlyCell(sheet, value)
                if fill:
                    cell.fill = fill
                if link:
                    cell.hyperlink, cell.font = link, LINK_FONT
                    self.links[title] += 1
                if index == percent:
                    cell.number_format = "0%"
                cells[index] = cell
        sheet.append(cells)
        self.rows[title] += 1
        self.write_json(title, dict(zip((label for label, _ in SHEETS[title]), values)))

    def write_json(self, title, row):
        self.totals[title] += 1
        if title != self.section:
            self.json.write(("\n]," if self.section else "") + f"\n{json.dumps(title)}: [\n")
            self.section = title
        else:
            self.json.write(",\n")
        text = json.dumps(row, ensure_ascii=False)
        self.json.write(text.encode("utf-8", "replace").decode("utf-8"))

    def save(self, path):
        self.json.write("\n]")
        for title in [*SHEETS, "Scan log"]:
            if not self.totals[title]:
                self.json.write(f",\n{json.dumps(title)}: []")
        self.json.write("\n}\n")
        self.json.close()
        os.replace(self.json_part, self.json_path)
        for title, pages in self.pages.items():
            for number, sheet in enumerate(pages, 1):
                last = self.rows[title] if number == len(pages) else EXCEL_MAX_ROWS
                sheet.auto_filter.ref = f"A1:{get_column_letter(len(SHEETS[title]))}{last}"
        try:
            self.book.save(path)
            return path
        except PermissionError:        # usually: the old file is still open in Excel
            other = path.with_name(f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}{path.suffix}")
            self.book.save(other)
            return other


def check_fields(item):
    """Why an object has no fields, or why some can be missing. Empty if all is known."""
    notes = list(item.notes)
    if not item.fields and not notes:
        if item.data["fields"]:
            notes.append("Only constants (static fields)")
        elif item.data["java"] == "interface":
            notes.append("An interface has methods, not fields")
        else:
            notes.append("No fields in the source of this class")
    return "; ".join(notes)


def write_objects(report, objects, missing):
    repos_by_name = collections.defaultdict(set)
    for item in objects:
        repos_by_name[item.name].add(item.repo)
    # Flagged groups first, then the rest by name.
    for item in sorted(objects, key=lambda i: (i.group is None, i.group or 0)):
        inherited = sum(1 for value in item.fields.values() if value[1] is not item)
        fill = GROUP_FILLS[item.group % 2] if item.group else None
        report.write("Objects", [
            item.group, item.name, item.kind, item.found_by, item.repo,
            item.file["package"] or "(default)", item.folder, " > ".join(item.chain), item.data["implements"],
            len(item.fields), inherited, check_fields(item), len(item.functions), len(item.elsewhere),
            len(item.ambiguous), len(repos_by_name[item.name]) - 1, item.similar, item.location],
            fill, {17: item.link})
    for item in missing:
        repo, location, result, path, line = item.places[0]
        detail = f"Source not found. Used at {repo} {location}"
        if len(item.places) > 1:
            detail += f" (+{len(item.places) - 1} more, see Usage)"
        if item.package == NOT_FOUND and item.wildcards:
            detail += ". Wildcard imports in those files: " + ", ".join(sorted(item.wildcards))
        report.write("Objects", [
            None, item.name, NOT_FOUND, item.found_by, NOT_FOUND, item.package, NOT_FOUND, NOT_FOUND,
            NOT_FOUND, None, None, "Source not found", len(item.functions),
            len(item.elsewhere), None, None, None, detail],
            None, {17: source_link(result["browse"], result["commit"], path, line)})


def json_name(annotations):
    """The name given in @JsonProperty. '-' if it is there but not as plain text, for
    example a constant. Empty without the annotation or when it sets no name."""
    for text in annotations:
        text = re.sub(r" \(on [gs]etter\)$", "", text)
        match = re.match(r"@(?:[\w.]+\.)?JsonProperty\b\s*(?:\((.*)\))?", text)
        if match and match.group(1):
            value = match.group(1).strip()
            literal = re.fullmatch(r'"((?:\\.|[^"\\])*)"', value) or re.search(
                r'\bvalue\s*=\s*"((?:\\.|[^"\\])*)"\s*(?:,|$)', value)
            if literal:
                return literal.group(1)
            if not re.match(r"\w+\s*=", value) or re.search(r"\bvalue\s*=", value):
                return NOT_FOUND
    return ""


def write_fields(report, objects):
    for item in objects:
        rows = [(field, item, field["type"]) for field in item.data["fields"]
                if "static" in field["mods"]]
        for field, origin, type_text in [*item.fields.values(), *rows]:
            mods = " ".join(m for m in field["mods"] if m != "component")
            source = "Declared" if origin is item else f"Inherited from {origin.name} [{origin.repo}]"
            report.write("Fields", [
                item.name, item.repo, field["name"], json_name(field["ann"]), type_text, " ".join(field["ann"]), mods, source,
                f"{origin.file['path']}:{field['line']}"],
                None, {8: source_link(origin.browse, origin.commit, origin.file["path"], field["line"])})


def write_compare(report, pairs):
    for first, second in pairs:
        pair = compare(first, second)
        report.write("Compare", [
            first.name, first.repo, second.name, second.repo, len(pair["shared"]),
            round(pair["overlap"], 4),
            ", ".join(pair["shared"]), ", ".join(pair["only_first"]),
            ", ".join(pair["only_second"]), "; ".join(pair["conflicts"]),
            ", ".join(pair["from_parent"]), first.location, second.location],
            None, {11: first.link, 12: second.link}, percent=5)


def write_scan_log(report, results, problems):
    """The scan log is only in the JSON file. Problems are also shown on screen."""
    for entry, reason in problems:
        report.write_json("Scan log", {"Project/Repo": entry, "Status": "Failed", "Detail": reason})
    for result in results:
        stats = result["stats"]
        report.write_json("Scan log", {
            "Project/Repo": result["repo"], "Status": result["status"], "Detail": result["detail"],
            "Commit": result["commit"], "Java files": stats.get("java_files", 0),
            "Scanned": stats.get("scanned", 0), "Tests skipped": stats.get("tests_skipped", 0),
            "Generated skipped": stats.get("generated_skipped", 0),
            "Data objects": stats.get("objects", 0), "Seconds": result["seconds"],
            "Syntax error files": stats.get("syntax_errors", []),
            "Unread files": stats.get("unreadable", [])})


def show_problems(results, problems):
    failed = [*problems, *((r["repo"], r["detail"]) for r in results if r["status"] != "Scanned")]
    if failed:
        log(f"WARNING: {len(failed)} could not be scanned, so their objects are missing:")
        for name, reason in failed:
            log(f"  {name}: {reason}")
    without = [r["repo"] for r in results if r["status"] == "Scanned" and not r["stats"]["objects"]]
    if without:
        log(f"No objects found in {len(without)} repositories (looked in folders named "
            f"{', '.join(DATA_FOLDERS)}): {', '.join(without)}")
    for result in results:
        count = len(result["stats"].get("syntax_errors", [])) + len(result["stats"].get("unreadable", []))
        if count:
            log(f"WARNING: {result['repo']}: {count} Java files could not be fully read, "
                "listed under Scan log in the JSON file")


# =============================================================================
# 8. MAIN
# =============================================================================

def check_configuration():
    problems = []
    if not re.match(r"https?://[^/]", BITBUCKET_URL) or "bitbucket.example.com" in BITBUCKET_URL:
        problems.append("BITBUCKET_URL must be the address of your Bitbucket")
    if not BITBUCKET_TOKEN or BITBUCKET_TOKEN == "PUT-YOUR-TOKEN-HERE":
        problems.append("BITBUCKET_TOKEN is not set")
    if not DATA_FOLDERS and not INCLUDE_OBJECTS_OUTSIDE_FOLDERS:
        problems.append("DATA_FOLDERS is empty")
    try:
        codecs.lookup(LEGACY_ENCODING)
    except LookupError:
        problems.append(f"LEGACY_ENCODING is not a known encoding: {LEGACY_ENCODING}")
    if not PROJECTS:
        problems.append("PROJECTS is empty")
    if not isinstance(PARALLEL_REPOS, int) or PARALLEL_REPOS < 1:
        problems.append("PARALLEL_REPOS must be 1 or more")
    if COMPARE_MORE_THAN_FIELDS < 0 or MAX_COMPARE_ROWS < 1:
        problems.append("COMPARE_MORE_THAN_FIELDS must be 0 or more, MAX_COMPARE_ROWS 1 or more")
    if not 1 <= SIMILARITY_PERCENT <= 100:
        problems.append("SIMILARITY_PERCENT must be from 1 to 100")
    if not OUTPUT_FILE.lower().endswith(".xlsx"):
        problems.append("OUTPUT_FILE must end with .xlsx")
    if CA_BUNDLE and not Path(CA_BUNDLE).is_file():
        problems.append(f"CA_BUNDLE does not exist: {CA_BUNDLE}")
    try:
        version = subprocess.run(["git", "--version"], capture_output=True, text=True).stdout
        numbers = tuple(int(n) for n in re.findall(r"\d+", version)[:2])
        if numbers < (2, 31):
            problems.append(f"git 2.31 or newer is needed, found: {version.strip()}")
    except FileNotFoundError:
        problems.append("git is not installed or not on the PATH")
    if problems:
        raise AnalyzerError("Please fix the configuration at the top of this file:\n  - "
                            + "\n  - ".join(problems))


def find_repositories():
    bitbucket, repos, problems = Bitbucket(), {}, []
    for entry in PROJECTS:
        try:
            found = bitbucket.repositories(entry)
            log(f"{entry}: {len(found)} repositories")
            if not found:
                problems.append((entry, "The project has no repositories this token can see"))
            repos.update((repo["id"], repo) for repo in found)
        except AnalyzerError as error:
            log(f"{entry}: {error}")
            problems.append((entry, str(error)))
    return list(repos.values()), problems


def main():
    check_configuration()
    output = Path(OUTPUT_FILE).resolve()
    working = Path(WORKING_FOLDER).resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    working.mkdir(parents=True, exist_ok=True)
    for leftover in working.glob("run-*"):
        log(f"Note: {leftover} is left from another run. Delete it if that run is over.")

    repos, problems = find_repositories()
    if not repos:
        raise AnalyzerError("No repositories to scan")
    run_folder = working / f"run-{datetime.now():%Y%m%d-%H%M%S}-{os.getpid()}"
    run_folder.mkdir()
    try:
        log(f"Scanning {len(repos)} repositories, {PARALLEL_REPOS} at a time")
        results = process_all(repos, run_folder)
        if not any(result["index"] for result in results):
            raise AnalyzerError("No repository could be scanned; the reasons are listed above")

        log("Linking objects across repositories")
        linker = Linker(results)
        objects = linker.data_objects
        for item in objects:
            linker.load_fields(item)
        json_path = output.with_suffix(".json")
        report = Report(json_path)
        missing = link_usage(linker, results, lambda row, link: report.write(
            "Usage", row, None, {7: link}))

        log("Comparing objects")
        pairs = find_similar(objects)
        incomplete = bool(problems) or any(
            r["status"] != "Scanned" or r["stats"]["syntax_errors"] or r["stats"]["unreadable"]
            for r in results)
        write_objects(report, objects, missing)
        write_fields(report, objects)
        compared, left_out = pairs_to_compare(objects)
        write_compare(report, compared)
        for finding, item, detail in find_facts(objects, pairs, linker, incomplete):
            report.write("Findings", [finding, item.name, item.repo, item.group, detail, item.location],
                         None, {5: item.link})
        write_scan_log(report, results, problems)
        saved = report.save(output)
    finally:
        delete_folder(run_folder)

    log(f"{len(objects)} data objects, {len(missing)} more without source, "
        f"{len({o.group for o in objects if o.group})} highlighted groups, "
        f"{len(compared)} pairs in Compare")
    if left_out:
        log(f"WARNING: Compare leaves out {left_out} more pairs because of MAX_COMPARE_ROWS")
    show_problems(results, problems)
    log(f"Excel: {saved}")
    log(f"JSON:  {json_path}")


if __name__ == "__main__":
    try:
        main()
    except AnalyzerError as problem:
        sys.exit(f"\n{problem}")
    except KeyboardInterrupt:
        sys.exit("\nStopped. No output was written.")
