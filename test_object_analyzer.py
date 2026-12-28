#!/usr/bin/env python3
"""
Tests for object_analyzer.py. Run them after every change:

    python test_object_analyzer.py

They create small Java repositories in a temporary folder, serve them from a
stand-in Bitbucket on this computer, run the whole analyzer and check the result.

Your Bitbucket is never contacted. The settings in object_analyzer.py are replaced
by TEST_SETTINGS in a temporary copy, so your URL and token are not used and the
result does not depend on your configuration.

To cover a new feature: add Java code to REPOSITORIES and a test_... method below.
"""

import ast
import contextlib
import importlib
import io
import json
import os
import subprocess
import sys
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

SCRIPT = Path(__file__).resolve().with_name("object_analyzer.py")
TOKEN = "test-token-123"

TEST_SETTINGS = {
    "BITBUCKET_URL": None,            # filled in when the stand-in server starts
    "BITBUCKET_TOKEN": TOKEN,
    "OUTPUT_FILE": None,
    "WORKING_FOLDER": None,
    "PARALLEL_REPOS": 3,
    "PROJECTS": ["PAY", "CRM/core", "CRM/nomaster", "MISSING"],
    "BRANCH": "master",
    "DATA_FOLDERS": ["model"],
    "INCLUDE_OBJECTS_OUTSIDE_FOLDERS": True,     # test_... in ModelFolderOnly turn this off
    "DATA_ANNOTATIONS": ["Entity", "Embeddable", "Document"],
    "DATA_NAME_ENDINGS": ["DTO", "Dto", "VO", "Vo", "Request", "Response", "Model"],
    "DATA_PARENT_ENDINGS": ["Model"],
    "INCLUDE_RECORDS": True,
    "INCLUDE_FIELD_AND_ACCESSOR_CLASSES": True,
    "COMPARE_MORE_THAN_FIELDS": 5,
    "MAX_COMPARE_ROWS": 1000,
    "SIMILARITY_PERCENT": 70,
    "MIN_SHARED_FIELDS": 3,
    "LARGE_OBJECT_FIELDS": 8,
    "SKIP_TESTS": True,
    "SKIP_GENERATED": True,
    "IGNORED_LIBRARY_PACKAGES": ["java", "javax", "jakarta", "org.springframework"],
    "CA_BUNDLE": "",
    "GIT_TIMEOUT_MINUTES": 5,
}

# =============================================================================
# The Java code that is analyzed: {repository: {path: source}}
# =============================================================================

# A generated class as it is found in real code.
USER_PROFILE = """\
package com.example.backend.model;

import jakarta.annotation.Generated;
import lombok.Getter;
import lombok.Setter;

@Getter
@Setter
@Generated(
    value = "com.example.generator.ModelGenerator",
    date = "2026-12-28T17:05:00+08:00",
    comments = "Generated sample backend DTO class"
)
public class UserProfile implements ApiDataModel {

    private Long id;
    private String username;
    private String email;
    private boolean active;

    // Default constructor (required by frameworks like Jackson/JPA)
    public UserProfile() {
    }

    public UserProfile(Long id, String username, String email, boolean active) {
        this.id = id;
        this.username = username;
        this.email = email;
        this.active = active;
    }

    // Implement any required methods from ApiDataModel here if it is not a marker interface
}
"""

# The same with an annotation on every field.
USER_PROFILE_JSON = """\
package com.example.backend.model;

import com.fasterxml.jackson.annotation.JsonProperty;
import jakarta.annotation.Generated;
import jakarta.validation.Valid;
import lombok.Getter;
import lombok.Setter;

@Getter
@Setter
@Generated(
    value = "com.example.generator.ModelGenerator",
    date = "2026-12-28T17:07:00+08:00",
    comments = "Generated sample backend DTO class"
)
public class UserProfile implements ApiDataModel {

    @Valid
    @JsonProperty("id")
    private Long id;

    @Valid
    @JsonProperty("username")
    private String username;

    @Valid
    @JsonProperty("email")
    private String email;

    @Valid
    @JsonProperty("active")
    private boolean active;

    // Default constructor (required by frameworks like Jackson/JPA)
    public UserProfile() {
    }

    public UserProfile(Long id, String username, String email, boolean active) {
        this.id = id;
        this.username = username;
        this.email = email;
        this.active = active;
    }

    // Implement any required methods from ApiDataModel here if it is not a marker interface
}
"""

REPOSITORIES = {
    "PAY/common": {
        "src/main/java/com/x/common/BaseDto.java": """
            package com.x.common;
            public abstract class BaseDto<K> implements java.io.Serializable {
                private static final long serialVersionUID = 1L;
                protected K id;
                private String createdBy;
                private String updatedBy;
                public K getId() { return id; }
                public void setId(K id) { this.id = id; }
            }""",
        # Classes with behavior, so only the Model interface makes them data objects.
        "src/main/java/com/x/base/Model.java": "package com.x.base; public interface Model { }",
        "src/main/java/com/x/base/ServiceModel.java":
            "package com.x.base; public interface ServiceModel<K, V> { }",
        "src/main/java/com/x/base/Parcel.java":
            "package com.x.base; class Parcel implements ServiceModel<Long, String> { int size; void pack() { } }",
        "src/main/java/com/x/base/Tracked.java":
            "package com.x.base; public interface Tracked<T> extends java.io.Serializable, Model { }",
        "src/main/java/com/x/base/Invoice.java": """
            package com.x.base;
            public class Invoice implements Comparable<Invoice>, Model {
                private int total;
                int calculate() { return total * 2; }
            }""",
        "src/main/java/com/x/base/Shipment.java":
            "package com.x.base; class Shipment implements Tracked<String> { int weight; void ship() { } }",
        # Two children that share fields only through their parent.
        "src/main/java/com/x/common/RedDto.java":
            "package com.x.common; public class RedDto extends BaseDto<Long> { private String red; }",
        "src/main/java/com/x/common/BlueDto.java":
            "package com.x.common; public class BlueDto extends BaseDto<Long> { private String blue; }",
    },
    "PAY/billing": {
        # Gets Model through a parent class in another repository.
        "src/main/java/com/x/billing/Refund.java": """
            package com.x.billing;
            class Refund extends com.x.base.Invoice { String why; void send() { } }""",
        "src/main/java/com/x/billing/CustomerDto.java": """
            package com.x.billing;
            import com.x.common.*;
            import lombok.Data;
            @Data
            public class CustomerDto extends BaseDto<Long> {
                @NotNull private String email;
                private String name, phone;
                private String tags[];
                private java.lang.String neverUsed;
            }""",
        "src/main/java/com/x/billing/Money.java": """
            package com.x.billing;
            public record Money(java.math.BigDecimal amount, @Deprecated String currency, String... notes) { }""",
        "src/main/java/com/x/billing/Plain.java": """
            package com.x.billing;
            public class Plain {
                private boolean isOpen;
                private String title;
                public boolean isOpen() { return isOpen; }
                public void setOpen(boolean open) { isOpen = open; }
                public String getTitle() { return title; }
                public static class Inner { public int a; }
            }""",
        "src/main/java/com/x/billing/PayRequest.java": """
            package com.x.billing;
            public class PayRequest {
                private int amount;
                public static class Builder { PayRequest build() { return null; } }
                public static class LineVo { public int line; }
            }""",
        "src/main/java/com/x/billing/BillService.java": """
            package com.x.billing;
            import com.y.external.AddressDto;
            import javax.servlet.http.HttpServletRequest;
            import java.util.*;
            import static com.x.billing.PayRequest.*;
            public class BillService {
                private final CustomerDto cached = new CustomerDto();
                private Helper helper;
                public BillService(Helper helper) { this.helper = helper; }
                public List<CustomerDto> find(HttpServletRequest http, AddressDto address) {
                    CustomerDto c = CustomerDto.builder().name("a").build();
                    Object o = (CustomerDto) c;
                    if (o instanceof CustomerDto d) { d.getPhone(); }
                    list.stream().map(CustomerDto::getEmail);
                    record LocalPair(String left, String right) { }
                    LocalPair pair = new LocalPair("a", "b");
                    Runnable run = new Runnable() { public void run() { new Plain.Inner(); } };
                    return null;
                }
                Object pay() { return new PayRequest.Builder().build(); }
                void line(LineVo line) { }
                <CustomerDto> void typeVariable(CustomerDto notTheDto) { }
            }
            class Helper { void go() { } }""",
        "src/main/java/com/x/billing/Broken.java":
            "package com.x.billing; public class Broken { void a( { } CustomerDto x; ",
        "src/test/java/com/x/billing/FakeDto.java":
            "package com.x.billing; class FakeDto { int a; }",
        "src/main/java/com/x/billing/JunitDto.java":
            "package com.x.billing; import static org.junit.Assert.*; class JunitDto { int a; }",
        "target/generated-sources/com/x/PathDto.java":
            "package com.x; class PathDto { int a; }",
        "src/main/java/com/x/billing/MarkedDto.java":
            "package com.x.billing; @javax.annotation.Generated(\"tool\") class MarkedDto { int a; }",
    },
    "PAY/legacy": {
        "src/main/java/com/old/model/AddressBook.java": """
            package com.old.model;
            public class AddressBook {
                private String street;
                public String lookup(String key) { return key + street; }
                public static class Builder { AddressBook build() { return null; } }
            }""",
        "src/main/java/com/old/model/type/Status.java": """
            package com.old.model.type;
            public enum Status implements com.old.model.Rated {
                OPEN(1), CLOSED(2);
                private final int code;
                Status(int code) { this.code = code; }
            }""",
        "src/main/java/com/old/model/Rated.java":
            "package com.old.model; public interface Rated extends java.io.Serializable { int MAX = 5; }",
        "src/main/java/com/old/Model/Upper.java": "package com.old.Model; class Upper { void run() { } }",
        "src/main/java/com/old/models/Other.java": "package com.old.models; class Other { void run() { } }",
        "src/main/java/com/old/ModelHelper.java": """
            package com.old;
            import com.old.model.AddressBook;
            import com.old.model.type.Status;
            import com.z.external.model.Remote;
            class ModelHelper {
                Remote remote;
                void run(Status status) { new AddressBook.Builder(); }
            }""",
        "src/main/java/com/example/backend/model/UserProfile.java": USER_PROFILE,
        "src/main/java/com/example/backend/ProfileService.java": """
            package com.example.backend;
            import com.example.backend.model.UserProfile;
            class ProfileService { String name(UserProfile profile) { return profile.getUsername(); } }""",
        "build/generated/com/old/model/FromTool.java":
            "package com.old.model; public class FromTool { private int made; }",
        # Files that are not plain UTF-8 with normal line ends.
        "src/main/java/com/old/model/Latin.java":
            "package com.old.model; class Latin { /* caf\xe9 */ String pr\xe9nom; }".encode("cp1252"),
        "src/main/java/com/old/model/Wide.java":
            "package com.old.model; class Wide { String wide; }".encode("utf-16"),
        "src/main/java/com/old/model/OldMac.java":
            b"package com.old.model;\r// comment\rclass OldMac {\r  // name\r  String mac;\r}\r",
        "src/main/java/com/old/model/Escaped.java":
            b"package com.old.model; class Escaped { String \\u0061bc = \"\\u0022\"; }",
        # Annotations on the getter, and comments and spaces inside types.
        "src/main/java/com/old/model/Getters.java": """
            package com.old.model;
            class Getters {
                private String code; private java.util.Map<String/*key*/, Long> map; private byte [ ] raw [];
                @Column(name = "CODE") public String getCode() { return code; }
                @JsonProperty("from_setter") public void setMap(java.util.Map<String, Long> map) { }
                @JsonProperty(value = "the_raw", required = true) String jsonA;
                @com.fasterxml.jackson.annotation.JsonProperty(Names.B) String jsonB;
                @JsonProperty(required = true) String jsonC;
                @JsonProperty String jsonD;
            }""",
        # The parent has two sources that agree on "same" only.
        "src/main/java/com/old/model/Child.java":
            "package com.old.model; class Child extends com.dup.Parent { String own; }",
        "src/main/java/com/old/model/Orphan.java":
            "package com.old.model; class Orphan extends com.z.external.Base { String own; }",
        "src/test/java/com/old/model/Fake.java": "package com.old.model; class Fake { int a; }",
    },
    "PAY/dup1": {"src/main/java/com/dup/Parent.java":
                 "package com.dup; public class Parent { String same; int other; void run() { } }",
                 "src/main/java/com/dup/SharedDto.java":
                 "package com.dup; public class SharedDto { public int a; public String b; public String c; }"},
    "PAY/dup2": {"src/main/java/com/dup/Parent.java":
                 "package com.dup; public class Parent { String same; long other; void run() { } }",
                 "src/main/java/com/dup/SharedDto.java":
                 "package com.dup; public class SharedDto { public int a; public String b; public String c; }"},
    "PAY/empty": {"README.md": "no Java here"},
    "CRM/core": {
        "src/main/java/com/example/backend/model/UserProfile.java": USER_PROFILE_JSON,
        "src/main/java/com/x/crm/CustomerDto.java": """
            package com.x.crm;
            public class CustomerDto {
                private String id; private String email; private String name;
                private String phone; private String createdBy; private String taxId;
            }""",
        "src/main/java/com/x/crm/Customer.java": """
            package com.x.crm;
            import jakarta.persistence.*;
            @Entity public class Customer {
                Long id; String f1, f2, f3, f4, f5, f6;
                @OneToMany(targetEntity = Order.class) java.util.List<Order> orders;
                public boolean isVip() { return true; }
            }""",
        # The source of these parents is not available, but the code names them.
        "src/main/java/com/x/crm/Lead.java": """
            package com.x.crm;
            import com.z.external.ApiDataModel;
            class Lead implements ApiDataModel { int score; void rate() { } }""",
        "src/main/java/com/x/crm/Ticket.java":
            "package com.x.crm; class Ticket extends com.z.external.BaseModel { int no; void close() { } }",
        "src/main/java/com/x/crm/Worker.java":
            "package com.x.crm; class Worker implements com.z.external.Modeler { int no; void run() { } }",
        # Shares 6 fields with Customer and 5 with Five, which has the same 5 and no more.
        "src/main/java/com/x/crm/Six.java":
            "package com.x.crm; class SixVo { Long f1; String f2, f3, f4, f5, f6, g1, g2, g3, g4, g5; }",
        "src/main/java/com/x/crm/Five.java":
            "package com.x.crm; class FiveVo { String f1, f2, f3, f4, f5, h1, h2, h3; }",
        "src/main/java/com/x/crm/Order.java":
            "package com.x.crm; @jakarta.persistence.Entity public class Order { Long id; }",
        "src/main/java/com/x/crm/Use.java": """
            package com.x.crm;
            import com.dup.SharedDto;
            import com.x.billing.CustomerDto;
            import static com.x.billing.PayRequest.LineVo;
            class Use {
                LineVo line;
                SharedDto shared;
                void compare(CustomerDto billing, com.x.crm.CustomerDto crm) { }
            }""",
    },
    "CRM/nomaster": {"A.java": "class ADto { int a; }"},
}

MORE_IN_FOLDER = ("UserProfile", "Latin", "Wide", "OldMac", "Escaped", "Getters", "Child", "Orphan", "FromTool")
NOT_SCANNED = ("FakeDto", "JunitDto", "PathDto", "MarkedDto")


# =============================================================================
# Stand-in Bitbucket
# =============================================================================

class StandInBitbucket(BaseHTTPRequestHandler):
    git_folder = None
    requests_seen = []

    def log_message(self, *args):
        pass

    def send(self, code, body=b"", headers=()):
        self.send_response(code)
        for name, value in headers:
            self.send_header(name, value)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_json(self, code, value):
        self.send(code, json.dumps(value).encode(), [("Content-Type", "application/json")])

    def describe(self, project, slug):
        base = f"http://127.0.0.1:{self.server.server_port}"
        return {"slug": slug, "project": {"key": project}, "links": {
            "clone": [{"name": "ssh", "href": f"ssh://git@localhost/{project}/{slug}.git"},
                      {"name": "http", "href": f"{base}/scm/{project}/{slug}.git"}],
            "self": [{"href": f"{base}/projects/{project}/repos/{slug}/browse"}]}}

    def do_GET(self):
        url = urlsplit(self.path)
        parts = url.path.strip("/").split("/")
        self.requests_seen.append((self.command, url.path, url.query))
        if self.headers.get("Authorization") != f"Bearer {TOKEN}":
            self.send(401, headers=[("WWW-Authenticate", "Basic")])
        elif parts[0] == "scm":
            self.serve_git(url, parts)
        elif parts[4] == "MOVED":
            self.send(302, headers=[("Location", "/rest/api/1.0/projects/PAY/repos")])
        else:
            self.serve_api(parts, parse_qs(url.query))

    do_POST = do_GET

    def serve_api(self, parts, query):
        project = parts[4]
        slugs = sorted(name.split("/")[1] for name in REPOSITORIES if name.startswith(project + "/"))
        if not slugs or (len(parts) > 6 and parts[6] not in slugs):
            self.send_json(404, {})
        elif len(parts) > 6:
            self.send_json(200, self.describe(project, parts[6]))
        else:                                   # pages of 2, to test paging
            start = int(query["start"][0])
            last = start + 2 >= len(slugs)
            self.send_json(200, {"values": [self.describe(project, s) for s in slugs[start:start + 2]],
                                 "isLastPage": last, "nextPageStart": None if last else start + 2})

    def serve_git(self, url, parts):
        if self.headers.get("Transfer-Encoding") == "chunked":
            body = b""
            while size := int(self.rfile.readline(), 16):
                body += self.rfile.read(size)
                self.rfile.readline()
            self.rfile.readline()
        else:
            body = self.rfile.read(int(self.headers.get("Content-Length") or 0))
        environment = dict(
            os.environ, GIT_PROJECT_ROOT=str(self.git_folder), GIT_HTTP_EXPORT_ALL="1",
            PATH_INFO="/" + "/".join(parts[1:]), QUERY_STRING=url.query, REQUEST_METHOD=self.command,
            CONTENT_TYPE=self.headers.get("Content-Type", ""), CONTENT_LENGTH=str(len(body)),
            HTTP_CONTENT_ENCODING=self.headers.get("Content-Encoding", ""),
            GIT_PROTOCOL=self.headers.get("Git-Protocol", ""))
        answer = subprocess.run(["git", "http-backend"], input=body, env=environment,
                                capture_output=True).stdout
        head, _, content = answer.partition(b"\r\n\r\n")
        headers = [line.split(": ", 1) for line in head.decode().split("\r\n") if ": " in line]
        code = next((int(value.split()[0]) for name, value in headers if name == "Status"), 200)
        self.send(code, content, [pair for pair in headers if pair[0] != "Status"])


# =============================================================================
# Prepare once: repositories, server, one full run
# =============================================================================

analyzer = None                       # the copy of object_analyzer with TEST_SETTINGS
server = None
temporary = None
folder = None
result = {}                           # the JSON output with INCLUDE_OBJECTS_OUTSIDE_FOLDERS on
folder_result = {}                    # the same with it off, which is the normal setting
console = ""
folder_console = ""


def create_repositories(source_folder, git_folder):
    environment = dict(os.environ, GIT_CONFIG_GLOBAL=os.devnull, GIT_CONFIG_NOSYSTEM="1",
                       GIT_AUTHOR_NAME="test", GIT_AUTHOR_EMAIL="test@localhost",
                       GIT_COMMITTER_NAME="test", GIT_COMMITTER_EMAIL="test@localhost")

    def git(*arguments):
        subprocess.run(["git", *map(str, arguments)], env=environment, check=True, capture_output=True)

    for name, files in REPOSITORIES.items():
        place = source_folder / name
        for path, text in files.items():
            (place / path).parent.mkdir(parents=True, exist_ok=True)
            (place / path).write_bytes(text if isinstance(text, bytes) else text.encode("utf-8"))
        git("init", "-b", "main" if name.endswith("nomaster") else "master", place)
        git("-C", place, "add", "-A", "-f")
        git("-C", place, "commit", "-m", "test")
        (git_folder / name).parent.mkdir(parents=True, exist_ok=True)
        git("clone", "--bare", place, git_folder / f"{name}.git")


def load_analyzer(settings, into):
    """Import a copy of object_analyzer.py whose settings are replaced. The real
    values, including the token, are removed from the copy."""
    source = SCRIPT.read_text(encoding="utf-8")
    lines, first, found = source.splitlines(), None, set()
    for node in ast.parse(source).body:
        names = [t.id for t in getattr(node, "targets", []) if isinstance(t, ast.Name)]
        if names and names[0] in settings:
            found.add(names[0])
            first = node.lineno - 1 if first is None else first
            for number in range(node.lineno - 1, node.end_lineno):
                lines[number] = ""
    missing = settings.keys() - found
    if missing:
        raise AssertionError(f"Settings not found in {SCRIPT.name}: {', '.join(sorted(missing))}. "
                             "Update TEST_SETTINGS if they were renamed or removed.")
    lines[first] = "; ".join(f"{name} = {value!r}" for name, value in settings.items())
    into.mkdir()
    (into / "object_analyzer.py").write_text("\n".join(lines) + "\n", encoding="utf-8")
    sys.path.insert(0, str(into))     # the analyzer's worker processes use this path too
    sys.modules.pop("object_analyzer", None)
    return importlib.import_module("object_analyzer")


def setUpModule():
    global analyzer, server, temporary, folder, console, folder_console
    os.environ["NO_PROXY"] = os.environ["no_proxy"] = "127.0.0.1"
    temporary = tempfile.TemporaryDirectory(prefix="object-analyzer-test-", ignore_cleanup_errors=True)
    unittest.addModuleCleanup(temporary.cleanup)
    folder = Path(temporary.name)
    create_repositories(folder / "source", folder / "git")
    StandInBitbucket.git_folder = folder / "git"
    server = ThreadingHTTPServer(("127.0.0.1", 0), StandInBitbucket)
    unittest.addModuleCleanup(server.server_close)
    unittest.addModuleCleanup(server.shutdown)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    analyzer = load_analyzer({
        **TEST_SETTINGS, "BITBUCKET_URL": f"http://127.0.0.1:{server.server_port}",
        "OUTPUT_FILE": str(folder / "out" / "result.xlsx"),
        "WORKING_FOLDER": str(folder / "work")}, folder / "script")
    console = run_analyzer("result", result)
    analyzer.INCLUDE_OBJECTS_OUTSIDE_FOLDERS = False
    folder_console = run_analyzer("folder", folder_result)


def run_analyzer(name, into):
    """Run everything once. Fills into with the JSON and returns the screen output."""
    analyzer.OUTPUT_FILE = str(folder / "out" / f"{name}.xlsx")
    output = io.StringIO()
    try:
        with contextlib.redirect_stdout(output):
            analyzer.main()
    except BaseException:
        print(output.getvalue())
        raise
    into.update(json.loads((folder / "out" / f"{name}.json").read_text(encoding="utf-8")))
    return output.getvalue()


def rows(sheet, **wanted):
    """Rows of a sheet whose columns have these values. '_' in a name is a space."""
    wanted = {name.replace("_", " "): value for name, value in wanted.items()}
    return [row for row in result[sheet] if all(row[name] == value for name, value in wanted.items())]


class AnalyzerTest(unittest.TestCase):
    maxDiff = None

    def one(self, sheet, repo=None, **wanted):
        found = [row for row in rows(sheet, **wanted) if repo in (None, row.get("Project/Repo"))]
        self.assertEqual(len(found), 1, f"{sheet} rows for {repo} {wanted}")
        return found[0]

    def uses(self, name, defined_in):
        return {(row["Class.function"], row["Used as"])
                for row in rows("Usage", Object=name, Defined_in=defined_in)}


# =============================================================================
# The tests
# =============================================================================

class FindingObjects(AnalyzerTest):
    def test_exactly_the_expected_objects_are_listed(self):
        self.assertEqual(sorted((row["Object"], row["Project/Repo"]) for row in result["Objects"]), sorted([
            ("BaseDto", "PAY/common"), ("RedDto", "PAY/common"), ("BlueDto", "PAY/common"),
            ("CustomerDto", "PAY/billing"), ("Money", "PAY/billing"), ("Plain", "PAY/billing"),
            ("Plain.Inner", "PAY/billing"), ("PayRequest", "PAY/billing"),
            ("PayRequest.LineVo", "PAY/billing"), ("BillService.LocalPair", "PAY/billing"),
            ("SharedDto", "PAY/dup1"), ("SharedDto", "PAY/dup2"), ("CustomerDto", "CRM/core"),
            ("Customer", "CRM/core"), ("Order", "CRM/core"), ("SixVo", "CRM/core"),
            ("FiveVo", "CRM/core"), ("Invoice", "PAY/common"), ("Shipment", "PAY/common"),
            ("Refund", "PAY/billing"), ("Lead", "CRM/core"), ("Ticket", "CRM/core"), ("AddressDto", "-"),
            ("Parcel", "PAY/common"), ("BaseModel", "-"),
            ("AddressBook", "PAY/legacy"), ("AddressBook.Builder", "PAY/legacy"),
            ("Status", "PAY/legacy"), ("Rated", "PAY/legacy"), ("Upper", "PAY/legacy"), ("Remote", "-"),
            *((name, "PAY/legacy") for name in MORE_IN_FOLDER), ("UserProfile", "CRM/core")]))

    def test_matched_rules(self):
        self.assertEqual(self.one("Objects", Object="Order")["Found by"],
                         "@Entity (jakarta.persistence.Entity); Only fields and getters/setters")
        self.assertEqual(self.one("Objects", Object="Customer")["Found by"], "@Entity")
        self.assertEqual(self.one("Objects", Object="Money")["Found by"], "Java record")
        self.assertEqual(self.one("Objects", Object="Plain")["Found by"],
                         "Only fields and getters/setters")
        self.assertEqual(self.one("Objects", Object="PayRequest")["Found by"],
                         "Name ends with Request")

    def test_classes_that_implement_a_type_ending_in_model(self):
        rule = "Implements or extends "
        for name, parent, through in [
                ("Invoice", "Model (com.x.base.Model)", ""),
                ("Shipment", "Model (com.x.base.Model)", " through Tracked"),
                ("Refund", "Model (com.x.base.Model)", " through com.x.base.Invoice"),
                ("Parcel", "ServiceModel (com.x.base.ServiceModel)", ""),
                ("Lead", "ApiDataModel (com.z.external.ApiDataModel)", ""),
                ("Ticket", "BaseModel (com.z.external.BaseModel)", "")]:
            expected = rule + parent + through
            row = self.one("Objects", Object=name)
            self.assertEqual((row["Found by"], row["Kind"]), (expected, parent.split()[0]), name)

    def test_object_count_in_the_scan_log(self):
        self.assertEqual(self.one("Scan log", "PAY/common")["Data objects"], 6)

    def test_location_and_link(self):
        row = self.one("Objects", "CRM/core", Object="CustomerDto")
        self.assertEqual(row["File:line"], "src/main/java/com/x/crm/CustomerDto.java:3")

    def test_object_without_source_is_a_dash_with_its_location(self):
        row = self.one("Objects", Object="AddressDto")
        self.assertEqual((row["Kind"], row["Project/Repo"], row["Package"]), ("-", "-", "com.y.external"))
        self.assertIn("Used at PAY/billing src/main/java/com/x/billing/BillService.java:11", row["File:line"])

    def test_tests_and_generated_code_are_skipped(self):
        for name in NOT_SCANNED:
            self.assertEqual(rows("Objects", Object=name), [], name)
        log = self.one("Scan log", "PAY/billing")
        self.assertEqual((log["Tests skipped"], log["Generated skipped"]), (2, 2))


class ModelFolderOnly(unittest.TestCase):
    """The normal setting: only what is inside a model folder is listed."""

    def objects(self):
        return {row["Object"]: row for row in folder_result["Objects"]}

    def test_everything_in_a_model_folder_and_nothing_else_is_listed(self):
        self.assertEqual(sorted((row["Object"], row["Project/Repo"]) for row in folder_result["Objects"]),
                         sorted([("AddressBook", "PAY/legacy"), ("AddressBook.Builder", "PAY/legacy"),
            ("Status", "PAY/legacy"), ("Rated", "PAY/legacy"), ("Upper", "PAY/legacy"), ("Remote", "-"),
            *((name, "PAY/legacy") for name in MORE_IN_FOLDER), ("UserProfile", "CRM/core")]))

    def test_kind_folder_and_reason(self):
        found = self.objects()
        self.assertEqual({name: row["Kind"] for name, row in found.items() if name not in MORE_IN_FOLDER}, {
            "AddressBook": "Class", "AddressBook.Builder": "Class", "Status": "Enum",
            "Rated": "Interface", "Upper": "Class", "Remote": "-"})
        self.assertEqual({row["Found by"] for row in found.values()}, {"Model folder"})
        self.assertEqual(found["Status"]["Folder"], "src/main/java/com/old/model/type")
        self.assertEqual(found["Status"]["Implements"], "com.old.model.Rated")
        self.assertEqual(found["Rated"]["Implements"], "java.io.Serializable")

    def test_enum_and_interface_fields(self):
        self.assertEqual([(row["Object"], row["Field"], row["Type"], row["Modifiers"])
                          for row in folder_result["Fields"] if row["Object"] in ("Status", "Rated")], [
            ("Rated", "MAX", "int", "static"), ("Status", "code", "int", "private final"),
            ("Status", "OPEN", "Status", "static enum constant"),
            ("Status", "CLOSED", "Status", "static enum constant")])
        self.assertEqual(self.objects()["Status"]["Fields"], 1)

    def test_usage_is_searched_outside_the_folder_too(self):
        self.assertEqual({(row["Object"], row["Class.function"], row["Used as"])
                          for row in folder_result["Usage"]}, {
            ("Status", "ModelHelper.run", "Parameter"), ("Rated", "Status (class)", "Implements"),
            ("AddressBook.Builder", "ModelHelper.run", "Created with new"),
            ("Remote", "ModelHelper.remote (field)", "Field"),
            ("UserProfile", "ProfileService.name", "Parameter")})

    def test_only_unused_objects_are_reported_as_unused(self):
        # AddressBook is used through AddressBook.Builder.
        self.assertEqual([row["Object"] for row in folder_result["Findings"]
                          if row["Finding"] == "No usage found"
                          and row["Object"] not in MORE_IN_FOLDER], ["Upper"])

    def fields(self, name):
        return {row["Field"]: row["Type"] for row in folder_result["Fields"] if row["Object"] == name}

    def test_generated_class_in_a_model_folder_is_read(self):
        self.assertEqual(self.fields("UserProfile"),
                         {"id": "Long", "username": "String", "email": "String", "active": "boolean"})
        row = next(row for row in folder_result["Objects"]
                   if (row["Object"], row["Project/Repo"]) == ("UserProfile", "PAY/legacy"))
        self.assertEqual((row["Project/Repo"], row["Fields"], row["Implements"], row["Fields check"]),
                         ("PAY/legacy", 4, "ApiDataModel", ""))
        self.assertEqual(self.fields("FromTool"), {"made": "int"})

    def test_annotated_fields_and_json_names(self):
        self.assertEqual([(row["Field"], row["JSON name"], row["Type"], row["Annotations"])
                          for row in folder_result["Fields"]
                          if (row["Object"], row["Project/Repo"]) == ("UserProfile", "CRM/core")], [
            ("id", "id", "Long", '@Valid @JsonProperty("id")'),
            ("username", "username", "String", '@Valid @JsonProperty("username")'),
            ("email", "email", "String", '@Valid @JsonProperty("email")'),
            ("active", "active", "boolean", '@Valid @JsonProperty("active")')])
        self.assertEqual({row["Field"]: row["JSON name"] for row in folder_result["Fields"]
                          if row["Object"] == "Getters"}, {
            "code": "", "map": "from_setter", "raw": "", "jsonA": "the_raw",
            "jsonB": "-", "jsonC": "", "jsonD": ""})       # jsonB is named by a constant

    def test_files_with_other_encodings_and_line_ends(self):
        self.assertEqual([self.fields(name) for name in ("Latin", "Wide", "OldMac", "Escaped")],
                         [{"pr\xe9nom": "String"}, {"wide": "String"}, {"mac": "String"}, {"abc": "String"}])
        self.assertTrue(self.objects()["OldMac"]["File:line"].endswith("OldMac.java:3"))

    def test_types_and_getter_annotations(self):
        found = self.fields("Getters")
        self.assertEqual((found["code"], found["map"], found["raw"]),
                         ("String", "java.util.Map<String , Long>", "byte[][]"))
        self.assertEqual([row["Annotations"] for row in folder_result["Fields"] if row["Field"] == "code"
                          and row["Object"] == "Getters"], ['@Column(name = "CODE") (on getter)'])

    def test_fields_check_says_what_is_not_known(self):
        found = self.objects()
        self.assertEqual(self.fields("Child"), {"own": "String", "same": "String"})
        self.assertEqual({name: found[name]["Fields check"] for name in (
            "Child", "Orphan", "Rated", "Upper", "Remote", "Status")}, {
            "Child": "The sources of parent com.dup.Parent differ in: other",
            "Orphan": "Source of parent com.z.external.Base not found, so its fields are not listed",
            "Rated": "Only constants (static fields)", "Upper": "No fields in the source of this class",
            "Remote": "Source not found", "Status": ""})

    def test_repositories_without_a_model_folder_are_shown(self):
        self.assertRegex(folder_console, r"No objects found in 5 repositories .*PAY/billing, PAY/common")


class ReadingFields(AnalyzerTest):
    def fields(self, name, repo):
        return {row["Field"]: (row["Type"], row["Declared or inherited"])
                for row in rows("Fields", Object=name) if row["Project/Repo"] == repo}

    def test_declared_and_inherited_fields(self):
        inherited = "Inherited from BaseDto [PAY/common]"
        self.assertEqual(self.fields("CustomerDto", "PAY/billing"), {
            "email": ("String", "Declared"), "name": ("String", "Declared"),
            "phone": ("String", "Declared"), "tags": ("String[]", "Declared"),
            "neverUsed": ("java.lang.String", "Declared"),
            "id": ("Long", inherited),                 # K in BaseDto<K>, Long in BaseDto<Long>
            "createdBy": ("String", inherited), "updatedBy": ("String", inherited)})

    def test_record_components(self):
        self.assertEqual({name: value[0] for name, value in self.fields("Money", "PAY/billing").items()},
                         {"amount": "java.math.BigDecimal", "currency": "String", "notes": "String..."})

    def test_annotations(self):
        self.assertEqual(self.one("Fields", Object="CustomerDto", Field="email",
                                  repo="PAY/billing")["Annotations"], "@NotNull")

    def test_static_fields_are_shown_but_not_counted(self):
        self.assertIn("serialVersionUID", self.fields("BaseDto", "PAY/common"))
        self.assertEqual(self.one("Objects", Object="BaseDto")["Fields"], 3)

    def test_inheritance_across_repositories(self):
        row = self.one("Objects", "PAY/billing", Object="CustomerDto")
        self.assertEqual(row["Inheritance"], "BaseDto<Long> [PAY/common]")
        self.assertEqual((row["Fields"], row["Inherited fields"]), (8, 3))


class FindingUsage(AnalyzerTest):
    def test_every_kind_of_use(self):
        self.assertEqual(self.uses("CustomerDto", "PAY/billing"), {
            ("BillService.cached (field)", "Field"), ("BillService.cached (field)", "Created with new"),
            ("BillService.find", "Return type"), ("BillService.find", "Local variable"),
            ("BillService.find", "Static call"), ("BillService.find", "Cast"),
            ("BillService.find", "instanceof"), ("BillService.find", "Method reference"),
            ("Broken.x (field)", "Field"), ("Use.compare", "Parameter")})

    def test_same_name_is_resolved_by_import_and_full_name(self):
        self.assertEqual(self.uses("CustomerDto", "CRM/core"), {("Use.compare", "Parameter")})
        row = self.one("Objects", "CRM/core", Object="CustomerDto")
        self.assertEqual((row["Used in functions"], row["Used elsewhere"]), (1, 0))

    def test_builder_counts_as_use_of_its_object(self):
        self.assertEqual(self.uses("PayRequest", "PAY/billing"), {("BillService.pay", "Created with new")})

    def test_static_import_of_nested_class(self):
        self.assertEqual(self.uses("PayRequest.LineVo", "PAY/billing"), {
            ("BillService.line", "Parameter"),        # import static ...PayRequest.*
            ("Use.line (field)", "Field")})           # import static ...PayRequest.LineVo

    def test_local_record_and_anonymous_class(self):
        self.assertEqual(self.uses("BillService.LocalPair", "PAY/billing"),
                         {("BillService.find", "Local variable"), ("BillService.find", "Created with new")})
        self.assertEqual(self.uses("Plain.Inner", "PAY/billing"), {("BillService.find", "Created with new")})

    def test_type_variable_is_not_a_use(self):
        self.assertEqual([row for row in result["Usage"] if "typeVariable" in row["Class.function"]], [])

    def test_two_possible_sources_are_unclear_and_not_guessed(self):
        self.assertEqual(self.uses("SharedDto", "Several sources: PAY/dup1, PAY/dup2"),
                         {("Use.shared (field)", "Field")})
        for repo in ("PAY/dup1", "PAY/dup2"):
            row = self.one("Objects", repo, Object="SharedDto")
            self.assertEqual((row["Used in functions"], row["Used elsewhere"], row["Unclear uses"]), (0, 0, 1))


class ComparingObjects(AnalyzerTest):
    def test_compare_lists_every_pair_that_shares_more_than_5_fields(self):
        # Not listed: 5 shared fields (FiveVo), the same name with 5 shared fields (CustomerDto)
        # or 3 (SharedDto), and fields shared only through the same parent class.
        self.assertEqual([(row["Object A"], row["Repo A"], row["Object B"], row["Repo B"], row["Shared fields"])
                          for row in result["Compare"]], [("Customer", "CRM/core", "SixVo", "CRM/core", 6)])

    def test_compare_details(self):
        row = self.one("Compare", Object_A="Customer")
        self.assertEqual(row["Shared field names"], "f1, f2, f3, f4, f5, f6")
        self.assertEqual(row["Only in A"], "id, orders")
        self.assertEqual(row["Only in B"], "g1, g2, g3, g4, g5")
        self.assertEqual(row["Type conflicts"], "f1: String vs Long")
        self.assertAlmostEqual(row["Overlap"], 6 / 13, places=4)

    def test_groups(self):
        groups = {}
        for row in result["Objects"]:
            if row["Group"]:
                groups.setdefault(row["Group"], set()).add((row["Object"], row["Project/Repo"]))
        self.assertEqual(sorted(map(sorted, groups.values())), [
            [("CustomerDto", "CRM/core"), ("CustomerDto", "PAY/billing")],
            [("SharedDto", "PAY/dup1"), ("SharedDto", "PAY/dup2")],
            [("UserProfile", "CRM/core"), ("UserProfile", "PAY/legacy")]])

    def test_fast_pair_search_finds_the_same_as_comparing_everything(self):
        names = "abcdefgh"
        objects = [type("Item", (), {"fields": {
            n: (None, number, "") for bit, n in enumerate(names) if number >> bit & 1}})()
            for number in range(1, 256)]
        similar = set(analyzer.candidate_pairs(objects, analyzer.similar_enough))
        expected = set()
        for i, a in enumerate(objects):
            for j in range(i + 1, len(objects)):
                x, y = a.fields.keys(), objects[j].fields.keys()
                if len(x & y) >= 3 and len(x & y) / len(x | y) >= 0.7:
                    self.assertIn((i, j), similar)
                if len(x & y) > 5:
                    expected.add((i, j))
        place = {id(item): i for i, item in enumerate(objects)}
        pairs, left_out = analyzer.pairs_to_compare(objects)
        self.assertEqual({(place[id(a)], place[id(b)]) for a, b in pairs}, expected)
        self.assertEqual((len(pairs), left_out), (len(expected), 0))
        self.addCleanup(setattr, analyzer, "MAX_COMPARE_ROWS", analyzer.MAX_COMPARE_ROWS)
        analyzer.MAX_COMPARE_ROWS = 10
        pairs, left_out = analyzer.pairs_to_compare(objects)
        self.assertEqual((len(pairs), left_out), (10, len(expected) - 10))
        self.assertTrue(all(len(a.fields.keys() & b.fields.keys()) == 7 for a, b in pairs[:8]))


class Findings(AnalyzerTest):
    def found(self, finding):
        return {(row["Object"], row["Project/Repo"]) for row in rows("Findings", Finding=finding)}

    def test_findings(self):
        self.assertEqual(self.found("Exact duplicate"), {
            ("SharedDto", "PAY/dup1"), ("SharedDto", "PAY/dup2"),
            ("UserProfile", "CRM/core"), ("UserProfile", "PAY/legacy")})
        self.assertEqual(self.found("Same name, different fields"),
                         {("CustomerDto", "PAY/billing"), ("CustomerDto", "CRM/core")})
        self.assertEqual(self.found("No usage found"), {
            ("Money", "PAY/billing"), ("Customer", "CRM/core"),       # Plain.Inner is used, so not Plain
            ("RedDto", "PAY/common"), ("BlueDto", "PAY/common"), ("SixVo", "CRM/core"),
            ("FiveVo", "CRM/core"), ("Shipment", "PAY/common"), ("Refund", "PAY/billing"),
            ("Upper", "PAY/legacy"), ("Parcel", "PAY/common"), ("Lead", "CRM/core"), ("Ticket", "CRM/core"),
            *((name, "PAY/legacy") for name in MORE_IN_FOLDER if name != "UserProfile"),
            ("UserProfile", "CRM/core")})
        self.assertEqual(self.found("Large object"),
                         {("Customer", "CRM/core"), ("CustomerDto", "PAY/billing"),
                          ("SixVo", "CRM/core"), ("FiveVo", "CRM/core")})

    def test_unused_fields(self):
        details = [row["Detail"].split(":")[0] for row in rows(
            "Findings", Finding="Field not used outside its file", Object="CustomerDto")
            if row["Project/Repo"] == "PAY/billing"]
        self.assertEqual(sorted(details), ["neverUsed", "tags"])     # email, name, phone are used


class RunningTheQueue(AnalyzerTest):
    def test_scan_log_shows_every_repository(self):
        self.assertEqual({row["Project/Repo"]: row["Status"] for row in result["Scan log"]}, {
            "PAY/common": "Scanned", "PAY/billing": "Scanned", "PAY/dup1": "Scanned",
            "PAY/dup2": "Scanned", "PAY/empty": "Scanned", "PAY/legacy": "Scanned", "CRM/core": "Scanned",
            "CRM/nomaster": "Failed", "MISSING": "Failed"})
        self.assertIn("master not found", self.one("Scan log", "CRM/nomaster")["Detail"])
        self.assertIn("404", self.one("Scan log", "MISSING")["Detail"])

    def test_problems_are_shown_on_screen(self):
        self.assertIn("WARNING: 2 could not be scanned", console)
        self.assertRegex(console, r"CRM/nomaster: .*master not found")
        self.assertRegex(console, r"MISSING: .*404")
        self.assertIn("PAY/billing: 1 Java files could not be fully read", console)

    def test_syntax_errors_are_reported(self):
        self.assertEqual(self.one("Scan log", "PAY/billing")["Syntax error files"],
                         ["src/main/java/com/x/billing/Broken.java"])

    def test_checkout_is_deleted_before_the_next_repository(self):
        place = folder / "one-repository"
        place.mkdir()
        repo = analyzer.Bitbucket().repositories("PAY/billing")[0]
        done = analyzer.process_repository(repo, 1, place, threading.Event())
        self.assertEqual(done["status"], "Scanned")
        self.assertEqual([path.name for path in place.iterdir()], ["index-1.gz"])

    def test_nothing_is_left_in_the_working_folder(self):
        self.assertEqual(list((folder / "work").iterdir()), [])

    def test_token_is_not_in_the_output(self):
        self.assertNotIn(TOKEN, console)
        self.assertNotIn(TOKEN, json.dumps(result))

    def test_bitbucket_is_only_read(self):
        for method, path, query in StandInBitbucket.requests_seen:
            self.assertTrue(method == "GET" or path.endswith("/git-upload-pack"), (method, path))
            self.assertNotIn("receive-pack", path + query)

    def test_redirects_are_not_followed(self):
        with self.assertRaisesRegex(analyzer.AnalyzerError, "redirected"):
            analyzer.Bitbucket().repositories("MOVED")

    def test_missing_configuration_is_refused(self):
        original = analyzer.BITBUCKET_TOKEN
        self.addCleanup(setattr, analyzer, "BITBUCKET_TOKEN", original)
        analyzer.BITBUCKET_TOKEN = "PUT-YOUR-TOKEN-HERE"
        with self.assertRaisesRegex(analyzer.AnalyzerError, "BITBUCKET_TOKEN"):
            analyzer.check_configuration()


class StartingUp(AnalyzerTest):
    def start_with_package(self, code):
        """Start the analyzer with a stand-in for the tree_sitter package."""
        with tempfile.TemporaryDirectory() as place:
            (Path(place) / "tree_sitter").mkdir()
            (Path(place) / "tree_sitter" / "__init__.py").write_text(code)
            done = subprocess.run([sys.executable, str(folder / "script" / "object_analyzer.py")],
                                  env=dict(os.environ, PYTHONPATH=place), capture_output=True, text=True)
        self.assertEqual(done.returncode, 1)
        self.assertNotIn("Traceback", done.stderr)
        self.assertRegex(done.stderr, r'"\S.*" -m pip install')
        return done.stderr

    def test_package_without_its_compiled_part_is_explained(self):
        message = self.start_with_package("from ._binding import Language, Parser")
        self.assertIn("No module named 'tree_sitter._binding'", message)
        self.assertIn("compiled part does not work", message)

    def test_compiled_part_that_fails_to_load_shows_the_reason(self):
        message = self.start_with_package("raise ImportError('DLL load failed', name='tree_sitter._binding')")
        self.assertIn("DLL load failed", message)
        self.assertIn("compiled part does not work", message)


class WritingExcel(AnalyzerTest):
    @classmethod
    def setUpClass(cls):
        from openpyxl import load_workbook
        cls.book = load_workbook(folder / "out" / "result.xlsx")

    def test_excel_has_the_same_rows_as_the_json(self):
        self.assertEqual(self.book.sheetnames, ["Objects", "Fields", "Usage", "Compare", "Findings"])
        for sheet in self.book:
            header, *body = sheet.iter_rows(values_only=True)
            expected = [[row[name] for name in header] for row in result[sheet.title]]
            blank = lambda table: [["" if value is None else value for value in row] for row in table]
            self.assertEqual(blank(body), blank(expected), sheet.title)

    def test_similar_objects_are_highlighted(self):
        for row in self.book["Objects"].iter_rows(min_row=2):
            self.assertEqual(row[1].fill.fill_type == "solid", row[0].value is not None, row[1].value)

    def test_locations_link_to_bitbucket(self):
        cells = next(row for row in self.book["Objects"].iter_rows(min_row=2)
                     if (row[1].value, row[4].value) == ("Order", "CRM/core"))
        self.assertRegex(cells[-1].hyperlink.target,
                         r"/projects/CRM/repos/core/browse/src/main/java/com/x/crm/Order\.java\?at=\w{40}#1$")


if __name__ == "__main__":
    unittest.main(verbosity=2)
