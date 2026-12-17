# Reports from an assignment

An assignment is a methodical document: prose, a task list, code listings and
screenshots of an IDE or a console. The report is a Russian lab report in the
shape the examples use:

```
1. Задание
2. Краткая теория
3. Ход работы
4. Код и пояснения
5. Выводы
```

The pipeline turns one into the other in four stages. Each stage is small
enough for the bundled 3B model, and each leaves a record the next stage can
check.

```
assignment.pdf / .docx
  → read      pdf.read, pdf.images / DOCX  text, tasks, listings, pictures
  → do        code.write, code.run        sources, compile result, console
  → compose   report spec                 sections and blocks
  → build     report.build                report.docx
  → check     report.check                docx against spec and files
```

PDF pages and pictures come from `pdf.read` and `pdf.images`. A DOCX
methodic is read with python-docx: paragraphs are text in document order,
table rows stay in place as `a | b` lines, paragraphs set in a monospace font
or shaped like code (indented, or ending in `;`, `{`, `}`) are joined into a
listing, and pictures are saved as `evidence/assignment/docxNN_M.ext`, where
`NN` counts explicit page breaks before the picture. Tasks, theory and
listings come from the same parser for both formats: numbered items, `Шаг N.`
and `Step N.` are tasks, a numbered section heading (`1. Задание`,
`2. Краткая теория`, …) is not, and dash bullets under `1. Задание` are
tasks. When a theory section exists, only its paragraphs are read (up to
four); otherwise prose outside tasks, tables and code is used.

## Tools

| tool | actions |
|------|---------|
| `pdf` | `read`, `images`, `inspect` |
| `code` | `write`, `run`, `browser` |
| `report` | `build`, `check`, `append_section`, `from_assignment` |

`code.run` takes any command, a working directory and a timeout, and returns
the real stdout, stderr and exit code. It also writes `evidence/run-NN.log`.
It runs the child in its own process group and kills the group on timeout,
caps each output stream at 200,000 characters, and removes variables with
secret-looking names (`KEY`, `TOKEN`, `SECRET`, `PASSWORD`, `CREDENTIAL`,
`AUTH`) and `LLM_*` from the child environment. Code taken from a methodic is untrusted: `code.run` refuses it
unless `allow_untrusted=True` or `OFFICE_AGENT_ALLOW_UNTRUSTED=1` is set, and
the report CLI asks for `--allow-code`.

`code.browser` saves a page screenshot when Playwright is installed:

```bash
pip install playwright
playwright install chromium
playwright install-deps chromium   # Linux: system libraries and fonts
```

It opens a local `path` or a web `url`, waits `wait_ms`, and saves a PNG.
The picture is a real screenshot, so it can go into an `image` block.

The Java stage adds jar files in `jobs/<job>/lib/` to the `javac` and `java`
classpath for both standalone programs and the server/client pair. Packaged
classes run under their full package name. When there is no server and client
pair, every class with a `main` method is run, one after another, with its
output kept in `evidence/program.out` or `evidence/program-<Class>.out`.
A listing that opens more blocks than it closes gets the missing `}` at its
end; the report says so, instead of passing the completed file off as a copy
of the methodic.

For a SQL lab, connection settings can override the values in the Java
source without editing the methodic. Put them in `jobs/<job>/job.json`:

```json
{"db": {"host": "10.0.13.224", "port": 1433,
        "user": "stud", "password": "stud", "database": "northwind"}}
```

or pass `--db-host`, `--db-port`, `--db-user`, `--db-password`, `--db-name`
(or `REPORT_DB_HOST`, `REPORT_DB_PORT`, `REPORT_DB_USER`,
`REPORT_DB_PASSWORD`, `REPORT_DB_DATABASE`). Later sources win: `job.json`,
then environment, then CLI. The pipeline updates `setServerName`,
`setPortNumber`, `setUser`, `setPassword`, `setDatabaseName` and JDBC URLs,
then runs the program. The report names the changed fields but hides the
password.

## OCR

Pictures from the methodic are also read with OCR (`rapidocr` and
`onnxruntime`, both offline). A picture can add a Java class listing that the
text does not have. The listing must contain a class declaration, a method,
and balanced braces; a class name already in the text is kept from the text.
The box rebuild drops the IDE project tree and line-number gutter left of the
code column, joins split boxes, rebuilds indentation, removes NetBeans
parameter hints such as `(port: SERVER_PORT)`, and restores a class opening
brace that OCR read as `f` or dropped. A closing brace on its own line is
often read as `{` by the OCR model, so such a line is set by the code around
it. Raw OCR text is saved in `evidence/ocr/`, and the report says that the
listing came from a screenshot and its page. Unclear or partial fragments are
skipped.

When a picture shows a different version of a class that is already in the
text, it is kept in `ocr_variants` instead of being compiled. The report notes
that the methodic has another version on a screenshot and that the text
listing was used for the run. A clipped screenshot version is marked
incomplete and is never compiled. A picture that is the source of a listing
or a variant is placed in section 4 with a caption that says it is a methodic
screenshot; other methodic pictures are not inserted as if they were run
results.

## Model prose

`compose` accepts an optional model client. When an AI provider is configured
(and `--no-ai` is not passed), the model writes the theory, explanations and
conclusions as JSON from the methodic text and the real evidence. The reply is
checked: placeholders are rejected, each list is limited to short paragraphs,
and any text in guillemets must copy the console output or methodic text.
Model conclusions must keep the real compile exit code and the real console
result, including an encoding error when the output has one. A mention of
`writeBytes` or a character encoding name alone is not an encoding-error
marker; the text must say that the encoding is wrong or broken. Otherwise the
conclusions are rejected and the deterministic conclusions from the evidence
are used. Accepted model conclusions are added after those deterministic
conclusions, so the compile and console evidence is never replaced. An
invalid reply, a network error or a missing provider falls back to the
deterministic Russian text from the brief and evidence.

## The report spec

A report is data, not prose:

```json
{
  "title": ["Лабораторная работа №7"],
  "setup": {"preset": "report"},
  "sections": [
    {"heading": "1. Задание", "blocks": [
      {"type": "paragraph", "text": "…"},
      {"type": "bullet_list", "items": ["…"]}
    ]},
    {"heading": "4. Код и пояснения", "blocks": [
      {"type": "code", "path": "work/SocketServer.java",
       "caption": "java/SocketServer.java"},
      {"type": "console", "text": "…", "command": "java -cp classes SocketServer"}
    ]}
  ]
}
```

Blocks are the Word elements plus `code`, `console`, `caption` and `image`.
Captions number themselves: «Рисунок 1. …», «Таблица 1 — …», «Листинг 1 — …».
The `report` preset gives Times New Roman 14, 1.5 spacing, a 1.25 cm indent,
GOST margins and page numbers.

## What the check enforces

`report.check` reads the finished docx back and compares it with the spec:

- the title lines match the spec and come first;
- every section heading is present, in order;
- every code and console line matches its source, in order — not only the
  first and last lines;
- a console block matches its `evidence_path` file when one is recorded;
- a console command is present in the document;
- a code block marked `source: "ocr"` has the OCR note and its page;
- every picture exists and its caption is in the document;
- captions are numbered without gaps;
- no placeholder (`TODO`, `{{`, `заполнить`) survived.

A failure is a normal result: the repair loop can fix the spec and build
again.

## The stop rule

The pipeline never writes a report about a run that did not happen. When the
assignment shows no complete Java class in its text or pictures, when there
is no JDK, when the code does not compile, when the code run is not confirmed
with `--allow-code`, or when the program reports that its database server is
unreachable, it stops and prints the reason. A picture needs OCR
(`pip install rapidocr onnxruntime`) and must show the whole class clearly.
A DataLens dashboard methodic stops with a message saying it is a DataLens
task, not a Java program, so no empty report is written. A SQL methodic with
no Java listing says to add the listing and the JDBC driver jar.

## Running it

Command line (the same subcommand also works with `scripts/assignment_report.py`):

```bash
export JAVA_HOME=/path/to/jdk
python run.py report \
  --assignment "Лабораторная работа ....pdf" \
  --job jobs/socket-lab \
  --out jobs/socket-lab/output/report.docx \
  --allow-code --no-ai
```

From a plan or tool call, use `report.from_assignment(assignment, job,
output_path, allow_untrusted=True, db={...})`.

In the desktop window, choose the methodic `.docx` or `.pdf` and press
**Run**. A methodic file is detected by its lab title plus Java code, `Шаг 1`
steps or SQL Server; ordinary briefs still go through the planner. Choosing
the methodic and pressing Run is the confirmation to run its code.

For the SQL Server lab, put the Microsoft JDBC driver jar in the job's `lib/`
folder first:

```bash
mkdir -p jobs/sql-lab/lib
curl -L -o jobs/sql-lab/lib/mssql-jdbc-12.4.2.jre11.jar \
  https://repo1.maven.org/maven2/com/microsoft/sqlserver/mssql-jdbc/12.4.2.jre11/mssql-jdbc-12.4.2.jre11.jar
```

The job folder keeps `work/` (sources), `lib/` (driver jars), `classes/`,
`evidence/` (console output, run logs, pictures from the assignment, OCR
text), `job.json` (optional database settings) and `report-spec.json`.
