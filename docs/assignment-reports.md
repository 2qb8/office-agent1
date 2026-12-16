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
listings come from the same parser for both formats: numbered items are
tasks, a numbered section heading (`1. Задание`, `2. Краткая теория`, …) is
not, and dash bullets under `1. Задание` are tasks.

## Tools

| tool | actions |
|------|---------|
| `pdf` | `read`, `images`, `inspect` |
| `code` | `write`, `run`, `browser` |
| `report` | `build`, `check`, `append_section` |

`code.run` takes any command, a working directory and a timeout, and returns
the real stdout, stderr and exit code. It also writes `evidence/run-NN.log`.
`code.browser` saves a page screenshot when Playwright is installed:

```bash
pip install playwright
playwright install chromium
playwright install-deps chromium   # Linux: system libraries and fonts
```

It opens a local `path` or a web `url`, waits `wait_ms`, and saves a PNG.
The picture is a real screenshot, so it can go into an `image` block.

The Java stage adds jar files in `jobs/<job>/lib/` to the `javac` and `java`
classpath, so a driver jar goes there, not into the project. When there is no
server and client pair, it runs the first class with a `main` method and keeps
its output in `evidence/program.out`. A listing that opens more blocks than
it closes gets the missing `}` at its end; the report says so, instead of
passing the completed file off as a copy of the methodic.

Pictures from the methodic are also read with OCR (`rapidocr` and
`onnxruntime`, both offline). A picture can add a Java class listing that the
text does not have. The listing must contain a class declaration, a method,
and balanced braces; a class name already in the text is kept from the text.
A closing brace on its own line is often read as `{` by the OCR model, so
such a line is set by the code around it. Raw OCR text is saved in
`evidence/ocr/`, and the report says that the listing came from a screenshot
and its page. Unclear or partial fragments are skipped.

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

- every section heading is present, in order;
- every listing matches the file it came from;
- every picture exists on disk;
- captions are numbered without gaps;
- no placeholder (`TODO`, `{{`, `заполнить`) survived.

A failure is a normal result: the repair loop can fix the spec and build
again.

## The stop rule

The pipeline never writes a report about a run that did not happen. When the
assignment shows no complete Java class in its text or pictures, when there
is no JDK, when the code does not compile, or when the program reports that
its database server is unreachable, it stops and prints the reason. A picture
needs OCR (`pip install rapidocr onnxruntime`) and must show the whole class
clearly.

## Running it

```bash
export JAVA_HOME=/path/to/jdk
python scripts/assignment_report.py \
  --assignment "Лабораторная работа ....pdf" \
  --job jobs/socket-lab \
  --out jobs/socket-lab/output/report.docx
```

For the SQL Server lab, put the Microsoft JDBC driver jar in the job's `lib/`
folder first:

```bash
mkdir -p jobs/sql-lab/lib
curl -L -o jobs/sql-lab/lib/mssql-jdbc-12.4.2.jre11.jar \
  https://repo1.maven.org/maven2/com/microsoft/sqlserver/mssql-jdbc/12.4.2.jre11/mssql-jdbc-12.4.2.jre11.jar
```

The job folder keeps `work/` (sources), `lib/` (driver jars), `classes/`,
`evidence/` (console output, run logs, pictures from the assignment, OCR
text) and `report-spec.json`.
