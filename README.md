![version](https://img.shields.io/badge/version-20%2B-E23089)
![platform](https://img.shields.io/static/v1?label=platform&message=mac-intel%20|%20mac-arm%20|%20win-64&color=blue)
[![license](https://img.shields.io/github/license/miyako/xlsx-editor)](LICENSE)
![downloads](https://img.shields.io/github/downloads/miyako/xlsx-editor/total)

# xlsx-editor
Tool to set spreadsheet cells values (namespace: `XLSX`)

Using [umya-spreadsheet](https://crates.io/crates/umya-spreadsheet/)

## abstract

basically `XSLX+JSON=XSLX`

## features

* set value (date, number, boolean, text, null=`""`)
* set formula (ex. `SUM(A1:A10)`)
* set format
* set styles
* batch process
* asynchronous function call (requires worker or dialog)
* GitHub Action CI/CD
* dependcy manager

## executables

the component includes prebuilt executables; nothing else needs to be installed.

| platform | architecture | note |
| --- | --- | --- |
| macOS | universal (arm64 + x86_64) | |
| Windows | x86_64 | the C runtime is statically linked; no Visual C++ redistributable required |

the Windows executable must be an `x86_64` build. a Windows ARM64 build cannot start on x86_64 Windows; the worker then fails with "the pipe has been closed".

to rebuild the Windows executable from source on macOS:

```sh
brew install mingw-w64
rustup target add x86_64-pc-windows-gnu

cd rust/xlsx-editor
RUSTFLAGS="-C target-feature=+crt-static" cargo build --release --target x86_64-pc-windows-gnu
cp target/x86_64-pc-windows-gnu/release/xlsx-editor.exe \
	../../xlsx-editor/Resources/bin/Windows/
```

```4d
/*
	
	an existing spreadsheet template;
	you may create one with Microsoft Excel
	a blank spreadsheet is used if omitted
	 
*/
var $templateFile : 4D.File
$templateFile:=File("/DATA/sample.xlsx")

/*
	
	suppose we want to set values in the sheet #1
	which is titled "TEST"
	D10, D12 D14
	setup the data object like so:
	
*/

var $values : Object

$values:={}

$values.TEST:={}
$values.TEST.D10:="miyako"
$values.TEST.D12:="kesuke.miyako@4d.com"
$values.TEST.D14:=!1974-09-22!  //simple value
$values.TEST.D14:={value: !1974-09-22!; format: "dd-mm-yyyy"}  //value with format specifier

$values.TEST.A1:=1.23456
$values.TEST.A2:=2.34567
$values.TEST.A3:=3.45678

/*
	
	applications like Microsoft Excel automatically recalculate formula when a file is opening
	but you should set the values beforehand if the spreadsheet is to be parsed directly
	
*/

$values.TEST.A4:={formula: "SUM(A1:A3)"; format: "0.00"; value: $values.TEST.A1+$values.TEST.A2+$values.TEST.A3}

$values.TEST.A5:={\
value: "I have style y'all"; \
bold: True; \
italic: True; \
size: 14; \
font: "Arial"; \
stroke: "FFFF0000"; \
fill: "FFFFFF00"; \
halign: "center"; \
valign: "center"; \
left: {style: "thin"; color: "FF0000FF"}; \
right: {style: "thin"; color: "FF0000FF"}; \
top: {style: "double"; color: "FF00FF00"}; \
bottom: {style: "double"; color: "FF00FF00"}}

/*
	
	border styles
	
	"none" (default)
	"thin"
	"medium"
	"thick"
	"dashed"
	"dotted"
	"double"
	"hair"
	"mediumDashed"
	"dashDot"
	"mediumDashDot"
	
*/

var $outputFile : 4D.File
$outputFile:=Folder(fk desktop folder).file("test.xlsx")

var $XLSX : cs.XLSX
$XLSX:=cs.XLSX.new()

/*
	
	1 pass: use object
	
	onData() is called for stdOut stream
	onDataError() is called for stdErr stream
	onResponse() is called when the export is complete
	
*/

$XLSX.update({file: $templateFile; values: $values; output: $outputFile})

/*
	
	3 passes: use collection of objects
	
	you can safely run this in a non-worker process
	you may stop receiving callbacks but workers will complete silently
	
*/

If (True)
	$XLSX.update([\
	{file: $templateFile; values: $values; output: Folder(fk desktop folder).file("1.xlsx")}; \
	{file: $templateFile; values: $values; output: Folder(fk desktop folder).file("2.xlsx")}; \
	{file: $templateFile; values: $values; output: Folder(fk desktop folder).file("3.xlsx")}])
End if 
```

