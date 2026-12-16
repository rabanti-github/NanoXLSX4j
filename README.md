# NanoXLSX4j

## Modular development build

The 3.x development build uses Java 21 and Maven. Use
`ch.rabanti.nanoxlsx4j.reader.WorkbookReader` to load XLSX files and
`ch.rabanti.nanoxlsx4j.writer.WorkbookWriter` to save them. Update existing
`reader.WorkbookReader` imports to the new Reader package.

```java
import java.nio.file.Path;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.writer.WorkbookWriter;

Workbook workbook = WorkbookReader.load("input.xlsx");
WorkbookWriter.saveAs(workbook, Path.of("output.xlsx"));
```

Core, Reader, and Writer each have unit tests in their own `src/test/java`.
Tests that use both facades live in `nanoxlsx4j-roundtrip-tests/src/test/java`.

### Maven dependencies for 3.x

For a published 3.x release, use the `ch.rabanti:nanoxlsx4j` metapackage to
bring in Core, Reader, and Writer. This declaration uses `3.0.0` as the
release version.

```xml
<dependency>
    <groupId>ch.rabanti</groupId>
    <artifactId>nanoxlsx4j</artifactId>
    <version>3.0.0</version>
</dependency>
```

On the module path, declare `requires ch.rabanti.nanoxlsx4j;`. To use only
the workbook model, depend on `nanoxlsx4j-core`. For read-only or write-only
applications, depend on `nanoxlsx4j-reader` or `nanoxlsx4j-writer` respectively.
Both bring in Core automatically. Use the same version for each artifact you
declare. The reactor parent and round-trip tests are local build projects.

### Running tests in IntelliJ IDEA

Open the root `pom.xml` as a Maven project. Select one of the shared
configurations from the run selector and start it with **Run**.

| IntelliJ configuration | Command from the repository root | Result |
| --- | --- | --- |
| **All tests** | `mvn clean test` | Runs all four test modules through Maven Surefire. |
| **All tests with coverage** | `mvn clean verify -Pcoverage` | Runs all four test modules and generates the aggregate JaCoCo report. |

Each module writes its results to `target/surefire-reports/`. Check these
results if IntelliJ's JUnit runner reports a different skip count.

Open `nanoxlsx4j-roundtrip-tests/target/site/jacoco-aggregate/index.html`
in a browser for line and branch coverage by module, package, and class. The
report includes code exercised by the round-trip tests. The same directory
contains `jacoco.xml`.

### Building and publishing a 3.x release

Run either command from the reactor root.

| Workflow | Command | Result |
| --- | --- | --- |
| Local release | `mvn -Plocal-release` | Runs `clean install` and installs the four library artifacts at the current project version into `~/.m2/repository` or your configured local Maven repository. Works with snapshot and release versions. |
| Public release | `mvn -Pmaven-release clean deploy` | Builds and signs the four artifacts, uploads one bundle to Maven Central, and waits for validation. |

#### Maven Central setup

Use Maven 3.9 or 3.10 with JDK 21 or newer. Set the reactor and all child
parent versions to the same non-snapshot release version. Configure your
Central Portal token as the username and password of the `central` server
in your local Maven `settings.xml`. Make the signing key available to GnuPG
and publish its public key to a keyserver supported by Central. Supply the
key passphrase through the GnuPG agent or the `MAVEN_GPG_PASSPHRASE`
environment variable. [Central Portal Maven setup](https://central.sonatype.org/publish/publish-portal-maven/#credentials) · [Central signing requirements](https://central.sonatype.org/publish/requirements/#sign-files-with-gpgpgp)

When validation passes, review the deployment and select **Publish** in
Central Portal.

To build and inspect the signed bundle locally, use
`mvn -Pmaven-release -Dcentral.skipUpload=true clean deploy`. The ZIP is
written to `target/central-publishing/central-bundle.zip`.

## Published 2.x releases

![Maven Central Version](https://img.shields.io/maven-central/v/ch.rabanti/nanoxlsx4j)
 ![GitHub license](https://img.shields.io/github/license/rabanti-github/picoXlsx4j.svg) [![FOSSA Status](https://app.fossa.com/api/projects/git%2Bgithub.com%2Frabanti-github%2FNanoXLSX4j.svg?type=shield&issueType=license)](https://app.fossa.com/projects/git%2Bgithub.com%2Frabanti-github%2FNanoXLSX4j?ref=badge_shield&issueType=license)

NanoXLSX4j is a small Java library to create and read XLSX files (Microsoft Excel 2007 or newer) in an easy and native way. The library is originated form [PicoXLSX4j](https://github.com/rabanti-github/PicoXLSX4j) and has basic support of reading spreadsheets. PicoXLSX4j and thus NanoXLSX4j are direct ports of [PicoXLSX for C#](https://github.com/rabanti-github/PicoXLSX)

* No need for an installation of Microsoft Office
* No need for Office interop/DCOM or other bridging libraries
* No need for 3rd party libraries
* Pure usage of standard JRE

Project website: [https://picoxlsx.rabanti.ch](https://picoxlsx.rabanti.ch)

## Modules

* NanoXLSX4l.Lib : Contains the actual library as basis for the Maven artefact
* NanoXLSX4j.Demo : Contains usage examples of the library

See the **[Change Log](https://github.com/rabanti-github/NanoXLSX4j/blob/master/Changelog.md)** for recent updates.

## What's new in version 2.x

There are some additional functions for workbooks and worksheets, as well as support of further data types.
The biggest change is the full capable reader support for workbook, worksheet and style information. Also, all features are now fully unit tested. This means, that nanoXLSX is no longer in Beta state. Some key features are:

* Full reader support for styles
* Copy functions for worksheets
* Advance import options for the reader
* Several additional checks, exception handling and updated documentation

## Road map
Version 2.x of NanoXLSX4j was completely overhauled and a high number of (partially parametrized) unit tests with a code coverage of >97% were written to improve the quality of the library.
However, it is not planned as a LTS version. The upcoming v3.x is supposed to introduce some important functions, like in-line cell formatting, better formula handling and additional worksheet features.
Furthermore, it is planned to introduce more modern OOXML features like the SHA256 implementation of worksheet passwords.

## Reader Support

The reader of NanoXLS4j follows the principle of "What You Can Write Is What You Can Read". Therefore, all information about workbooks, worksheets, cells and styles that can be written into an XLSX file by NanoXLSX, can also be read by it.
There are some limitations:

* A workbook or worksheet password cannot be recovered, only its hash
* Information that is not supported by the library will be discarded
* There are some approximations for floating point numbers. These values (e.g. pane split widths) may deviate from the originally written values
* Numeric values are cast to the appropriate Java types with the best effort. There are import options available to enforce specific types
* No support of other objects than spreadsheet data at the moment
* Due to the potential high complexity, custom number format codes are currently not automatically escaped on writing or un-escaped on reading

## Requirements

NanoXLSX4j was initially created with Java 8 and currently build with OpenJDK 11
The only requirement for development is an up-to-date Java environment (OpenJDK 11 or higher recommended)

## Installation

### As JAR

Simply place the NanoXLSX4j jar file (e.g. **nanoxlsx4j-2.5.2.jar**) into the lib folder of your project and create a library reference to it in your IDE.

### As source files

Place all .java files from the NanoXLSX4j [source folder](https://github.com/rabanti-github/NanoXLSX4j/tree/master/NanoXLSX4j.Lib/src/main/java/ch/rabanti/nanoxlsx4j) into your project. The folder structure defines the packages. Please use refactoring if you want to relocate the files.

### Maven

Add the following information to your POM file within the ```<dependencies>``` tag:

```xml
<dependency>
    <groupId>ch.rabanti</groupId>
    <artifactId>nanoxlsx4j</artifactId>
    <version>2.5.7</version>
</dependency>
```

**Important:** The version number may change.
Please see the version number of Maven Central [![Maven Central](https://maven-badges.herokuapp.com/maven-central/ch.rabanti/nanoxlsx4j/badge.svg)](https://maven-badges.herokuapp.com/maven-central/ch.rabanti/nanoxlsx4j)
 or check the [Change Log](https://github.com/rabanti-github/NanoXLSX4j/blob/master/Changelog.md) for the most recent version. The keywords ```LATEST```  and ```RELEASE``` are only valid in Maven 2, not 3 and newer.

## Usage

### Quick Start (shortened syntax)

```java
 Workbook workbook = new Workbook("myWorkbook.xlsx", "Sheet1");         // Create new workbook with a worksheet called Sheet1
 workbook.WS.value("Some Data");                                        // Add cell A1
 workbook.WS.formula("=A1");                                            // Add formula to cell B1
 workbook.WS.down();                                                    // Go to row 2
 workbook.WS.value(new Date(), BasicStyles.Bold());                     // Add formatted value to cell A2
 try{
   workbook.save();                                                     // Save the workbook as myWorkbook.xlsx
 } catch (Exception ex) {}
```

### Quick Start (regular syntax)

```java
 Workbook workbook = new Workbook("myWorkbook.xlsx", "Sheet1");       // Create new workbook with a worksheet called Sheet1
 workbook.getCurrentWorksheet().addNextCell("Some Data");             // Add cell A1
 workbook.getCurrentWorksheet().addNextCell(42);                      // Add cell B1
 workbook.getCurrentWorksheet().goToNextRow();                        // Go to row 2
 workbook.getCurrentWorksheet().addNextCell(new Date());              // Add cell A2
 try {
   workbook.Save();                                                   // Save the workbook as myWorkbook.xlsx
 } catch (Exception ex) {}
```

### Quick Start (read)

```java
try
{
    Workbook wb = Workbook.load("basic.xlsx");                      // Read the workbook
    System.out.println("contains worksheet name: " + wb.getCurrentWorksheet().getSheetName());
    wb.getCurrentWorksheet().getCells().forEach((k, v) -> {         // Iterate through data
        System.out.println("Cell address: " + k + ": content:'" + v.getValue() + "'");
    });
}
catch (Exception ex)
{
 System.out.println("Error: " + ex);
}
```

## Further References

See the full <b>API-Documentation</b> at: [https://rabanti-github.github.io/NanoXLSX4j/](https://rabanti-github.github.io/NanoXLSX4j/).
The [Demo module](https://github.com/rabanti-github/NanoXLSX4j/tree/master/NanoXLSX4j.Demo) contains 14 simple use cases. You can also look at the full API documentation or the Javadoc annotations in the particular .java files.

Hint: You will find most certainly any function, and the way how to use it, in the [Unit Test Section](https://github.com/rabanti-github/NanoXLSX4j/tree/master/NanoXLSX4j.Lib/src/test/java/ch/rabanti/nanoxlsx4j)

## License

[![FOSSA Status](https://app.fossa.com/api/projects/git%2Bgithub.com%2Frabanti-github%2FNanoXLSX4j.svg?type=large&issueType=license)](https://app.fossa.com/projects/git%2Bgithub.com%2Frabanti-github%2FNanoXLSX4j?ref=badge_large&issueType=license)


