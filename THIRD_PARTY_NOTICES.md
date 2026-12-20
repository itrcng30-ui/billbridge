# Third-party notices

BillBridge's original application source is licensed under the MIT license in `LICENSE`. The Windows executable also contains runtime components from the projects below. Those components retain their own licenses; the MIT license does not replace them.

## Components in the Windows build

| Component | Version used for this build | License and supplied notice |
| --- | --- | --- |
| pypdf, used to read embedded text in PDF bills | 6.21.0 | BSD 3-Clause license. The complete installed copyright and license text is supplied in [pypdf-6.21.0-LICENSE.txt](licenses/pypdf-6.21.0-LICENSE.txt). |
| openpyxl, used to read local Excel workbooks | 3.1.5 | MIT license. See [openpyxl-3.1.5-LICENSE.txt](licenses/openpyxl-3.1.5-LICENSE.txt). |
| et_xmlfile, an openpyxl dependency | 2.0.0 | MIT and Python license notices. See [et_xmlfile-2.0.0-LICENSE.txt](licenses/et_xmlfile-2.0.0-LICENSE.txt) and [et_xmlfile-2.0.0-LICENSE.python.txt](licenses/et_xmlfile-2.0.0-LICENSE.python.txt). |
| CPython interpreter and standard library | 3.12.14, Windows x64 | Python Software Foundation License Version 2 and historical/third-party terms. The complete `LICENSE.txt` supplied with the runtime is reproduced in [Python-3.12.14-LICENSE.txt](licenses/Python-3.12.14-LICENSE.txt). |
| Incorporated Python runtime software | As supplied with CPython 3.12.14 | The upstream [Python-3.12.14-incorporated-software.rst](licenses/Python-3.12.14-incorporated-software.rst) preserves the release's additional copyright and license acknowledgements, including expat, libffi, zlib and code incorporated into the interpreter. |
| Tcl / Tk | 8.6.12 | Permissive Tcl/Tk terms. See [Tcl-8.6.12-license.terms](licenses/Tcl-8.6.12-license.terms) and [Tk-8.6.12-license.terms](licenses/Tk-8.6.12-license.terms). Tcl's notice was reproduced from the Python runtime's combined license; Tk's notice was copied from the installed Tk runtime. |
| OpenSSL libraries used by Python | 3.5.8 | Apache License 2.0. See [OpenSSL-3.5.8-LICENSE.txt](licenses/OpenSSL-3.5.8-LICENSE.txt) and the upstream copyright-author list, [OpenSSL-3.5.8-AUTHORS.md](licenses/OpenSSL-3.5.8-AUTHORS.md). |
| SQLite library used by Python's `sqlite3` module | 3.53.1 | SQLite is in the public domain. See the [SQLite copyright statement](https://www.sqlite.org/copyright.html). |
| liblzma compression code used by Python's `_lzma` extension | Exact compiled library version is not exposed by the supplied runtime | XZ Utils attribution and version uncertainty are documented in [XZ-liblzma-NOTICE.md](licenses/XZ-liblzma-NOTICE.md), with primary upstream public-domain/0BSD evidence and a copy of the [0BSD text](licenses/XZ-0BSD.txt). |
| PyInstaller bootloader and embedded loader files | 6.22.3 | GPL version 2 or later with the PyInstaller bootloader exception. The complete installed terms, including the exception, are supplied in [PyInstaller-6.22.3-COPYING.txt](licenses/PyInstaller-6.22.3-COPYING.txt). |
| PyInstaller embedded runtime hooks and runtime utility modules | 6.22.3 | Apache License 2.0, as described in the same [PyInstaller license file](licenses/PyInstaller-6.22.3-COPYING.txt). Copyright notices are retained in the packaged modules. |

The Python interpreter, Tcl/Tk libraries, and PyInstaller bootloader are used without source changes for this application. PyInstaller bundles the application and the Python runtime into a Windows executable. Its bootloader exception permits distribution of that combined executable without imposing the bootloader's GPL terms on BillBridge's original application source. The full exception wording is in the supplied PyInstaller license file.

The Python runtime's license file also preserves the Microsoft Distributable Code conditions applicable to its Windows binary build, plus bzip2 and other bundled notices. Windows runtime binaries retain their original copyright and license terms.

## Windows services used separately

BillBridge calls Windows PowerShell 5.1, Windows.Media.Ocr and Windows.Data.Pdf supplied by the user's Windows installation. These Microsoft operating-system components and OCR language packs are not distributed as part of BillBridge and remain governed by their Microsoft terms. BillBridge does not contain TallyPrime itself; a separately installed copy of TallyPrime is required for the optional local connection.

## Notice provenance

- The Classic Outlook integration uses pywin32 312. The COM and Windows license texts accompany this distribution in the `licenses` directory.

- Pypdf's license was copied unchanged from the installed `pypdf-6.21.0.dist-info/licenses/LICENSE` used for the Windows build.
- Openpyxl and et_xmlfile license files were copied unchanged from their installed distribution metadata used for the build.
- Python's combined license was copied unchanged from the Windows CPython 3.12.14 runtime used for the build.
- Python's additional incorporated-software notice was copied unchanged from [CPython v3.12.14, Doc/license.rst](https://github.com/python/cpython/blob/v3.12.14/Doc/license.rst).
- Tcl's notice was extracted without changing its wording from that runtime's combined license. Tk's file was copied unchanged from `tcl/tk8.6/license.terms`.
- PyInstaller's complete terms were copied unchanged from the installed `pyinstaller-6.22.3.dist-info/licenses/COPYING.txt`.
- OpenSSL's texts were copied unchanged from the upstream [OpenSSL 3.5.8 license](https://github.com/openssl/openssl/blob/openssl-3.5.8/LICENSE.txt) and [author list](https://github.com/openssl/openssl/blob/openssl-3.5.8/AUTHORS.md).
- The XZ attribution records the limits of the available compiled-version evidence; its short 0BSD text was copied unchanged from upstream XZ Utils 5.8.2.

Keep this notice and the accompanying `licenses` directory with redistributions of the Windows release. Build-only tools and dependencies that are not included in the executable are outside the scope of this notice.
