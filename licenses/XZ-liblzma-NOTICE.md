# XZ Utils / liblzma attribution

This software includes code from XZ Utils <https://tukaani.org/xz/> through Python's bundled `_lzma` extension. The XZ command-line tools and their build system are not included in BillBridge.

The supplied Python runtime does not expose the exact version of the liblzma code compiled into `_lzma.pyd`. This notice therefore does not assign that library a version or infer one from the Python version.

Upstream licensing evidence:

- [XZ Utils 5.2.5 COPYING, preserved in Python's source-dependency repository](https://github.com/python/cpython-source-deps/blob/xz-5.2.5/COPYING) identifies liblzma as being in the public domain. It states that acknowledgement is appreciated but not required.
- [XZ Utils 5.8.2 COPYING](https://github.com/tukaani-project/xz/blob/v5.8.2/COPYING) identifies liblzma as being under the BSD Zero Clause License (0BSD). It also states that acknowledgement is not legally required. Its general copyright attribution is: Copyright (C) The XZ Utils authors and contributors.
- The upstream [5.8.2 COPYING.0BSD](https://github.com/tukaani-project/xz/blob/v5.8.2/COPYING.0BSD) is reproduced unchanged in [XZ-0BSD.txt](XZ-0BSD.txt) for reference. Supplying that text does not assert that the particular compiled library is 5.8.2.

The other licenses described by those upstream package overviews apply to their respective tools and files; those tools and build-system files are not part of BillBridge's bundled liblzma code.
