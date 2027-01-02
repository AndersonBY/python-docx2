"""Provides a general interface to a `physical` OPC package, such as a zip file."""

import errno
import os
from typing import IO
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile, is_zipfile

from docx.opc.exceptions import PackageNotFoundError
from docx.opc.packuri import CONTENT_TYPES_URI, PackURI

_PackageFile = str | bytes | os.PathLike[str] | IO[bytes]
_PRECOMPRESSED_MEDIA_EXTENSIONS = frozenset(("gif", "jpeg", "jpg", "png", "webp"))


class PhysPkgReader:
    """Factory for physical package reader objects."""

    def __new__(cls, pkg_file: _PackageFile):
        if isinstance(pkg_file, (str, bytes, os.PathLike)):
            pkg_file = os.fspath(pkg_file)
            if os.path.isdir(pkg_file):
                reader_cls = _DirPkgReader
            elif not os.path.exists(pkg_file):
                raise FileNotFoundError(errno.ENOENT, os.strerror(errno.ENOENT), pkg_file)
            elif is_zipfile(pkg_file):
                reader_cls = _ZipPkgReader
            else:
                raise PackageNotFoundError("File is not a ZIP archive: '%s'" % pkg_file)
        else:  # assume it's a stream and pass it to Zip reader to sort out
            reader_cls = _ZipPkgReader

        return super(PhysPkgReader, cls).__new__(reader_cls)

    def blob_for(self, pack_uri: PackURI) -> bytes:
        raise NotImplementedError

    def close(self) -> None:
        raise NotImplementedError

    @property
    def content_types_xml(self) -> bytes:
        raise NotImplementedError

    def rels_xml_for(self, source_uri: PackURI) -> bytes | None:
        raise NotImplementedError


class PhysPkgWriter:
    """Factory for physical package writer objects."""

    def __new__(cls, pkg_file: _PackageFile):
        if isinstance(pkg_file, (str, bytes, os.PathLike)) and os.name == "nt":
            _, path = os.path.splitdrive(os.fsdecode(pkg_file))
            if ":" in path:
                raise ValueError("package path contains an invalid colon")
        return super(PhysPkgWriter, cls).__new__(_ZipPkgWriter)

    def close(self) -> None:
        raise NotImplementedError

    def write(self, pack_uri: PackURI, blob: bytes) -> None:
        raise NotImplementedError


class _DirPkgReader(PhysPkgReader):
    """Implements |PhysPkgReader| interface for an OPC package extracted into a
    directory."""

    def __init__(self, path: str | bytes | os.PathLike[str]):
        """`path` is the path to a directory containing an expanded package."""
        super(_DirPkgReader, self).__init__()
        self._path = os.path.abspath(os.fsdecode(path))

    def blob_for(self, pack_uri: PackURI) -> bytes:
        """Return contents of file corresponding to `pack_uri` in package directory."""
        path = os.path.join(self._path, pack_uri.membername)
        with open(path, "rb") as f:
            blob = f.read()
        return blob

    def close(self) -> None:
        """Provides interface consistency with |ZipFileSystem|, but does nothing, a
        directory file system doesn't need closing."""
        pass

    @property
    def content_types_xml(self) -> bytes:
        """Return the `[Content_Types].xml` blob from the package."""
        return self.blob_for(CONTENT_TYPES_URI)

    def rels_xml_for(self, source_uri: PackURI) -> bytes | None:
        """Return rels item XML for source with `source_uri`, or None if the item has no
        rels item."""
        try:
            rels_xml = self.blob_for(source_uri.rels_uri)
        except IOError:
            rels_xml = None
        return rels_xml


class _ZipPkgReader(PhysPkgReader):
    """Implements |PhysPkgReader| interface for a zip file OPC package."""

    def __init__(self, pkg_file: _PackageFile):
        super(_ZipPkgReader, self).__init__()
        if isinstance(pkg_file, bytes):
            pkg_file = os.fsdecode(pkg_file)
        self._zipf = ZipFile(pkg_file, "r")

    def blob_for(self, pack_uri: PackURI) -> bytes:
        """Return blob corresponding to `pack_uri`.

        Raises |ValueError| if no matching member is present in zip archive.
        """
        return self._zipf.read(pack_uri.membername)

    def close(self) -> None:
        """Close the zip archive, releasing any resources it is using."""
        self._zipf.close()

    @property
    def content_types_xml(self) -> bytes:
        """Return the `[Content_Types].xml` blob from the zip package."""
        return self.blob_for(CONTENT_TYPES_URI)

    def rels_xml_for(self, source_uri: PackURI) -> bytes | None:
        """Return rels item XML for source with `source_uri` or None if no rels item is
        present."""
        try:
            rels_xml = self.blob_for(source_uri.rels_uri)
        except KeyError:
            rels_xml = None
        return rels_xml


class _ZipPkgWriter(PhysPkgWriter):
    """Implements |PhysPkgWriter| interface for a zip file OPC package."""

    def __init__(self, pkg_file: _PackageFile):
        super(_ZipPkgWriter, self).__init__()
        if isinstance(pkg_file, bytes):
            pkg_file = os.fsdecode(pkg_file)
        self._zipf = ZipFile(pkg_file, "w", compression=ZIP_DEFLATED)

    def close(self) -> None:
        """Close the zip archive, flushing any pending physical writes and releasing any
        resources it's using."""
        self._zipf.close()

    def write(self, pack_uri: PackURI, blob: bytes) -> None:
        """Write `blob` to this zip package with the membername corresponding to
        `pack_uri`."""
        compression = (
            ZIP_STORED if pack_uri.ext.lower() in _PRECOMPRESSED_MEDIA_EXTENSIONS else ZIP_DEFLATED
        )
        self._zipf.writestr(pack_uri.membername, blob, compress_type=compression)
