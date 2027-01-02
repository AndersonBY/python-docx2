.. _install:

Installing
==========

|docx| is published on PyPI as ``python-docx2`` and preserves the ``docx``
import namespace used by ``python-docx``.

.. warning::
   Do not install ``python-docx`` and ``python-docx2`` in the same virtual
   environment because both packages provide the top-level ``docx`` module.

Install with ``pip``::

    pip install python-docx2

Or add it to a ``uv`` project::

    uv add python-docx2

Verify the installation in Python::

    >>> import docx
    >>> docx.__version__


Dependencies
------------

* Python 3.12 or newer (tested on Python 3.12, 3.13, and 3.14)
* ``lxml >= 6.2.1``
* ``typing_extensions >= 4.9.0``
