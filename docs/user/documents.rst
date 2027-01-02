.. _documents:

Working with Documents
==========================

|docx| allows you to create new documents as well as make changes to existing
ones. Actually, it only lets you make changes to existing documents; it's just
that if you start with a document that doesn't have any content, it might feel
at first like you're creating one from scratch.

This characteristic is a powerful one. A lot of how a document looks is
determined by the parts that are left when you delete all the content. Things
like styles and page headers and footers are contained separately from the main
content, allowing you to place a good deal of customization in your starting
document that then appears in the document you produce.

Let's walk through the steps to create a document one example at a time,
starting with two of the main things you can do with a document, open it and
save it.


Opening a document
------------------

The simplest way to get started is to open a new document without specifying
a file to open::

    from docx import Document

    document = Document()
    document.save('test.docx')

This creates a new document from the built-in default template and saves it
unchanged to a file named 'test.docx'. The so-called "default template" is
actually just a Word file having no content, stored with the installed |docx|
package. It's roughly the same as you get by picking the *Word Document*
template after selecting Word's **File > New from Template...** menu item.


REALLY opening a document
-------------------------

If you want more control over the final document, or if you want to change an
existing document, you need to open one with a filename::

    document = Document('existing-document-file.docx')
    document.save('new-file-name.docx')

Things to note:

* You can open any Word 2007 or later file this way (.doc files from Word 2003
  and earlier won't work). While you might not be able to manipulate all the
  contents yet, whatever is already in there will load and save just fine. The
  feature set is still being built out, so you can't add or change things like
  footnotes yet, but if the document has them |docx| leaves them intact when
  saving.

* If you use the same filename to open and save the file, |docx| will obediently
  overwrite the original file without a peep. You'll want to make sure that's
  what you intend.


Opening a 'file-like' document
------------------------------

|docx| can open a document from a so-called *file-like* object. It can also
save to a file-like object. This can be handy when you want to get the source
or target document over a network connection or from a database and don't want
to (or aren't allowed to) interact with the file system. In practice this means
you can pass an open binary file or :class:`io.BytesIO` stream object to open
or save a document like so::

    from io import BytesIO

    with open('foobar.docx', 'rb') as f:
        source_stream = BytesIO(f.read())

    document = Document(source_stream)
    source_stream.close()
    ...
    target_stream = BytesIO()
    document.save(target_stream)

The ``'rb'`` binary file mode is required across platforms so the underlying
ZIP archive can be read as raw bytes.


Batch-building large plain-text documents
-----------------------------------------

When generating large documents with tens of thousands of plain-text
paragraphs, |BulkDocumentBuilder| writes paragraph and run XML without
per-paragraph proxy allocations (omit ``style`` when using the default
paragraph style)::

    from docx.bulk import BulkDocumentBuilder

    builder = BulkDocumentBuilder.new()
    builder.add_paragraphs(
        (f"Paragraph {i}" for i in range(1, 50_001)),
        style="Body Text",
    )
    builder.add_paragraph("Closing note")

    document = builder.document
    document.save("generated.docx")

You can also wrap an existing template document via
``BulkDocumentBuilder(Document("template.docx"))`` and continue editing
``builder.document`` with regular table, section, header, or style APIs before
saving.
