# python-docx2

*python-docx2* is a maintained fork of python-docx for reading, creating, and updating Microsoft Word 2007+ (.docx) files.

## Installation

Python 3.12 or newer is required.

```
pip install python-docx2
```

The import namespace remains `docx` for compatibility with python-docx.

## Example

```python
>>> from docx import Document

>>> document = Document()
>>> document.add_paragraph("It was a dark and stormy night.")
<docx.text.paragraph.Paragraph object at 0x10f19e760>
>>> document.save("dark-and-stormy.docx")

>>> document = Document("dark-and-stormy.docx")
>>> document.paragraphs[0].text
'It was a dark and stormy night.'
```

More information is available in the [python-docx documentation](https://python-docx.readthedocs.org/en/latest/)
