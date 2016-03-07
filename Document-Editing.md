This page describes how to create typical documents with ruby-docx.

### A simple document
Create a document and add some text.

    doc = Docx::Editor.new_document
    pg = doc.add_paragraph
    pg.add_text("Hello document!")
    doc.save_as("hello.docx")

TODO: Screenshot

### A typical document

```ruby
doc = Docx::Editor.new_document
doc.define_list_style(:toc, Docx::Numbering.table_of_contents)
doc.set_page_numbering(start: 0) # Let table of contents be page 0

# Add the table of contents
pg = doc.add_paragraph
pg.set_font_size(Docx::Points * 8)
pg.set_list_style(:toc)
pg.add_text("Foreword")
pg = doc.add_paragraph
pg.set_font_size(Docx::Points * 8)
pg.set_list_style(:toc)
pg.add_text("Sections")
pg = doc.add_paragraph
pg.set_font_size(Docx::Points * 8)
pg.set_list_style(:toc, indent: 1)
pg.add_text("First Section")
pg = doc.add_paragraph
pg.set_font_size(Docx::Points * 8)
pg.set_list_style(:toc, indent: 1)
pg.add_text("Last Section", level: 10)

# Add a publisher note
doc.add_horizontal_rule
text = doc.add_paragraph.add_text('Published by "So and so and Company".')
text.italic.val = Docx::True
doc.add_page_break

# Some example text
pg = doc.add_paragraph
pg.set_style(:h1) # title, subtitle, and h1 .. h6 are in a blank document
pg.add_text("Foreward")

doc.add_paragraph.add_text("Blah blah blah ... ")
doc.add_paragraph # an empty line
doc.add_paragraph.add_text("Ja Ja Ja ... ")
doc.save_as("draft.docx")
```

TODO: Screenshot