from docx import Document
from docx.shared import Inches, Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from spire.doc import FieldType, HorizontalAlignment

def format_file_function(type, file_path, output_path):
    if type == 'MLA':
        document = Document(file_path)
        section = document.sections[0]
        section.left_margin = Pt(0)
        section.right_margin = Pt(0)

        header = section.header


        def add_page_number(paragraph, lastName):
            run_prefix = paragraph.add_run(lastName + ' ')
            run_prefix.font.name = 'Times New Roman'
            run_prefix.font.size = Pt(12)
            run = paragraph.add_run()

            fldChar1 = OxmlElement('w:fldChar')
            fldChar1.set(qn('w:fldCharType'), 'begin')
            run._r.append(fldChar1)

            instrText = OxmlElement('w:instrText')
            instrText.set(qn('xml:space'), 'preserve')
            instrText.text = 'PAGE'
            run._r.append(instrText)

            fldChar2 = OxmlElement('w:fldChar')
            fldChar2.set(qn('w:fldCharType'), 'separate')
            run._r.append(fldChar2)

            text_elem = OxmlElement('w:t')
            text_elem.text = '1'
            run._r.append(text_elem)

            fldChar3 = OxmlElement('w:fldChar')
            fldChar3.set(qn('w:fldCharType'), 'end')
            run._r.append(fldChar3)
            run.font.name = 'Times New Roman'
            run.font.size = Pt(12)


        if header.paragraphs:
            p = header.paragraphs[0]
        else:
            p = header.add_paragraph()

        add_page_number(p, '\t\tLast Name')
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.right_indent = Inches(1)

        for i in document.styles:
            if i.type == 3:
                print(i.name)

        for i in document.paragraphs:
            if len(document.paragraphs[0].text.split(' ')) == 2:
                document.paragraphs[4].alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                before_title = ["Your Name", "Professor's Name", "Class", "Date"]
                for j in range(4):
                    f = document.paragraphs[j]._element
                    addition = document.add_paragraph(before_title[j])
                    f.addprevious(addition._element)

        ind = 0
        for i in document.paragraphs:
            paragraph_format = i.paragraph_format
            paragraph_format.line_spacing = Pt(12)
            paragraph_format.line_spacing = 2.0
            paragraph_format.left_indent = Inches(1)
            paragraph_format.right_indent = Inches(1)
            paragraph_format.space_before = Pt(0)
            paragraph_format.space_after = Pt(0)

            if ind < 4:
                paragraph_format.first_line_indent = Inches(0)
            else:
                paragraph_format.first_line_indent = Inches(0.5)

            for run in i.runs:
                run.font.name = 'Times New Roman'
                run.font.size = Pt(12)

            ind += 1

        for i in document.tables:
            for r in i.rows:
                for c in r.cells:
                    for p in c.paragraphs:
                        for j in p.runs:
                            j.font.name = 'Times New Roman'
                            j.font.size = Pt(12)

        document.save(output_path)
        return

    ####################################

    elif type == 'APA':

        document = Document(file_path)

        section = document.sections[0]

        section.left_margin = Pt(0)

        section.right_margin = Pt(0)

        header = section.header

        def add_page_number(paragraph):

            run = paragraph.add_run()

            fldChar1 = OxmlElement('w:fldChar')

            fldChar1.set(qn('w:fldCharType'), 'begin')

            run._r.append(fldChar1)

            instrText = OxmlElement('w:instrText')

            instrText.set(qn('xml:space'), 'preserve')

            instrText.text = 'PAGE'

            run._r.append(instrText)

            fldChar2 = OxmlElement('w:fldChar')

            fldChar2.set(qn('w:fldCharType'), 'separate')

            run._r.append(fldChar2)

            text_elem = OxmlElement('w:t')

            text_elem.text = '1'

            run._r.append(text_elem)

            fldChar3 = OxmlElement('w:fldChar')

            fldChar3.set(qn('w:fldCharType'), 'end')

            run._r.append(fldChar3)

            run.font.name = 'Times New Roman'

            run.font.size = Pt(12)

        if header.paragraphs:

            p = header.paragraphs[0]

        else:

            p = header.add_paragraph()

        add_page_number(p)

        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        p.paragraph_format.right_indent = Inches(1)

        for i in document.styles:

            if i.type == 3:
                print(i.name)

        if (len(list(document.paragraphs[0].text)) == 0 and len(list(document.paragraphs[1].text)) == 0 and

            len(list(document.paragraphs[2].text)) == 0 and len(list(document.paragraphs[3].text)) == 0 and

            len(list(document.paragraphs[4].text)) > 0 and len(list(document.paragraphs[5].text)) == 0 and

            len(list(document.paragraphs[6].text)) > 0 and len(list(document.paragraphs[7].text)) > 0) \
 \
                or \
 \
                (len(list(document.paragraphs[0].text)) == 0 and len(list(document.paragraphs[1].text)) == 0 and

                 len(list(document.paragraphs[2].text)) == 0 and len(list(document.paragraphs[3].text)) > 0 and

                 len(list(document.paragraphs[4].text)) == 0 and len(list(document.paragraphs[5].text)) > 0 and

                 len(list(document.paragraphs[6].text)) > 0):

            for j in range(20):
                document.paragraphs[j].alignment = WD_ALIGN_PARAGRAPH.CENTER


        else:

            if len(list(document.paragraphs[0].text)) < 78:

                # Fix: Make the first paragraph's existing text bold

                for run in document.paragraphs[0].runs:
                    run.bold = True

                text_title = document.paragraphs[0].text
                title_page_elements_before = ["", "", "", ""]
                title_page_elements_after = ["", "Author's Name", "Institutional Affiliation", "Course Number and Name",
                                             "Instructor's Name", "Due Date", "", "", "", "", "", "", "", "", "", "", "", "", "", "FIX THIS or TRY TO", ""]
                title_page_elements_before.append(text_title)
                title_page_elements = title_page_elements_before+title_page_elements_after


                for j in range(len(title_page_elements)):

                    f = document.paragraphs[j]._element

                    addition = document.add_paragraph(title_page_elements[j])

                    # Make title bold if it's the title element

                    if j == 4 and title_page_elements[j]:

                        for run in addition.runs:
                            run.bold = True

                    f.addprevious(addition._element)

                document.paragraphs[24]._element.getparent().remove(document.paragraphs[24]._element)

            elif len(document.paragraphs[0].text.split()) > 78:

                title_page_elements = ["", "", "", "", "Title (Bold, Centered)", "", "Author's Name",

                                       "Institutional Affiliation", "Course Number and Name", "Instructor's Name",

                                       "Due Date", "", "", "", "", "", "", "", "", "", "", "/n", "Title (Bold, Centered)"]

                for j in range(len(title_page_elements)):

                    f = document.paragraphs[j]._element

                    addition = document.add_paragraph(title_page_elements[j])

                    # Make titles bold if they are title elements

                    if (j == 4 or j == 22) and title_page_elements[j]:

                        for run in addition.runs:
                            run.bold = True

                    f.addprevious(addition._element)

        ind = 0

        for i in document.paragraphs:

            paragraph_format = i.paragraph_format

            paragraph_format.line_spacing = Pt(12)

            paragraph_format.line_spacing = 2.0

            paragraph_format.space_before = Pt(0)

            paragraph_format.space_after = Pt(0)

            paragraph_format.left_indent = Inches(1)

            paragraph_format.right_indent = Inches(1)

            if ind < 23:
                paragraph_format.first_line_indent = Inches(0)
                i.alignment = WD_ALIGN_PARAGRAPH.CENTER

            else:

                paragraph_format.first_line_indent = Inches(0.5)

            for run in i.runs:
                run.font.name = 'Times New Roman'

                run.font.size = Pt(12)

            ind += 1

        for i in document.tables:

            for r in i.rows:

                for c in r.cells:

                    for p in c.paragraphs:

                        for j in p.runs:
                            j.font.name = 'Times New Roman'

                            j.font.size = Pt(12)

        document.save(output_path)

        return

    #########################################

    elif type == 'Chicago':
        document = Document(file_path)

        section = document.sections[0]

        section.left_margin = Pt(0)

        section.right_margin = Pt(0)


        if (len(list(document.paragraphs[0].text)) == 0 and len(list(document.paragraphs[1].text)) == 0 and

            len(list(document.paragraphs[2].text)) == 0 and len(list(document.paragraphs[3].text)) == 0 and

            len(list(document.paragraphs[4].text)) == 0 and len(list(document.paragraphs[5].text)) == 0 and

            len(list(document.paragraphs[6].text)) > 0 and len(list(document.paragraphs[7].text)) == 0 and

            len(list(document.paragraphs[8].text)) == 0 and len(list(document.paragraphs[9].text)) == 0 and

            len(list(document.paragraphs[10].text)) == 0 and len(list(document.paragraphs[11].text)) == 0 and

            len(list(document.paragraphs[12].text)) == 0 and len(list(document.paragraphs[13].text)) == 0 and

            len(list(document.paragraphs[14].text)) > 0 and len(list(document.paragraphs[15].text)) > 0 and

            len(list(document.paragraphs[16].text)) > 0 and len(list(document.paragraphs[17].text)) > 0) \
 \
                or \
 \
                (len(list(document.paragraphs[0].text)) == 0 and len(list(document.paragraphs[1].text)) == 0 and

                 len(list(document.paragraphs[2].text)) == 0 and len(list(document.paragraphs[3].text)) == 0 and

                 len(list(document.paragraphs[4].text)) == 0 and len(list(document.paragraphs[5].text)) == 0 and

                 len(list(document.paragraphs[6].text)) == 0 and len(list(document.paragraphs[7].text)) > 0 and

                 len(list(document.paragraphs[8].text)) == 0 and len(list(document.paragraphs[9].text)) == 0 and

                 len(list(document.paragraphs[10].text)) == 0 and len(list(document.paragraphs[11].text)) == 0 and

                 len(list(document.paragraphs[12].text)) == 0 and len(list(document.paragraphs[13].text)) == 0 and

                 len(list(document.paragraphs[14].text)) > 0 and len(list(document.paragraphs[15].text)) > 0 and

                 len(list(document.paragraphs[16].text)) > 0 and len(list(document.paragraphs[17].text)) > 0) \
 \
                or \
 \
                (len(list(document.paragraphs[0].text)) == 0 and len(list(document.paragraphs[1].text)) == 0 and

                 len(list(document.paragraphs[2].text)) == 0 and len(list(document.paragraphs[3].text)) == 0 and

                 len(list(document.paragraphs[4].text)) == 0 and len(list(document.paragraphs[5].text)) > 0 and

                 len(list(document.paragraphs[6].text)) == 0 and len(list(document.paragraphs[7].text)) == 0 and

                 len(list(document.paragraphs[8].text)) == 0 and len(list(document.paragraphs[9].text)) == 0 and

                 len(list(document.paragraphs[10].text)) == 0 and len(list(document.paragraphs[11].text)) == 0 and

                 len(list(document.paragraphs[12].text)) == 0 and len(list(document.paragraphs[13].text)) == 0 and

                 len(list(document.paragraphs[14].text)) > 0 and len(list(document.paragraphs[15].text)) > 0 and

                 len(list(document.paragraphs[16].text)) > 0 and len(list(document.paragraphs[17].text)) > 0):

            for j in range(18):
                document.paragraphs[j].alignment = WD_ALIGN_PARAGRAPH.CENTER


        else:

            if len(list(document.paragraphs[0].text)) < 78:

                text_title = document.paragraphs[0].text

                title_page_elements_before = ["", "", "", "", "", ""]
                title_page_elements_after = ["", "", "", "", "", "", "", "", "Author's Name", "Course Name",
                                              "Due Date", "", "", ""]
                title_page_elements_before.append(text_title)
                title_page_elements = title_page_elements_before + title_page_elements_after
                document.paragraphs[0]._element.getparent().remove(document.paragraphs[0]._element)

                for j in range(len(title_page_elements)):
                    f = document.paragraphs[j]._element
                    addition = document.add_paragraph(title_page_elements[j])
                    f.addprevious(addition._element)



            elif len(document.paragraphs[0].text.split()) > 78:

                title_page_elements = ["", "", "", "", "Title (Bold, Centered)", "", "Author's Name",

                                       "Institutional Affiliation", "Course Number and Name", "Instructor's Name",

                                       "Due Date", "", "", "", "", "", "", "", "", "", "", "/n",
                                       "Title (Bold, Centered)"]

                for j in range(len(title_page_elements)):

                    f = document.paragraphs[j]._element

                    addition = document.add_paragraph(title_page_elements[j])

                    # Make titles bold if they are title elements

                    if (j == 4 or j == 22) and title_page_elements[j]:

                        for run in addition.runs:
                            run.bold = True

                    f.addprevious(addition._element)

        ind = 0

        for i in document.paragraphs:

            paragraph_format = i.paragraph_format

            paragraph_format.line_spacing = Pt(12)

            paragraph_format.line_spacing = 2.0

            paragraph_format.space_before = Pt(0)

            paragraph_format.space_after = Pt(0)

            paragraph_format.left_indent = Inches(1)

            paragraph_format.right_indent = Inches(1)

            if ind < 21:
                paragraph_format.first_line_indent = Inches(0)
                i.alignment = WD_ALIGN_PARAGRAPH.CENTER

            else:
                i.alignment = WD_ALIGN_PARAGRAPH.LEFT
                paragraph_format.first_line_indent = Inches(0.5)

            for run in i.runs:
                run.font.name = 'Times New Roman'

                run.font.size = Pt(12)

            ind += 1

        for i in document.tables:

            for r in i.rows:

                for c in r.cells:

                    for p in c.paragraphs:

                        for j in p.runs:
                            j.font.name = 'Times New Roman'

                            j.font.size = Pt(12)

        document.save(output_path)