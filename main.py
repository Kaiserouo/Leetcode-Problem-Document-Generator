"""
Leetcode Docs Generator

Given a list of problem title slugs (e.g., "two-sum") or a list of contests you wanna print
to paper, this script will fetch the problem details from Leetcode and generate a Word document
with the problem statements.

ref. generate_doc_example(), generate_doc_from_history_contests()

NOTE:
- The initial version was written by ChatGPT btw. Additional fixes are added on top.
- The parser is specifically for parsing Leetcode's problem content. May have flaws.
- If you need to add page numbers, add it via microsoft words or something else.
"""

import requests
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
from docx.enum.section import WD_SECTION
from colorama import Fore, Style
from typing import *
from io import BytesIO

GREEN = Fore.GREEN
BLUE = Fore.BLUE
YELLOW = Fore.YELLOW
RESET = Style.RESET_ALL

# =============================
# CONFIG
# =============================

# temporary, only used for testing

PROBLEM_SLUGS = [
    # "two-sum",
    # 'maximum-subarray-xor-with-bounded-range'
    # "add-two-numbers",
    "sudoku-solver",
    # add weekly contest problem slugs here
]

OUTPUT_FILE = "weekly_contest_problems.docx"

CONTEST_SLUGS = [
    "weekly-contest-187",
]

# =============================
# FETCH FROM LEETCODE
# =============================

def fetch_problem(slug):
    url = "https://leetcode.com/graphql"
    
    query = """
    query getQuestionDetail($titleSlug: String!) {
      question(titleSlug: $titleSlug) {
        title
        difficulty
        content
      }
    }
    """
    
    variables = {"titleSlug": slug}
    
    response = requests.post(
        url,
        json={"query": query, "variables": variables}
    )
    
    data = response.json()
    question = data["data"]["question"]
    
    return {
        "title": question["title"],
        "difficulty": question["difficulty"],
        "content": question["content"]
    }

def fetch_contest_problem_title_slugs(contest_slug):
    url = "https://leetcode.com/graphql"
    
    query = """
    query contestQuestionList($contestSlug: String!) {
        contestQuestionList(contestSlug: $contestSlug) {
            isAc
            credit
            title
            titleSlug
            titleCn
            questionId
            isContest
        }
    }
    """
    
    variables = {"contestSlug": contest_slug}
    
    response = requests.post(
        url,
        json={"query": query, "variables": variables}
    )
    
    data = response.json()
    questions = data["data"]["contestQuestionList"]
    
    return [q["titleSlug"] for q in questions]

def fetch_past_contest_slugs(take=100, skip=0):
    cur_skip = skip
    contest_slugs = []

    while len(contest_slugs) < take:
        url = "https://leetcode.com/graphql"
        
        query = """
            query contestV2HistoryContests($skip: Int!, $limit: Int!) {
                contestV2HistoryContests(skip: $skip, limit: $limit) {
                    totalNum
                    contests {
                        titleSlug
                        title
                        titleCn
                        startTime
                        duration
                        cardImg
                        cardImgApp
                        companyWatermark
                        solved
                        totalQuestions
                    }
                }
            }
        """
        
        variables = {"limit": take - len(contest_slugs), "skip": cur_skip}
        
        response = requests.post(
            url,
            json={"query": query, "variables": variables}
        )
        
        data = response.json()
        contests = data["data"]["contestV2HistoryContests"]["contests"]
        
        contest_slugs.extend([contest['titleSlug'] for contest in contests])
        cur_skip += len(contests)

    return contest_slugs

# =============================
# WORD DOC GENERATION
# =============================

def set_two_columns(section):
    sectPr = section._sectPr
    cols = OxmlElement('w:cols')
    cols.set(qn('w:num'), '2')
    sectPr.append(cols)

def set_paragraph_spacing(paragraph, line_spacing=1, space_before=0, space_after=3):
    """Set line spacing and paragraph spacing."""
    paragraph_format = paragraph.paragraph_format
    paragraph_format.line_spacing = line_spacing
    paragraph_format.space_before = Pt(space_before)
    paragraph_format.space_after = Pt(space_after)

from bs4 import BeautifulSoup, NavigableString, Tag
from docx.shared import RGBColor, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# ---------------------------
# Helpers
# ---------------------------

def set_run_background(run, color="EDEDED"):
    r = run._r
    rPr = r.get_or_add_rPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color)
    rPr.append(shd)

def style_inline_code(run):
    run.font.name = "Consolas"
    run.font.size = Pt(10)
    set_run_background(run, "EDEDED")

def style_code_block(paragraph):
    # paragraph.style = paragraph.document.styles['Normal']
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), "F5F5F5")
    pPr.append(shd)

# ---------------------------
# Recursive HTML Parser
# ---------------------------

def parse_html_to_doc(doc, html_content):
    soup = BeautifulSoup(html_content, "html.parser")
    process(doc, soup)

def process(doc, soup):
    """
    only <p>, <li>, <pre> can create new paragraphs, 
    but in the soup, in some cases, we might encounter text without a parent paragraph
    e.g., 
        <p>This is the 1st paragraph.</p>
        
        This is some text without a parent paragraph and is a simple NavigableString. This should be the 2nd paragraph,
        <strong>This strong element should be in the 2nd paragraph</strong>
        <font>Same for this font element</font>

        <pre>This is the 3rd paragraph.</pre>

    standalone_paragraph will be used to handle the middle part, i.e.,
    for any text or inline element that doesn't have a parent paragraph, we will put them in one standalone_paragraph 
    until we encounter a real paragraph-creating tag. 
    Once we encounter a real paragraph-creating tag, we will clear the standalone_paragraph and start fresh.
    """
    standalone_paragraph = None

    def process_element(doc, element, parent_paragraph=None, bold=False, italic=False, code=False):
        nonlocal standalone_paragraph
        # print(f"{BLUE}Processing element: {GREEN}{type(element)} {element.name} {RESET}\"{YELLOW}{element.get_text()}{RESET}\" (parent_paragraph={parent_paragraph} bold={bold}, italic={italic}, code={code})")

        if isinstance(element, NavigableString):
            text = str(element)

            # Remove unwanted newlines for inline context
            text = text.replace("\n", " ")

            if not text.strip():
                return

            if parent_paragraph is None:
                if standalone_paragraph is None:
                    standalone_paragraph = doc.add_paragraph()
                parent_paragraph = standalone_paragraph

            run = parent_paragraph.add_run(text)
            run.bold = bold
            run.italic = italic

            if code:
                style_inline_code(run)

            return

        if not isinstance(element, Tag):
            return

        tag = element.name

        if tag == "p":
            # Skip empty paragraphs
            if not element.get_text(strip=True):
                return

            paragraph = doc.add_paragraph()
            standalone_paragraph = None     # clear
            for child in element.children:
                process_element(doc, child, paragraph, bold, italic, code)

        elif tag == "pre":
            paragraph = doc.add_paragraph()
            standalone_paragraph = None     # clear
            style_code_block(paragraph)

            seen_strong = False
            for child in element.children:
                if isinstance(child, Tag) and child.name in ["strong", "b"]:
                    # if this isn't the first time we see strong, we add new line in front of this tag
                    if seen_strong:
                        paragraph.add_run("\n")
                        process_element(doc, child, paragraph, bold, italic, code)
                    else:
                        seen_strong = True
                        process_element(doc, child, paragraph, bold, italic, code)
                else:
                    process_element(doc, child, paragraph, bold, italic, code)
            for run in paragraph.runs:
                run.font.name = "Consolas"
                run.font.size = Pt(10)

        elif tag == "li":
            paragraph = doc.add_paragraph(style="List Bullet" if parent_paragraph is None else "Normal")
            standalone_paragraph = None     # clear
            for child in element.children:
                process_element(doc, child, paragraph, bold, italic, code)

        elif tag == "div" and "class" in element.attrs and "example-block" in element["class"]:
            prev_paragraph_len = len(doc.paragraphs)
            for child in element.children:
                process_element(doc, child, parent_paragraph, bold, italic, code)
            
            # for those paragraphs, set smaller font
            for i in range(prev_paragraph_len, len(doc.paragraphs)):
                p = doc.paragraphs[i]
                for run in p.runs:
                    # run.font.name = "Consolas"
                    run.font.size = Pt(9)

        elif tag == "img":
            if "src" in element.attrs:
                img_url = element["src"]
                try:
                    USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36"
                    response = requests.get(img_url, headers={"User-Agent": USER_AGENT})
                    if response.status_code == 200:
                        img_data = response.content
                        img_stream = BytesIO(img_data)
                        doc.add_picture(img_stream, width=Inches(2))
                    else:
                        print(f"{YELLOW}Warning: Failed to fetch image from {img_url}, status code: {response.status_code}{RESET}")
                except Exception as e:
                    print(f"{YELLOW}Warning: Exception occurred while fetching image from {img_url}: {e}{RESET}")
            else:
                print(f"{YELLOW}Warning: img tag without src attribute{RESET}")

        elif tag in ["ul", "ol"]:
            for child in element.children:
                if isinstance(child, Tag) and child.name == "li":
                    process_element(doc, child, None, bold, italic, code)
                else:
                    process_element(doc, child, None, bold, italic, code)

        elif tag in ["strong", "b"]:
            for child in element.children:
                process_element(doc, child, parent_paragraph, bold=True, italic=italic, code=code)

        elif tag in ["em", "i"]:
            for child in element.children:
                process_element(doc, child, parent_paragraph, bold=bold, italic=True, code=code)

        elif tag == "code":
            # Inline only — NEVER create paragraph
            for child in element.children:
                process_element(
                    doc,
                    child,
                    parent_paragraph,
                    bold=bold,
                    italic=italic,
                    code=True
                )

        elif tag == "sup":
            if parent_paragraph is None:
                if standalone_paragraph is None:
                    standalone_paragraph = doc.add_paragraph()
                parent_paragraph = standalone_paragraph

            for child in element.children:
                if isinstance(child, NavigableString):
                    if parent_paragraph is None:
                        parent_paragraph = doc.add_paragraph()

                    run = parent_paragraph.add_run(str(child))
                    run.font.superscript = True
                    if code:
                        style_inline_code(run)
                else:
                    process_element(doc, child, parent_paragraph, bold, italic, code)

        elif tag == "sub":
            if parent_paragraph is None:
                if standalone_paragraph is None:
                    standalone_paragraph = doc.add_paragraph()
                parent_paragraph = standalone_paragraph

            for child in element.children:
                if isinstance(child, NavigableString):
                    if parent_paragraph is None:
                        parent_paragraph = doc.add_paragraph()

                    run = parent_paragraph.add_run(str(child))
                    run.font.subscript = True
                    if code:
                        style_inline_code(run)
                else:
                    process_element(doc, child, parent_paragraph, bold, italic, code)

        else:
            for child in element.children:
                process_element(doc, child, parent_paragraph, bold=bold, italic=italic, code=code)

    for child in soup.children:
        process_element(doc, child)

# ---------------------------
# Main Doc Generation Logic
# ---------------------------

def add_problem_to_doc(doc, problem):
    """
    add a problem to the document, including title, difficulty, and content.
    The content is fetched from Leetcode with fetch_problem()
    """
    # Title
    title = doc.add_heading(problem["title"], level=1)
    
    # Difficulty color
    diff_run = title.add_run(f" - {problem['difficulty']}")
    diff_run.font.size = Pt(10)
    diff_run.bold = False
    if problem["difficulty"] == "Easy":
        diff_run.font.color.rgb = RGBColor(0, 128, 0)
    elif problem["difficulty"] == "Medium":
        diff_run.font.color.rgb = RGBColor(255, 140, 0)
    else:   # hard
        diff_run.font.color.rgb = RGBColor(200, 0, 0)
    
    # Remove HTML tags (basic clean)
    parse_html_to_doc(doc, problem["content"])
    
    # doc.add_page_break()

def add_contest_to_doc(doc, contest_name, problems):
    """

    """
    title = doc.add_heading(f"[ {contest_name} ]", level=1)
    title.runs[0].font.size = Pt(20)
    for problem in problems:
        add_problem_to_doc(doc, problem)
    doc.add_page_break()
    
def generate_doc_example(output_filepath = OUTPUT_FILE, problem_slugs = PROBLEM_SLUGS):
    """
    generate the document for the given problem slugs, and save to output_filepath
    """

    doc = Document()
    
    # general setup
    section = doc.sections[0]
    set_two_columns(section)
    set_paragraph_spacing(doc.styles['Normal'], line_spacing=1, space_before=0, space_after=3)
    
    # add problems
    problems = []
    for slug in PROBLEM_SLUGS:
        print(f"Fetching {slug}...")
        problem = fetch_problem(slug)
        problems.append(problem)
    
    add_contest_to_doc(doc, "LeetCode Problems", problems)
    
    doc.save(str(output_filepath))
    print("Done.")

def generate_doc_from_history_contests(output_filepath = OUTPUT_FILE, take=100, skip=0):
    """
    generate the document of history contests

    take, skip is used to specify the region of the contests to fetch,
    e.g., take=100, skip=0 means fetch the most recent 100 contests
    """
    doc = Document()
    
    # general setup
    section = doc.sections[0]
    set_two_columns(section)
    set_paragraph_spacing(doc.styles['Normal'], line_spacing=1, space_before=0, space_after=3)

    contest_slugs = fetch_past_contest_slugs(take, skip)
    print(f"Fetched {len(contest_slugs)} contest slugs.")

    for idx, contest_slug in enumerate(contest_slugs):
        print(f"{idx+1}/{len(contest_slugs)} Fetching problems for contest: {contest_slug}...")
        problem_slugs = fetch_contest_problem_title_slugs(contest_slug)
        problems = [fetch_problem(slug) for slug in problem_slugs]
        add_contest_to_doc(doc, contest_slug, problems)
    
    # remove the last page break
    if doc.paragraphs and doc.paragraphs[-1].text == "":
        doc.paragraphs[-1]._element.getparent().remove(doc.paragraphs[-1]._element)

    doc.save(str(output_filepath))
    print(f"Done. Saved to {output_filepath}")

if __name__ == "__main__":
    # generate_doc_example()
    # generate_doc_from_history_contests(output_filepath = 'test/leetcode_past_25.docx', take=25, skip=0)
    generate_doc_from_history_contests(output_filepath = 'asset/leetcode_past_3.docx', take=3, skip=0)