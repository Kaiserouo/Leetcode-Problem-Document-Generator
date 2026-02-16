# Leetcode Problem Document Generator

![](./asset/screenshot.png)

Formats Leetcode problems on docx.

## Functionality

Provides function to add a problem in a newly created document.

As for which problems to add, in which formatting, and other adjustments, please directly modify the code.

The code `generate_doc_example(), generate_doc_from_history_contests()` serves as an example. More specifically, `generate_doc_from_history_contests(output_filepath = 'asset/leetcode_past_3.docx', take=3, skip=0)` generates the document for the most recent 3 history contests. You can view the document [here](asset/leetcode_past_3.docx) to see how it looks like.

## Usage

```
pip install requests python-docx colorama
python main.py
```

Please change the code and `main.py` according to your needs

## Trivia

其實是我當兵想印題目進去看，因為感覺沒有人做可以指定任意題目、看起來不錯的、排版 OK 可以印出來看的 leetcode 題目文件生成器所以就只能自己搓一個了 (?)。