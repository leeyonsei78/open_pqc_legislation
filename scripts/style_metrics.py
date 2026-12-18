# -*- coding: utf-8 -*-
"""Style metrics for the PQC draft docx files (v4 vs v5 etc.).

Usage:
    python3 scripts/style_metrics.py IT와법연구_PQC입법_초고_v4.docx IT와법연구_PQC입법_초고_v5.docx

Measures (from word/document.xml body text, footnotes excluded):
  - body characters (incl. spaces): should match the count quoted in 편집메모 (v4 = 33,025)
  - sentence count and average sentence length
  - frequencies of style markers frequently flagged by AI-detection tools
  - page estimate from scripts/estimate_pages.py
"""
import os, re, sys, zipfile
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from estimate_pages import estimate  # noqa: E402

TERMS = ['그러나', '따라서', '첫째', '둘째', '셋째', '넷째', '을 통해', '를 통해',
         '에 있어서', '할 수 있다', '라는 뜻이다', '라는 점이다', '보여 준다', '시사한다',
         '그러나 ', '한편', '또한', '이러한', '그리고']


def body_paragraphs(docx_path):
    z = zipfile.ZipFile(docx_path)
    root = ET.fromstring(z.read('word/document.xml'))
    body = root.find(W + 'body')
    paras = []
    for ch in body:
        if ch.tag == W + 'p':
            paras.append(''.join(t.text or '' for t in ch.iter(W + 't')))
        elif ch.tag == W + 'tbl':
            for tc in ch.iter(W + 'tc'):
                paras.append(''.join(t.text or '' for t in tc.iter(W + 't')))
    return [p for p in paras if p.strip()]


def metrics(docx_path):
    paras = body_paragraphs(docx_path)
    text = ''.join(paras)
    sents = []
    for p in paras:
        for s in re.split(r'(?<=[.!?])\s+', p.strip()):
            if s.strip():
                sents.append(s.strip())
    n_chars = len(text)
    n_sent = len(sents)
    avg = sum(len(s) for s in sents) / n_sent if n_sent else 0
    out = {'글자수': n_chars, '문장 수': n_sent, '평균 문장 길이': round(avg, 1),
           '쪽수 추정(estimate_pages)': round(estimate(docx_path), 2)}
    for t in TERMS:
        out[t] = text.count(t)
    return out


def main():
    paths = sys.argv[1:]
    if not paths:
        print(__doc__)
        return
    res = {os.path.basename(p): metrics(p) for p in paths}
    keys = list(res[list(res)[0]].keys())
    head = ['지표'] + list(res)
    print('| ' + ' | '.join(head) + ' |')
    print('|' + '---|' * (len(head)))
    for k in keys:
        print('| ' + k + ' | ' + ' | '.join(str(res[p][k]) for p in res) + ' |')


if __name__ == '__main__':
    main()
