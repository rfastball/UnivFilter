"""통합 문서(.xlsx/.xlsm)의 문자열에 평범하지 않은 글자가 얼마나 있는지 센다.

평범한 글자 = ASCII 인쇄 문자(U+0020~007E)와 한글 음절(U+AC00~D7A3). 엔진(modTextKey.IsPlain)과 같은 기준이다.
열의 표시값이 전부 평범하면 완전일치는 텍스트 비교 스캔을, 아니면 매칭 키 경로를 탄다.

쓰기: python census.py 파일1.xlsx [파일2.xlsm ...]
읽는 것: 셀의 텍스트 값(공유 문자열, 시트 안 문자열)과 사용자 지정 표시 형식. 파일을 열어 고치지 않는다. .xlsb는 읽지 못한다.
세는 단위는 "서로 다른 문자열"이다(같은 문자열이 몇 셀에 있는지는 세지 않는다).
"""
import collections
import re
import sys
import unicodedata
import zipfile
from xml.etree import ElementTree as ET

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
NOT_PLAIN = re.compile('[^ -~가-힣]')


def strings(z):
    # Excel이 저장한 파일은 공유 문자열(si), 라이브러리가 만든 파일은 시트 안 문자열(is)에 텍스트가 있다
    parts = [n for n in z.namelist() if n == 'xl/sharedStrings.xml' or n.startswith('xl/worksheets/sheet')]
    seen = set()
    for part in parts:
        for _, el in ET.iterparse(z.open(part)):
            if el.tag in (NS + 'si', NS + 'is'):
                # 바로 아래 t와 서식 조각(r)의 t만 읽는다. 윗주(rPh)는 표시값이 아니다
                s = ''.join((t.text or '') for c in el
                            for t in ([c] if c.tag == NS + 't' else c.findall(NS + 't') if c.tag == NS + 'r' else []))
                el.clear()
                if s not in seen:
                    seen.add(s)
                    yield s


def formats(z):
    if 'xl/styles.xml' not in z.namelist():
        return []
    root = ET.parse(z.open('xl/styles.xml')).getroot()
    return [f.get('formatCode', '') for f in root.iter(NS + 'numFmt')]


def label(ch):
    cp = ord(ch)
    shown = ch if cp > 0x20 and unicodedata.category(ch)[0] not in 'CZM' else ' '
    return 'U+%04X %s %s' % (cp, shown, unicodedata.name(ch, '(이름 없음)'))


def census(path):
    z = zipfile.ZipFile(path)
    total = odd = 0
    chars = collections.Counter()
    for s in strings(z):
        s = s.strip(' ')                      # 엔진도 가장자리 ASCII 공백은 지운다
        if not s:
            continue
        total += 1
        found = set(NOT_PLAIN.findall(s))
        if found:
            odd += 1
            chars.update(found)
    print('== %s' % path)
    print('서로 다른 문자열 %d개 중 평범하지 않은 글자가 든 것 %d개 (%.1f%%)'
          % (total, odd, 100.0 * odd / total if total else 0))
    for ch, n in chars.most_common(30):
        print('  %6d  %s' % (n, label(ch)))
    odd_fmts = [f for f in formats(z) if NOT_PLAIN.search(f)]
    if odd_fmts:
        print('평범하지 않은 글자가 든 표시 형식 %d개(이 형식의 숫자 열은 매칭 키 경로):' % len(odd_fmts))
        for f in odd_fmts[:20]:
            print('  ' + f)


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    for p in sys.argv[1:]:
        census(p)
