"""T4의 45쌍을 네 비교로 판정한다. usage: practical.py <texteq dir>"""
import csv, sys, os
src = sys.argv[1]
F = '　'
P = [
    ('01 같은 값', '가람상사', '가람상사'), ('02 대소문자', 'Abc-01', 'ABC-01'),
    ('03 전각 괄호', '（주）가람', '(주)가람'), ('04 전각 영숫자', 'ＡＢ１２', 'AB12'),
    ('05 반각 가나', 'ｶﾅ', 'カナ'), ('06 안쪽 전각 공백', '가람' + F + '상사', '가람 상사'),
    ('07 뒤 공백', '가람 ', '가람'), ('08 앞 전각 공백', F + '가람', '가람'), ('09 뒤 전각 공백', '가람' + F, '가람'),
    ('10 앞 NBSP', ' 가람', '가람'), ('11 소프트 하이픈', '가­람', '가람'), ('12 폭 없는 공백', '가​람', '가람'),
    ('13 BOM', '﻿가람', '가람'), ('14 LRM', '가람‎', '가람'), ('15 ZWJ', '가‍람', '가람'),
    ('16 (주) 기호', '㈱가람', '(주)가람'), ('17 kg 기호', '5㎏', '5kg'), ('18 m2 기호', '84㎡', '84m2'),
    ('19 원문자', '①번', '1번'), ('20 위첨자 2', 'm²', 'm2'), ('21 No 기호', '№1', 'No1'),
    ('22 섭씨 기호', '25℃', '25°C'), ('23 로마 숫자', 'Ⅱ급', 'II급'),
    ('24 풀어 쓴 한글', '한글', '한글'), ('25 풀어 쓴 악센트', 'café', 'café'),
    ('26 역슬래시와 원화', '\\100', '₩100'), ('27 전각 원화', '￦100', '₩100'),
    ('28 둥근 작은따옴표', 'O’Neil', "O'Neil"), ('29 en 대시', 'A–1', 'A-1'), ('30 유니코드 하이픈', 'A‐1', 'A-1'),
    ('31 빼기 기호', 'A−1', 'A-1'), ('32 가운뎃점과 아래아', '가·나', '가ㆍ나'),
    ('33 가타카나 가운뎃점', '가・나', '가·나'), ('34 전각 물결', '1～2', '1~2'), ('35 물결 대시', '1〜2', '1~2'),
    ('36 말줄임표', '등…', '등...'), ('37 히라가나와 가타카나', 'あい', 'アイ'),
    ('38 호환 한자 이', '李철수', '李철수'), ('39 호환 한자 김', '金철수', '金철수'),
    ('40 에스체트', 'Straße', 'Strasse'), ('41 이모지 변형 선택자', '☎️02', '☎02'),
    ('42 상표 기호', '가람™', '가람TM'), ('43 호환 낱자와 반각 낱자', 'ㄱ팀', 'ﾡ팀'),
    ('44 전각 숫자 코드', 'A-０１', 'A-01'), ('45 탭', '가\t람', '가 람'),
]
rows = list(csv.DictReader(open(os.path.join(src, 'practical.csv'), encoding='cp949')))
an = {int(r['i']): set(int(x) for x in r['visible'].split()) for r in csv.DictReader(open(os.path.join(src, 'practical_anom.csv'), encoding='cp949'))}
by = {r['cps']: r for r in rows}


def key(s):
    return ' '.join(format(ord(c), 'X') for c in s)


def same_xl(a, b):
    ia, ib = int(a['i']), int(b['i'])
    if ia in an:
        return ib in an[ia]
    if ib in an:
        return ia in an[ib]
    return a['xl'] == b['xl']


print('| 쌍 | 엑셀 필터 | 정렬 키 | StrComp | 텍스트 Dictionary |')
print('|---|---|---|---|---|')
cnt = {'sk': 0, 'sc': 0, 'dc': 0}
strict = {'sk': [], 'sc': [], 'dc': []}
for name, x, y in P:
    a, b = by[key(x)], by[key(y)]
    xl = same_xl(a, b)
    cells = ['같음' if xl else '다름']
    for k in ('sk', 'sc', 'dc'):
        v = a[k] == b[k]
        cells.append('같음' if v else '다름')
        if v == xl:
            cnt[k] += 1
        elif xl and not v:
            strict[k].append(name[:2])
    print(f'| {name} | ' + ' | '.join(cells) + ' |')
print()
print('엑셀과 판정이 같은 쌍 수:', cnt)
print('엑셀은 같다는데 다르다고 본 쌍:', strict)
