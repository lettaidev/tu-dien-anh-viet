# -*- coding: utf-8 -*-
"""
Bien dich tu dien anh-viet.jsonl -> anh-viet-nghia.tsv (nghia ngan theo tu loai)
cho macro Word TuDienAnhViet. File anh-viet.tsv goc van duoc dung de tra nghia day du.

Moi dong:  khoa <TAB> nghia-ngan-theo-tu-loai
  - khoa: chu thuong; tu viet HOA toan bo (NASA, AND) co tien to "^"
  - nghia ngan: "n:quan ao|vt:mac quan ao cho|z:su nhoi thit"
      n=danh tu  vt=ngoai dong tu  vi=noi dong tu  v=dong tu
      a=tinh tu  r=pho tu  p=gioi tu  c=lien tu  d=dai tu/han dinh tu
      i=than tu  x=khong ro tu loai  z=chi co nghia chuyen nganh
      q=dang qua khu bat quy tac (built, went): nghia cua dong tu goc

Chay:  python build_tudien.py anh-viet.jsonl anh-viet-nghia.tsv nghia-thong-dung.tsv

nghia-thong-dung.tsv (tuy chon): lop nghia thong dung cho ~10.000 tu va cum tu hay gap,
ghi de nghia rut tu tu dien. Dong 'cum tu<TAB>-' nghia la KHONG ghep cum tu do khi dich.
"""
import json, re, sys, unicodedata

POS_ORDER = ['n', 'a', 'vt', 'vi', 'v', 'r', 'p', 'c', 'd', 'i', 'x', 'z']
BAD_LABELS = ('từ mỹ', 'lóng', 'thông tục', 'cổ', 'nghĩa bóng', 'thơ ca', 'hiếm', 'đùa', 'địa phương',
              'ê-cốt', 'quân sự', 'pháp lý', 'tôn giáo', 'kinh thánh', 'sân khấu', 'hàng hải',
              'thể dục', 'tục', 'mỉa mai', 'văn học', 'econ', 'tech', 'kỹ thuật')


def pos_codes(label):
    """Nhan tu loai tieng Viet -> danh sach ma."""
    s = label.lower()
    s = re.sub(r'\([^)]*\)', ' ', s)
    out = []
    if 'viết tắt' in label.lower():
        return ['x']
    if 'thành ngữ' in s:
        return []
    if 'danh từ' in s:
        out.append('n')
    if 'ngoại động từ' in s:
        out.append('vt')
    if 'nội động từ' in s:
        out.append('vi')
    if 'động từ' in s.replace('ngoại động từ', '').replace('nội động từ', ''):
        out.append('v')
    if any(k in s for k in ('tính từ sở hữu', 'tính từ chỉ định', 'đại từ', 'mạo từ')):
        out.append('d')
    elif 'tính từ' in s or 'định ngữ' in s:
        out.append('a')
    if 'phó từ' in s:
        out.append('r')
    if 'giới từ' in s:
        out.append('p')
    if 'liên từ' in s:
        out.append('c')
    if 'thán từ' in s:
        out.append('i')
    return out or ['x']


def leading_label(sense):
    m = re.match(r'^\(([^)]*)\)', sense)
    return m.group(1).strip() if m else None


def clean(sense):
    s = sense.strip().lstrip('-').strip()
    r, d = '', 0
    for ch in s:
        if ch == '(':
            d += 1; continue
        if ch == ')':
            d = max(0, d - 1); continue
        if d == 0:
            if ch in ';,': break
            r += ch
    r = re.sub(r'<[^>]*>', '', r.split('//')[0])
    r = ' '.join(r.split()).strip(' .:!')
    r = r.replace('|', '/')
    return r


def xref_target(sense):
    s = sense.strip().lstrip('-').strip()
    m = re.match(r'^(?:\((?:xem|như)\)|xem|cách viết khác\s*:?)\s*([A-Za-z][A-Za-z\' -]*)$', s, re.I)
    return m.group(1).strip().lower() if m else None


def star_xref(label):
    m = re.search(r'(?:xem|của)\s+([A-Za-z][A-Za-z\'-]*)\s*$', label.strip())
    if not m:
        return None, None
    l = label.lower()
    if 'số nhiều' in l and 'của' in l:
        kind = 'n'
    elif 'xem' in l and 'của' not in l:
        kind = '*'
    else:
        kind = 'v'
    return m.group(1).lower(), kind


def parse(defn):
    """Tra ve list (ma, [cac nghia]) va list tham chieu."""
    secs = []          # [code_list, senses, specialized]
    cur = None
    refs = []          # (target, kind)  tu dong '*' tham chieu
    in_idiom = False
    for raw in defn.split('\\n'):
        s = raw.strip()
        if not s:
            continue
        c = s[0]
        if c == '@':
            in_idiom = False
            if s.startswith('@Chuyên ngành') or s.startswith('@Lĩnh vực'):
                cur = [['z'], [], True]
                secs.append(cur)
            else:
                cur = [['x'], [], False]   # dau muc khong co tu loai
                secs.append(cur)
        elif c == '*':
            in_idiom = False
            lab = s[1:].strip()
            t, kind = star_xref(lab)
            if t:
                refs.append((t, kind))
            cur = [pos_codes(lab), [], False]
            secs.append(cur)
        elif c == '!':
            in_idiom = True
        elif c == '-' and not in_idiom and cur is not None:
            cur[1].append(s)
    return secs, refs


def ordered_senses(senses):
    """Nghia khong co nhan linh vuc truoc, nghia co nhan (tu My, y hoc...) sau."""
    def plain(x):
        lb = leading_label(x.lstrip('-').strip())
        return lb is None or not any(b in lb.lower() for b in BAD_LABELS)
    return [x for x in senses if plain(x)] + [x for x in senses if not plain(x)]


CODES_OK = {'n', 'v', 'vt', 'vi', 'a', 'r', 'p', 'c', 'd'}


def load_curated(path):
    """nghia-thong-dung.tsv: tu<TAB>ma:nghia|ma:nghia (thu tu = muc do thong dung) hoac '-'."""
    cur = {}
    if not path:
        return cur
    try:
        f = open(path, encoding='utf-8')
    except OSError:
        return cur
    for line in f:
        line = line.rstrip('\n').rstrip('\r')
        if '\t' not in line or line.startswith('#'):
            continue
        w, codes = line.split('\t', 1)
        w = unicodedata.normalize('NFC', ' '.join(w.split()).lower())
        codes = unicodedata.normalize('NFC', codes.strip())
        if codes == '-' or not codes:
            cur[w] = None
            continue
        parts = []
        seen = set()
        for p in codes.split('|'):
            if ':' not in p:
                continue
            c, g = p.split(':', 1)
            c = c.strip(); g = ' '.join(g.replace(':', ' ').split())
            if c in CODES_OK and g and g != '-' and c not in seen:
                parts.append(c + ':' + g); seen.add(c)
        cur[w] = '|'.join(parts) + '|u:1' if parts else None
    return cur


def main(src, dst, curated_path=None):
    raw = {}
    order = []
    with open(src, encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            o = json.loads(line)
            w = unicodedata.normalize('NFC', o['word'].strip())
            d = unicodedata.normalize('NFC', o['definition'])
            d = d.replace('\r', '').replace('\n', '\\n')   # xuong dong that -> ky hieu \n
            w = ' '.join(w.split())
            if not w:
                continue
            k = w.lower()
            exact = (w == k)
            if len(w) > 1 and not exact and w == w.upper():
                k = '^' + k
            if k in raw:
                if exact and not raw[k][1]:
                    raw[k] = [d + '\\n' + raw[k][0], True]
                else:
                    raw[k][0] += '\\n' + d
            else:
                raw[k] = [d, exact]
                order.append(k)

    parsed = {k: parse(v[0]) for k, v in raw.items()}

    def glosses(k, depth=0):
        secs, refs = parsed[k]
        out = {}
        zg = None
        for codes, senses, sp in secs:
            g = None
            for x in ordered_senses(senses):
                t = xref_target(x)
                if t:
                    if depth < 2 and t in parsed and t != k:
                        tg = glosses(t, depth + 1)
                        g = next((tg[c] for c in codes if c in tg), None) or \
                            next((v for c, v in tg.items() if c != 'z'), None)
                    if g:
                        break
                    continue
                g = clean(x)
                if g:
                    break
            if not g:
                continue
            if 'z' in codes:
                zg = zg or g
                continue
            for c in codes:
                out.setdefault(c, g)
        # tham chieu dang "* thoi qua khu cua find", "* so nhieu cua mouse", "* xem go"
        if depth < 2:
            for t, kind in refs:
                if t not in parsed or t == k:
                    continue
                tg = glosses(t, depth + 1)
                if kind == 'v':
                    vg = tg.get('vt') or tg.get('v') or tg.get('vi')
                    if vg:
                        out.setdefault('q', vg)
                for c, g in tg.items():
                    if c == 'z':
                        continue
                    if kind == '*' or (kind == 'v' and c in ('vt', 'vi', 'v')) or (kind == 'n' and c == 'n'):
                        out.setdefault(c, g)
        if not out and zg:
            out['z'] = zg
        return out

    cur = load_curated(curated_path)
    n = 0
    with open(dst, 'w', encoding='utf-8', newline='\n') as f:
        # tu / cum tu da duoc chon nghia thong dung (co ma u:1)
        for k, gs in cur.items():
            if gs:
                f.write(k + '\t' + gs + '\n'); n += 1
        f.write('khoa\tnghia\n')
        for k in order:
            if k in cur:
                continue        # da co nghia thong dung, hoac cum tu bi loai ('-')
            g = glosses(k)
            gs = '|'.join(c + ':' + g[c] for c in POS_ORDER + ['q'] if c in g)
            if not gs:
                continue
            f.write(k + '\t' + gs + '\n')
            n += 1
    print('Da ghi', n, 'muc ->', dst)


if __name__ == '__main__':
    main(sys.argv[1] if len(sys.argv) > 1 else 'anh-viet.jsonl',
         sys.argv[2] if len(sys.argv) > 2 else 'anh-viet-nghia.tsv',
         sys.argv[3] if len(sys.argv) > 3 else 'nghia-thong-dung.tsv')
