"""Đọc thư mục ảnh trên Google Drive (đã chia sẻ "Bất kỳ ai có đường liên kết")
và ghi anh.json: { "mã số": "ID file trên Drive" }.
Tên ảnh là mã số của người đó, ví dụ 20.jpg, A01.png, "20 - Đỗ Thị Kim Thảo.jpg".
Chạy: python tools/cap_nhat_anh.py  (đọc link thư mục từ config.js, mục anhThuMuc)
"""
import html, json, re, sys, urllib.request
from pathlib import Path

GOC = Path(__file__).resolve().parent.parent
DUOI_ANH = ('.jpg', '.jpeg', '.png', '.webp', '.gif', '.heic')


def id_thu_muc():
    cfg = (GOC / 'config.js').read_text(encoding='utf-8')
    m = re.search(r'^\s*anhThuMuc:\s*"([^"]*)"', cfg, re.M)
    u = m.group(1).strip() if m else ''
    m = re.search(r'folders/([\w-]{10,})', u) or re.search(r'[?&]id=([\w-]{10,})', u) or re.fullmatch(r'([\w-]{20,})', u)
    return m.group(1) if m else None


def doc_thu_muc(fid, seen=None):
    """Trả về [(id file, tên file)], đọc cả thư mục con."""
    seen = seen or set()
    if fid in seen:
        return []
    seen.add(fid)
    req = urllib.request.Request(f'https://drive.google.com/embeddedfolderview?id={fid}',
                                 headers={'User-Agent': 'Mozilla/5.0'})
    s = urllib.request.urlopen(req, timeout=60).read().decode('utf-8')
    if '<title>' not in s:
        raise SystemExit('Không đọc được thư mục — kiểm tra quyền chia sẻ "Bất kỳ ai có đường liên kết".')
    ra = []
    for href, ten in re.findall(r'<a href="([^"]+)"[^>]*>.*?<div class="flip-entry-title">(.*?)</div>', s, re.S):
        ten = html.unescape(ten).strip()
        m = re.search(r'/file/d/([\w-]+)', href)
        if m:
            ra.append((m.group(1), ten))
            continue
        m = re.search(r'folders/([\w-]+)', href)
        if m:
            ra += doc_thu_muc(m.group(1), seen)
    return ra


def main():
    fid = id_thu_muc()
    out = GOC / 'anh.json'
    tep = doc_thu_muc(fid) if fid else []
    if not fid:
        print('config.js chưa có anhThuMuc — chỉ đọc thư mục anh/.')
    bang = {}
    # Ảnh để sẵn trong thư mục anh/ của trang (đặt tên theo mã số) — ưu tiên hơn ảnh trên Drive
    for f in sorted((GOC / 'anh').glob('*')):
        if f.suffix.lower() in DUOI_ANH and f.suffix.lower() != '.heic':
            dau = re.match(r'[^\s_\-–.]+', f.stem.strip())
            for k in {f.stem.strip(), dau.group(0) if dau else f.stem.strip()}:
                bang.setdefault(k, 'anh/' + f.name)
    for file_id, ten in sorted(tep, key=lambda x: x[1]):
        goc, duoi = (ten.rsplit('.', 1) + [''])[:2]
        if '.' + duoi.lower() not in DUOI_ANH:
            continue
        ma = goc.strip()
        dau = re.match(r'[^\s_\-–.]+', ma)       # "20 - Tên" -> "20"
        for k in {ma, dau.group(0) if dau else ma}:
            bang.setdefault(k, file_id)
    moi = json.dumps(bang, ensure_ascii=False, indent=0, sort_keys=True) + '\n'
    cu = out.read_text(encoding='utf-8') if out.exists() else ''
    if moi != cu:
        out.write_text(moi, encoding='utf-8')
        print(f'Đã cập nhật anh.json: {len(tep)} tệp trên Drive, {len(bang)} mã số có ảnh.')
    else:
        print(f'Không có gì mới ({len(tep)} tệp).')


if __name__ == '__main__':
    sys.exit(main())
