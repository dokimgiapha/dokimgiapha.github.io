"""Dựng lại file nhập liệu theo chi/đời từ file đang dùng (tải Google Sheet về dạng .xlsx), giữ nguyên dữ liệu và mã.
Dùng: python tools/tao_file_nhap_lieu.py <file đang dùng.xlsx> <file mới.xlsx>
"""
import re
import sys
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

CHI = [('Chi Giáp', 'G'), ('Chi Ất', 'A'), ('Chi Bính', 'B'), ('Chi Đinh', 'D')]
MAU_TAB = {'Tổ': '8B1E1E', 'Chi Giáp': '2E7D32', 'Chi Ất': '1565C0', 'Chi Bính': 'EF6C00', 'Chi Đinh': '6A1B9A'}
DU = 15              # khối đã nhập gần hết chỗ (còn dưới 5 dòng, từ 30 người) thì thêm chừng này dòng trống
TRONG = 120          # số dòng cho khối chưa có ai, ở chi đông người
HET = '— HẾT'
NEN_DOI = ['FFF8E6', 'EFF6EC', 'EDF4FB', 'FBF0F3', 'F4F0FA']
COT = [('Mã', 8), ('Đời', 5), ('Họ tên', 26), ('Giới tính', 9), ('Con của', 24), ('Con thứ', 8),
       ('Vợ/chồng của', 24), ('Con của bà', 22), ('Con nuôi', 10), ('(tự động) trong họ', 20), ('(tự động) dâu rể', 20),
       ('Kiểm tra', 24), ('Tên khác', 16),
       ('Năm sinh', 11), ('Năm mất', 11), ('Ngày giỗ (âm lịch)', 11), ('Nơi sinh', 18), ('Nơi an táng', 18),
       ('Nghề nghiệp / Chức vụ', 18), ('Ghi chú', 40), ('Ảnh', 16)]
# Hai cột ẩn J, K đứng trước cột Kiểm tra để khi kéo/sao chép dòng thì công thức đi theo.
NHAP = [t for t, _ in COT if not t.startswith('(') and t != 'Kiểm tra']
CHINH, TUY = PatternFill('solid', fgColor='8B1E1E'), PatternFill('solid', fgColor='7A6A58')
VIEN = Border(*[Side(style='thin', color='D9CCB0')] * 4)
F = 'Arial'


def doc(tep):
    """Đọc file nhập liệu hiện có: (trang, đời) -> danh sách dòng {tên cột: giá trị}, giữ nguyên mã và thứ tự."""
    wb = load_workbook(tep)
    khoi = {}
    for trang in ['Tổ'] + [t for t, _ in CHI]:
        rows = wb[trang].iter_rows(values_only=True)
        dau, doi = next(rows), None
        for r in rows:
            m = re.match(r'ĐỜI THỨ (\d+)', str(r[0] or ''))
            if m:
                doi = int(m[1]); khoi[trang, doi] = []
            elif not r[0] and r[2]:
                raise SystemExit(f'Trang {trang}: "{r[2]}" chưa có Mã. Ghi mã rồi chạy lại.')
            elif doi and r[0] and not str(r[0]).startswith(HET):
                khoi[trang, doi].append({k: str(v).strip() for k, v in zip(dau, r)
                                         if k in NHAP and v is not None and str(v).strip()})
    return khoi


def main(cu, moi):
    khoi = doc(cu)
    so_nguoi = sum('Họ tên' in p for ds in khoi.values() for p in ds)

    wb = Workbook()
    hd = wb.active; hd.title = 'Hướng dẫn'
    vung = {}      # (trang, đời) -> (dòng đầu, dòng cuối)
    for trang, chu in [('Tổ', 'T')] + CHI:
        ws = wb.create_sheet(trang)
        ws.sheet_properties.tabColor = MAU_TAB[trang]
        for i, (t, w) in enumerate(COT, 1):
            c = ws.cell(1, i, t)
            c.font = Font(name=F, bold=True, color='FFFFFF', size=10)
            c.fill = CHINH if i <= 12 else TUY
            c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
            ws.column_dimensions[c.column_letter].width = w
        ws.row_dimensions[1].height = 34
        ws.freeze_panes = 'D2'
        ws.column_dimensions['J'].hidden = ws.column_dimensions['K'].hidden = True
        dong_chi = sum('Họ tên' in p for (t, _), ds in khoi.items() if t == trang for p in ds) >= 20
        dong = 2
        for doi in ([1] if trang == 'Tổ' else range(2, 11)):
            c = ws.cell(dong, 1, f'ĐỜI THỨ {doi}' + ('' if trang == 'Tổ' else f'  –  {trang.upper()}'))
            for i in range(1, len(COT) + 1):
                ws.cell(dong, i).fill = PatternFill('solid', fgColor=MAU_TAB[trang])
            c.font = Font(name=F, bold=True, color='FFFFFF', size=12)
            ws.row_dimensions[dong].height = 24
            dau = dong + 1
            hang = khoi.get((trang, doi), [])
            co = sum('Họ tên' in p for p in hang)
            n = len(hang)
            if co >= 30 and n - co < 5: n += DU
            if not co and dong_chi and doi > 4: n = max(n, TRONG)
            da_co = {p['Mã'] for p in hang}
            moi_ma = (f'{chu}{doi}{k:02d}' for k in range(1, 9999))
            for k in range(n):
                r = dau + k
                p = hang[k] if k < len(hang) else {'Mã': next(m for m in moi_ma if m not in da_co)}
                gt = [p.get(t) if t in NHAP else None for t, _ in COT]
                gt[1] = str(doi)
                nen = PatternFill('solid', fgColor=NEN_DOI[doi % 5])
                for i, v in enumerate(gt, 1):
                    c = ws.cell(r, i, v)
                    c.number_format = '@'; c.border = VIEN
                    c.font = Font(name=F, size=10, bold=(i == 3), color='7A6A58' if i <= 2 else '2B2118')
                    c.alignment = Alignment(vertical='center', wrap_text=(i == 20), horizontal='center' if i in (1, 2, 4, 6, 9) else None)
                    if i <= 2:
                        c.fill = nen
                # INDEX(cột, ROW()) thay cho C5, G5…: cắt/dán hay kéo ô sang dòng khác thì công thức vẫn đọc đúng dòng của nó
                o = lambda cot: f'TRIM(INDEX(${cot}:${cot},ROW()))'
                nguon_cha = "'Tổ'!" if doi == 2 else ''
                lech = lambda cot, vung_ten: f'AND(ISNUMBER(SEARCH("·",{o(cot)})),ISNA(MATCH({o(cot)},{vung_ten},0)))'
                kiem = [(f'{o("C")}=""', ''), (f'{o("A")}=""', '⚠ Thiếu mã'), (f'COUNTIF($A:$A,{o("A")})>1', '⚠ Trùng mã'),
                        (f'{o("J")}&{o("K")}=""', '⚠ Dòng thiếu cột ẩn J, K')]
                if trang != 'Tổ':
                    kiem += [(f'AND({o("E")}="",{o("G")}="")', '⚠ Chọn cha hoặc vợ/chồng'),
                             (f'AND({o("E")}<>"",{o("G")}<>"")', '⚠ Chỉ chọn 1: cha hoặc vợ/chồng'),
                             (lech('E', f'{nguon_cha}$J:$J'), '⚠ Mã khác tên: chọn lại Con của')]
                kiem += [(lech('G', '$J:$J'), '⚠ Mã khác tên: chọn lại Vợ/chồng của'), (f'{o("D")}=""', '⚠ Chọn giới tính')]
                kt = ws.cell(r, 12, '=' + ''.join(f'IF({dk},"{loi}",' for dk, loi in kiem) + '"✓ Đủ"' + ')' * len(kiem))
                kt.number_format = 'General'; kt.border = VIEN; kt.font = Font(name=F, size=9, color='2E7D32')
                for cot, dau_so in ((10, '<>'), (11, '=')):
                    x = ws.cell(r, cot, f'=IF(OR({o("C")}="",{o("G")}{dau_so}""),"",{o("A")}&" · "&{o("C")})'); x.number_format = 'General'
                    x.font = Font(name=F, size=9, color='999999')
            het = dau + n - 1
            # Vùng tính cả dải tiêu đề trên và dưới, để thêm dòng ở đầu/cuối khối vẫn nằm trong danh sách
            vung[trang, doi] = (dau - 1, het + 1)

            def chon(cot, nguon, tieu, loi):
                dv = DataValidation(type='list', formula1=nguon, allow_blank=True, showErrorMessage=False)
                dv.promptTitle, dv.prompt, dv.showInputMessage = tieu, loi, True
                ws.add_data_validation(dv); dv.add(f'{cot}{dau}:{cot}{het}')
            chon('D', '"Nam,Nữ"', 'Giới tính', 'Chọn Nam hoặc Nữ.')
            chon('I', '"Có,Con thừa tự"', 'Con nuôi', 'Con đẻ thì để trống.')
            if doi > 1:
                t2, (a, b) = (('Tổ', vung['Tổ', 1]) if doi == 2 else (trang, vung[trang, doi - 1]))
                chon('E', f"'{t2}'!$J${a}:$J${b}", 'Con của', f'Chọn cha (đời {doi - 1}). Dâu, rể thì để trống ô này.')
                chon('H', f"'{t2}'!$K${a}:$K${b}", 'Con của bà', 'Chỉ cần chọn khi người cha có từ 2 vợ trở lên.')
            chon('G', f'$J${dau - 1}:$J${het + 1}', 'Vợ/chồng của', 'Chỉ dùng cho dâu, rể: chọn chồng (hoặc vợ) là người trong họ.')
            dong = het + 1
        cuoi_dong = dong - 1
        ws.cell(dong, 1, f'{HET} {trang.upper()} —').font = Font(name=F, bold=True, color='FFFFFF', size=10)
        for i in range(1, len(COT) + 1):
            ws.cell(dong, i).fill = PatternFill('solid', fgColor=MAU_TAB[trang])
        # Tô màu tự động
        v = f'A2:U{cuoi_dong}'
        ws.conditional_formatting.add(f'L2:L{cuoi_dong}', FormulaRule(formula=['LEFT($L2,1)="⚠"'], fill=PatternFill('solid', bgColor='FFD9D0'), font=Font(color='B3261E', bold=True)))
        ws.conditional_formatting.add(f'C2:I{cuoi_dong}', FormulaRule(formula=['AND(TRIM($C2)<>"",TRIM($G2)<>"")'], fill=PatternFill('solid', bgColor='FCE9EF')))
        ws.conditional_formatting.add(f'C2:I{cuoi_dong}', FormulaRule(formula=['AND(TRIM($C2)<>"",TRIM($I2)<>"")'], fill=PatternFill('solid', bgColor='EADFF6')))

    # ---- Trang hướng dẫn + mục lục ----
    hd.sheet_view.showGridLines = False
    hd.sheet_properties.tabColor = 'C9A227'
    for c, w in zip('ABCDEFG', (3, 24, 14, 14, 14, 14, 14)):
        hd.column_dimensions[c].width = w
    hd['B2'] = 'NHẬP LIỆU GIA PHẢ HỌ ĐỖ KIM'; hd['B2'].font = Font(name=F, bold=True, size=16, color='8B1E1E')
    hd['B3'] = 'Mỗi chi một trang tính; trong mỗi trang, mỗi đời một khối riêng. Bấm vào số để tới đúng khối.'
    hd['B3'].font = Font(name=F, size=10, color='7A6A58')
    def dau_bang(c, t):
        c.value = t; c.font = Font(name=F, bold=True, color='FFFFFF'); c.fill = CHINH
        c.alignment = Alignment(horizontal='center'); c.border = VIEN
    dau_bang(hd['B5'], 'Số người đã nhập')
    for j, (t, _) in enumerate(CHI): dau_bang(hd.cell(5, 3 + j), t)
    dau_bang(hd['G5'], 'Cộng')
    for doi in range(1, 11):
        r = 5 + doi
        hd.cell(r, 2, f'Đời {doi}' + (' (trang Tổ)' if doi == 1 else ''))
        if doi == 1:
            a, b = vung['Tổ', 1]
            hd.cell(r, 7, f"=COUNTA('Tổ'!C{a}:C{b})").hyperlink = Hyperlink(ref=f'G{r}', location=f"'Tổ'!C{a + 1}")
        else:
            for j, (t, _) in enumerate(CHI):
                a, b = vung[t, doi]
                hd.cell(r, 3 + j, f"=COUNTA('{t}'!C{a}:C{b})").hyperlink = Hyperlink(ref=f'{"CDEF"[j]}{r}', location=f"'{t}'!C{a + 1}")
            hd.cell(r, 7, f'=SUM(C{r}:F{r})')
    hd['B16'] = 'Cộng'
    for c in 'CDEFG': hd[f'{c}16'] = f'=SUM({c}6:{c}15)'
    hd['B17'] = 'Dòng cần sửa (⚠)'
    for j, (t, _) in enumerate(CHI): hd.cell(17, 3 + j, f"=COUNTIF('{t}'!L:L,\"⚠*\")")
    hd['G17'] = "=SUM(C17:F17)+COUNTIF('Tổ'!L:L,\"⚠*\")"
    for r in range(6, 18):
        for i in range(2, 8):
            c = hd.cell(r, i); c.border = VIEN
            c.font = Font(name=F, size=10, bold=r > 15 or i in (2, 7), color='1155CC' if c.hyperlink else '2B2118', underline='single' if c.hyperlink else None)
            if i > 2: c.alignment = Alignment(horizontal='center')
    muc = [
        ('THÊM MỘT NGƯỜI CON', 'Mở trang của chi, tới khối đúng đời, gõ tên vào dòng trống (mã đã in sẵn). Chọn Giới tính, chọn cha ở cột "Con của", ghi Con thứ.'),
        ('THÊM VỢ HOẶC CHỒNG', 'Gõ tên vào một dòng trống cùng khối đời với chồng/vợ, rồi chọn người đó ở cột "Vợ/chồng của". Để trống cột "Con của". Dòng sẽ đổi nền hồng.'),
        ('KHÔNG CẦN ĐÚNG THỨ TỰ', 'Trong khối, dòng nào trước dòng nào sau đều được: trang web tự xếp theo cha và Con thứ. Sót người thì ghi vào dòng trống cuối khối; đừng cắt/dán đẩy những người đã nhập xuống, vì họ sẽ bị đổi sang mã khác.'),
        ('MẸ', 'Không phải ghi. Cha có một vợ thì trang web tự hiểu. Cha có từ 2 vợ trở lên mới chọn ở cột "Con của bà".'),
        ('CON NUÔI', 'Chọn "Có" hoặc "Con thừa tự" ở cột Con nuôi; con đẻ để trống. Cột "Con của" ghi cha nuôi.'),
        ('SỬA', 'Sửa thẳng vào ô. Không đổi cột Mã của người đã nhập, vì con cháu và ảnh gắn theo mã. Đổi tên một người thì các ô đã chọn người đó vẫn đúng, vì trang web đọc theo mã.'),
        ('XOÁ', 'Xoá nội dung các ô từ Họ tên trở đi, giữ nguyên Mã. Không xoá cả dòng tiêu đề màu của đời.'),
        ('HẾT DÒNG TRỐNG', 'Khi còn 1 dòng trống: bấm vào số dòng đó ở lề trái để chọn cả dòng, chèn 1 dòng bên dưới, sao chép cả dòng trống dán vào dòng mới, rồi sửa Mã thành số kế tiếp chưa dùng (ví dụ sau G445 là G446). Phải sao chép cả dòng, không chỉ vài ô.'),
        ('CỘT KIỂM TRA', '"✓ Đủ" là được. Có dấu ⚠ thì làm theo lời nhắc.'),
        ('MÃ', 'Chữ đầu là chi (G Giáp, A Ất, B Bính, D Đinh, T Tổ), tiếp theo là đời, hai số cuối là số thứ tự. Ví dụ G301: chi Giáp, đời 3, người số 01. Ảnh đặt tên theo mã: G301.jpg.'),
        ('KHÔNG ĐƯỢC', 'Đổi tên các trang tính, đổi tên ô tiêu đề, hoặc dùng bộ lọc/ẩn dòng: có thể làm trang web đọc thiếu người.'),
    ]
    for k, (a, b) in enumerate(muc):
        r = 19 + k
        hd.cell(r, 2, a).font = Font(name=F, bold=True, size=10, color='8B1E1E')
        hd.cell(r, 3, b).font = Font(name=F, size=10)
        hd.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
        hd.cell(r, 2).alignment = hd.cell(r, 3).alignment = Alignment(wrap_text=True, vertical='top')
        hd.row_dimensions[r].height = 46
    wb.save(moi)
    print('Đã ghi', moi, '-', so_nguoi, 'người;', {t: wb[t].max_row for t in wb.sheetnames})


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    main(sys.argv[1], sys.argv[2])
