"""Tạo file nhập liệu theo chi/đời từ file kiểu cũ (một trang GiaPha, liên kết bằng ID).
Dùng: python tools/tao_file_nhap_lieu.py <file cũ.xlsx> <file mới.xlsx> [mã cuối cùng cần lấy]
"""
import sys
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

CHI = [('Chi Giáp', 'G'), ('Chi Ất', 'A'), ('Chi Bính', 'B'), ('Chi Đinh', 'D')]
MAU_TAB = {'Tổ': '8B1E1E', 'Chi Giáp': '2E7D32', 'Chi Ất': '1565C0', 'Chi Bính': 'EF6C00', 'Chi Đinh': '6A1B9A'}
DU = {1: 2, 2: 6, 3: 15, 4: 40, 5: 50, 6: 60, 7: 60, 8: 60, 9: 50, 10: 50}     # số dòng trống mỗi đời
NEN_DOI = ['FFF8E6', 'EFF6EC', 'EDF4FB', 'FBF0F3', 'F4F0FA']
COT = [('Mã', 8), ('Đời', 5), ('Họ tên', 26), ('Giới tính', 9), ('Con của', 24), ('Con thứ', 8),
       ('Vợ/chồng của', 24), ('Con của bà', 22), ('Con nuôi', 10), ('Kiểm tra', 24), ('Tên khác', 16),
       ('Năm sinh', 11), ('Năm mất', 11), ('Ngày giỗ (âm lịch)', 11), ('Nơi sinh', 18), ('Nơi an táng', 18),
       ('Nghề nghiệp / Chức vụ', 18), ('Ghi chú', 40), ('Ảnh', 16), ('(tự động) trong họ', 20), ('(tự động) dâu rể', 20)]
CHINH, TUY = PatternFill('solid', fgColor='8B1E1E'), PatternFill('solid', fgColor='7A6A58')
VIEN = Border(*[Side(style='thin', color='D9CCB0')] * 4)
F = 'Arial'


def doc_cu(tep, cuoi):
    ws = load_workbook(tep)['GiaPha']
    # tiêu đề có thể đã bị xoá trắng nên lấy theo vị trí cột của file mẫu cũ
    ten = ['id', 'ten', 'khac', 'gioi', 'doi', 'chi', 'cha', 'me', 'vc', 'nuoi', 'thu', 'sinh', 'mat', 'gio',
           'nsinh', 'nmo', 'nghe', 'ghi', 'anh']
    ds = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not any(r):
            continue
        p = {k: str(v).strip() if v is not None else '' for k, v in zip(ten, r)}
        if cuoi and int(p['id']) > cuoi:
            continue
        ds.append(p)
    return ds


def main(cu, moi, cuoi=None):
    ds = doc_cu(cu, cuoi)
    theo = {p['id']: p for p in ds}
    # Dâu/rể: có ghi vợ/chồng, và không có cha mẹ hoặc tên ghi rõ là "Vợ cụ …"
    for p in ds:
        p['dau'] = bool(p['vc']) and (not (p['cha'] or p['me']) or p['ten'].lower().startswith('vợ cụ'))
        if p['dau'] and p['ten'].lower().startswith('vợ cụ') and p['gioi'] != 'Nữ':
            print('Sửa giới tính thành Nữ:', p['id'], p['ten']); p['gioi'] = 'Nữ'
        if p['dau'] and (p['cha'] or p['me']):
            print('Bỏ cha/mẹ ghi nhầm:', p['id'], p['ten']); p['cha'] = p['me'] = ''
    khoi = {}
    for p in ds:
        if not p['dau']:
            khoi.setdefault(('Tổ' if p['doi'] == '1' else p['chi'], int(p['doi'])), []).append(p)

    wb = Workbook()
    hd = wb.active; hd.title = 'Hướng dẫn'
    vung = {}      # (trang, đời) -> (dòng đầu, dòng cuối)
    nhan = {}
    for trang, chu in [('Tổ', 'T')] + CHI:
        ws = wb.create_sheet(trang)
        ws.sheet_properties.tabColor = MAU_TAB[trang]
        for i, (t, w) in enumerate(COT, 1):
            c = ws.cell(1, i, t)
            c.font = Font(name=F, bold=True, color='FFFFFF', size=10)
            c.fill = CHINH if i <= 10 else TUY
            c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
            ws.column_dimensions[c.column_letter].width = w
        ws.row_dimensions[1].height = 34
        ws.freeze_panes = 'D2'
        ws.column_dimensions['T'].hidden = ws.column_dimensions['U'].hidden = True
        dong = 2
        for doi in ([1] if trang == 'Tổ' else range(2, 11)):
            c = ws.cell(dong, 1, f'ĐỜI THỨ {doi}' + ('' if trang == 'Tổ' else f'  –  {trang.upper()}'))
            for i in range(1, len(COT) + 1):
                ws.cell(dong, i).fill = PatternFill('solid', fgColor=MAU_TAB[trang])
            c.font = Font(name=F, bold=True, color='FFFFFF', size=12)
            ws.row_dimensions[dong].height = 24
            dau = dong + 1
            hang = []
            for p in khoi.get((trang, doi), []):
                hang.append(p)
                hang += [theo[v] for v in p['vc'].split(';') if v in theo and theo[v]['dau']]
            n = len(hang) + DU[doi]
            for k in range(n):
                r = dau + k
                ma = f'{chu}{doi}{k + 1:02d}'
                p = hang[k] if k < len(hang) else None
                gt = [ma, str(doi)] + [None] * 17
                if p:
                    nhan[p['id']] = f"{ma} · {p['ten']}"
                    cha = p['cha'] or p['me']
                    gt[2:4] = [p['ten'], p['gioi'] or None]
                    if p['dau']:
                        gt[6] = nhan[p['vc'].split(';')[0]]
                    elif cha:
                        gt[4] = nhan[cha]; gt[5] = p['thu'] or None
                    gt[8] = p['nuoi'] or None
                    gt[10:19] = [p[x] or None for x in ('khac', 'sinh', 'mat', 'gio', 'nsinh', 'nmo', 'nghe', 'ghi', 'anh')]
                nen = PatternFill('solid', fgColor=NEN_DOI[doi % 5])
                for i, v in enumerate(gt, 1):
                    c = ws.cell(r, i, v)
                    c.number_format = '@'; c.border = VIEN
                    c.font = Font(name=F, size=10, bold=(i == 3), color='7A6A58' if i <= 2 else '2B2118')
                    c.alignment = Alignment(vertical='center', wrap_text=(i == 18), horizontal='center' if i in (1, 2, 4, 6, 9) else None)
                    if i <= 2:
                        c.fill = nen
                thieu = '' if trang == 'Tổ' else f'IF(AND(TRIM(E{r})="",TRIM(G{r})=""),"⚠ Chọn cha hoặc vợ/chồng",'
                kt = ws.cell(r, 10, f'=IF(TRIM(C{r})="","",IF(TRIM(A{r})="","⚠ Thiếu mã",IF(COUNTIF($A:$A,A{r})>1,"⚠ Trùng mã",{thieu}'
                                    f'IF(AND(TRIM(E{r})<>"",TRIM(G{r})<>""),"⚠ Chỉ chọn 1: cha hoặc vợ/chồng",'
                                    f'IF(TRIM(D{r})="","⚠ Chọn giới tính","✓ Đủ"))' + ')' * (4 if thieu else 3))
                kt.number_format = 'General'; kt.border = VIEN; kt.font = Font(name=F, size=9, color='2E7D32')
                for cot, dk in ((20, f'OR(TRIM(C{r})="",TRIM(G{r})<>"")'), (21, f'OR(TRIM(C{r})="",TRIM(G{r})="")')):
                    x = ws.cell(r, cot, f'=IF({dk},"",A{r}&" · "&TRIM(C{r}))'); x.number_format = 'General'
                    x.font = Font(name=F, size=9, color='999999')
            het = dau + n - 1
            vung[trang, doi] = (dau, het)

            def chon(cot, nguon, tieu, loi):
                dv = DataValidation(type='list', formula1=nguon, allow_blank=True, showErrorMessage=False)
                dv.promptTitle, dv.prompt, dv.showInputMessage = tieu, loi, True
                ws.add_data_validation(dv); dv.add(f'{cot}{dau}:{cot}{het}')
            chon('D', '"Nam,Nữ"', 'Giới tính', 'Chọn Nam hoặc Nữ.')
            chon('I', '"Có,Con thừa tự"', 'Con nuôi', 'Con đẻ thì để trống.')
            if doi > 1:
                t2, (a, b) = (('Tổ', vung['Tổ', 1]) if doi == 2 else (trang, vung[trang, doi - 1]))
                chon('E', f"'{t2}'!$T${a}:$T${b}", 'Con của', f'Chọn cha (đời {doi - 1}). Dâu, rể thì để trống ô này.')
                chon('H', f"'{t2}'!$U${a}:$U${b}", 'Con của bà', 'Chỉ cần chọn khi người cha có từ 2 vợ trở lên.')
            chon('G', f'$T${dau}:$T${het}', 'Vợ/chồng của', 'Chỉ dùng cho dâu, rể: chọn chồng (hoặc vợ) là người trong họ.')
            dong = het + 1
        cuoi_dong = dong - 1
        # Tô màu tự động
        v = f'A2:S{cuoi_dong}'
        ws.conditional_formatting.add(f'J2:J{cuoi_dong}', FormulaRule(formula=['LEFT($J2,1)="⚠"'], fill=PatternFill('solid', bgColor='FFD9D0'), font=Font(color='B3261E', bold=True)))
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
            hd.cell(r, 7, f"=COUNTA('Tổ'!C{a}:C{b})").hyperlink = Hyperlink(ref=f'G{r}', location=f"'Tổ'!C{a}")
        else:
            for j, (t, _) in enumerate(CHI):
                a, b = vung[t, doi]
                hd.cell(r, 3 + j, f"=COUNTA('{t}'!C{a}:C{b})").hyperlink = Hyperlink(ref=f'{"CDEF"[j]}{r}', location=f"'{t}'!C{a}")
            hd.cell(r, 7, f'=SUM(C{r}:F{r})')
    hd['B16'] = 'Cộng'
    for c in 'CDEFG': hd[f'{c}16'] = f'=SUM({c}6:{c}15)'
    hd['B17'] = 'Dòng cần sửa (⚠)'
    for j, (t, _) in enumerate(CHI): hd.cell(17, 3 + j, f"=COUNTIF('{t}'!J:J,\"⚠*\")")
    hd['G17'] = "=SUM(C17:F17)+COUNTIF('Tổ'!J:J,\"⚠*\")"
    for r in range(6, 18):
        for i in range(2, 8):
            c = hd.cell(r, i); c.border = VIEN
            c.font = Font(name=F, size=10, bold=r > 15 or i in (2, 7), color='1155CC' if c.hyperlink else '2B2118', underline='single' if c.hyperlink else None)
            if i > 2: c.alignment = Alignment(horizontal='center')
    muc = [
        ('THÊM MỘT NGƯỜI CON', 'Mở trang của chi, tới khối đúng đời, gõ tên vào dòng trống (mã đã in sẵn). Chọn Giới tính, chọn cha ở cột "Con của", ghi Con thứ.'),
        ('THÊM VỢ HOẶC CHỒNG', 'Gõ tên vào một dòng trống cùng khối đời với chồng/vợ, rồi chọn người đó ở cột "Vợ/chồng của". Để trống cột "Con của". Dòng sẽ đổi nền hồng.'),
        ('KHÔNG CẦN ĐÚNG THỨ TỰ', 'Trong khối, dòng nào trước dòng nào sau đều được: trang web tự xếp theo cha và Con thứ.'),
        ('MẸ', 'Không phải ghi. Cha có một vợ thì trang web tự hiểu. Cha có từ 2 vợ trở lên mới chọn ở cột "Con của bà".'),
        ('CON NUÔI', 'Chọn "Có" hoặc "Con thừa tự" ở cột Con nuôi; con đẻ để trống. Cột "Con của" ghi cha nuôi.'),
        ('SỬA', 'Sửa thẳng vào ô. Không đổi cột Mã của người đã nhập, vì con cháu và ảnh gắn theo mã. Đổi tên một người thì các ô đã chọn người đó vẫn đúng, vì trang web đọc theo mã.'),
        ('XOÁ', 'Xoá nội dung các ô từ Họ tên trở đi, giữ nguyên Mã. Không xoá cả dòng tiêu đề màu của đời.'),
        ('HẾT DÒNG TRỐNG', 'Chèn thêm dòng ở giữa khối, sao chép một dòng trống xuống, rồi ghi mã tiếp theo chưa dùng (ví dụ sau G445 là G446).'),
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
    print('Đã ghi', moi, '-', len(nhan), '/', len(ds), 'người;', {t: wb[t].max_row for t in wb.sheetnames})


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    main(sys.argv[1], sys.argv[2], int(sys.argv[3]) if len(sys.argv) > 3 else None)
