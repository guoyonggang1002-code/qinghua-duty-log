#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""庆华小学校务日志：提交码 -> 校务日志汇总表(.xlsx)

用法:
  python duty_merge.py codes.txt                       # 一个码文件(每行一个提交码)
  python duty_merge.py codes.txt more.txt -o out.xlsx  # 多个文件
  python duty_merge.py --code "QHZ1:xxxx"              # 命令行直接给码(可重复)
  python duty_merge.py --dir codes/ -o 值周册汇总.xlsx  # 扫描目录下全部 .txt

提交码: QHZ1:(单人填写) / QHM1:(汇总) 开头的 base64 行, 也接受裸 base64。
输出: 与原《2026秋值周册.xls》同版式 —— 每天 2 张表(123/456), 多天时附"周汇总"。
控制台打印 JSON 摘要(缺项/超分/冲突/考勤自动算), 便于核对。
"""
import argparse, base64, json, sys
from pathlib import Path

GRADES = [(1, '一年级', 8), (2, '二年级', 9), (3, '三年级', 10),
          (4, '四年级', 10), (5, '五年级', 9), (6, '六年级', 8)]
ATT = [('yd', '应到人数'), ('sr', '实到人数'), ('qj', '病事假旷课/人')]
ITEMS = [('kd', '考勤得分', 5), ('xx', '学习得分', 10), ('jl', '纪律得分', 10),
         ('ws', '卫生得分', 10), ('dty', '大体育课得分', 15), ('dkj', '大课间得分', 10),
         ('ybj', '眼保健操得分', 10), ('ld', '路队得分', 10),
         ('zld', '值周领导得分', 10), ('sd', '少队', 10)]
REMARK = '备注：每日每班缺勤1人扣0.1分，住院、重大疾病不予扣分。'
TITLE = '    庆 城 县 庆 华 小 学 校 务 日 志'


def decode_token(tok):
    t = tok.strip()
    if t.startswith(('QHZ1:', 'QHM1:')):
        t = t[5:]
    t = ''.join(ch for ch in t if ch.isalnum() or ch in '+/=')
    if len(t) < 20:
        return []
    try:
        j = json.loads(base64.b64decode(t).decode('utf-8'))
    except Exception:
        return []
    return j if isinstance(j, list) else [j]


def decode_line(line):
    out = []
    for tok in line.split():
        out += decode_token(tok)
    return out


def collect(args):
    objs = []
    for c in (args.code or []):
        objs += decode_line(c)
    files = [Path(f) for f in (args.file or [])]
    if args.dir:
        files += sorted(Path(args.dir).glob('*.txt'))
    for f in files:
        for line in f.read_text(encoding='utf-8', errors='replace').splitlines():
            objs += decode_line(line)
    return [o for o in objs if isinstance(o, dict) and o.get('d')]


def merge(objs):
    days = {}
    for o in objs:
        d = str(o['d'])
        m = days.setdefault(d, {'d': d, 'info': {}, 'srcs': [], 'conf': 0, 'c': {}})
        for k in ('wk', 'wd', 'w', 'ev', 'sm'):
            v = o.get(k)
            if v not in (None, ''):
                m['info'][k] = v
        w = o.get('who')
        if w and w not in m['srcs']:
            m['srcs'].append(w)
        for cls, cell in (o.get('c') or {}).items():
            tgt = m['c'].setdefault(str(cls), {})
            for k, v in cell.items():
                if v in (None, ''):
                    continue
                if k in tgt and tgt[k] != v:
                    m['conf'] += 1
                tgt[k] = v
    return days


def finalize(day):
    """考勤缺项自动算 + 统计。返回 stats。"""
    st = {'missing': 0, 'complete': 0, 'over': [], 'kd_auto': 0}
    total = sum(n for _, _, n in GRADES) * (len(ATT) + len(ITEMS))
    filled = 0
    for g, name, n in GRADES:
        for i in range(1, n + 1):
            cell = day['c'].setdefault('%d-%d' % (g, i), {})
            if 'kd' not in cell and isinstance(cell.get('yd'), (int, float)) \
               and isinstance(cell.get('sr'), (int, float)):
                cell['kd'] = round(max(0, 5 - 0.1 * max(0, cell['yd'] - cell['sr'])), 1)
                st['kd_auto'] += 1
            nitem = 0
            for k, label, mx in ITEMS:
                v = cell.get(k)
                if isinstance(v, (int, float)):
                    nitem += 1
                    if v > mx:
                        st['over'].append('%s%d班 %s=%s(满分%d)' % (name, i, label, v, mx))
            if nitem == len(ITEMS):
                st['complete'] += 1
            filled += sum(1 for k, _ in ATT if k in cell) + nitem
    st['missing'] = total - filled
    return st


def cell_total(cell):
    s, ok = 0, True
    for k, _, _ in ITEMS:
        v = cell.get(k)
        if isinstance(v, (int, float)):
            s += v
        else:
            ok = False
    return round(s, 1) if ok else None


def write_day_sheet(ws, day, grades, with_notes):
    from openpyxl.styles import Font, Alignment, Border, Side
    from openpyxl.worksheet.properties import PageSetupProperties
    thin = Side(style='thin')
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr = Alignment(horizontal='center', vertical='center', wrap_text=True)
    f12 = Font(name='宋体', size=12)
    nc = 2 + sum(n for _, _, n in grades)
    info = day['info']
    ds = str(day['d'])
    y, mo, dd = ds.split('-')[0], int(ds.split('-')[1]), int(ds.split('-')[2])

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nc)
    t = ws.cell(1, 1, TITLE)
    t.font = Font(name='宋体', size=16, bold=True)
    t.alignment = ctr
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=nc)
    s = ws.cell(2, 1, '第 %s 周        %s        天气：%s        %s年%s月%s日'
                % (info.get('wk', '＿'), info.get('wd', '') or '＿', info.get('w', '') or '＿',
                   y, mo, dd))
    s.font = f12
    s.alignment = ctr
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 6

    ws.cell(4, 1, '年级'); ws.cell(4, 2, '分值')
    ws.cell(5, 1, '班级'); ws.cell(5, 2, '')
    col = 3
    for g, name, n in grades:
        ws.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col + n - 1)
        ws.cell(4, col, name)
        for i in range(1, n + 1):
            ws.cell(5, col + i - 1, i)
        col += n

    r = 6
    for k, label in ATT:
        ws.cell(r, 1, label); ws.cell(r, 2, '')
        cc = 3
        for g, name, n in grades:
            for i in range(1, n + 1):
                v = day['c'].get('%d-%d' % (g, i), {}).get(k)
                ws.cell(r, cc, v if v is not None else '')
                cc += 1
        r += 1
    for k, label, mx in ITEMS:
        ws.cell(r, 1, label); ws.cell(r, 2, mx)
        cc = 3
        for g, name, n in grades:
            for i in range(1, n + 1):
                v = day['c'].get('%d-%d' % (g, i), {}).get(k)
                ws.cell(r, cc, v if v is not None else '')
                cc += 1
        r += 1
    ws.cell(r, 1, '总   分'); ws.cell(r, 2, 100)
    cc = 3
    for g, name, n in grades:
        for i in range(1, n + 1):
            tot = cell_total(day['c'].get('%d-%d' % (g, i), {}))
            ws.cell(r, cc, tot if tot is not None else '')
            cc += 1
    tot_row = r
    r += 1

    if with_notes:
        mid = (1 + nc) // 2
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=mid)
        ws.merge_cells(start_row=r, start_column=mid + 1, end_row=r, end_column=nc)
        ws.cell(r, 1, '大事记载'); ws.cell(r, mid + 1, '当天小结')
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=mid)
        ws.merge_cells(start_row=r, start_column=mid + 1, end_row=r, end_column=nc)
        c1 = ws.cell(r, 1, info.get('ev', ''))
        c2 = ws.cell(r, mid + 1, info.get('sm', ''))
        for c in (c1, c2):
            c.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        ws.row_dimensions[r].height = 30
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=nc)
        ws.cell(r, 1, REMARK).font = Font(name='宋体', size=10)
        r += 1
        if day['srcs']:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=nc)
            ws.cell(r, 1, '填写人：' + '、'.join(day['srcs'])).font = Font(name='宋体', size=9, color='888888')
            r += 1

    # 网格边框 + 居中
    for rr in range(4, tot_row + 1):
        for ccol in range(1, nc + 1):
            c = ws.cell(rr, ccol)
            c.border = bd
            c.alignment = ctr
            if c.font is None or c.font.name is None:
                c.font = f12
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 6
    for ccol in range(3, nc + 1):
        ws.column_dimensions[ws.cell(5, ccol).column_letter].width = 5.5
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def write_summary(wb, days):
    from openpyxl.styles import Font, Alignment, Border, Side
    ws = wb.create_sheet('周汇总')
    thin = Side(style='thin')
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr = Alignment(horizontal='center', vertical='center')
    r = 1
    for g, name, n in GRADES:
        t = ws.cell(r, 1, '%s（周总分统计）' % name)
        t.font = Font(name='宋体', size=13, bold=True)
        r += 1
        ws.cell(r, 1, '日期')
        for i in range(1, n + 1):
            ws.cell(r, 1 + i, '%d班' % i)
        r += 1
        avgs = {i: [] for i in range(1, n + 1)}
        for d in sorted(days):
            ws.cell(r, 1, '%d/%d%s' % (int(d.split('-')[1]), int(d.split('-')[2]),
                                        days[d]['info'].get('wd', '').replace('星期', '周')))
            for i in range(1, n + 1):
                tot = cell_total(days[d]['c'].get('%d-%d' % (g, i), {}))
                ws.cell(r, 1 + i, tot if tot is not None else '')
                if tot is not None:
                    avgs[i].append(tot)
            r += 1
        ws.cell(r, 1, '周平均').font = Font(bold=True)
        for i in range(1, n + 1):
            a = round(sum(avgs[i]) / len(avgs[i]), 2) if avgs[i] else ''
            ws.cell(r, 1 + i, a)
            ws.cell(r, 1 + i).font = Font(bold=True)
        avg_row = r
        r += 1
        ws.cell(r, 1, '名次').font = Font(bold=True)
        vals = [(ws.cell(avg_row, 1 + i).value, i) for i in range(1, n + 1)]
        present = sorted([v for v in vals if isinstance(v[0], (int, float))], reverse=True)
        rank = {}
        prev, pr = None, 0
        for pos, (v, i) in enumerate(present, 1):
            if v != prev:
                pr = pos
                prev = v
            rank[i] = pr
        for i in range(1, n + 1):
            ws.cell(r, 1 + i, rank.get(i, ''))
        r += 3
        for rr in range(1, r):
            for cc in range(1, n + 2):
                ws.cell(rr, cc).border = bd
                ws.cell(rr, cc).alignment = ctr
    ws.column_dimensions['A'].width = 12
    for cc in range(2, sum(n for _, _, n in GRADES) + 2):
        ws.column_dimensions[ws.cell(1, cc).column_letter].width = 6
    ws.page_setup.orientation = 'landscape'


def main():
    ap = argparse.ArgumentParser(description='提交码 -> 校务日志汇总表')
    ap.add_argument('file', nargs='*', help='码文件(txt, 每行一个提交码)')
    ap.add_argument('--code', action='append', help='直接给提交码(可多次)')
    ap.add_argument('--dir', help='扫描目录下全部 .txt')
    ap.add_argument('-o', '--out', help='输出 .xlsx 路径')
    a = ap.parse_args()

    objs = collect(a)
    if not objs:
        print(json.dumps({'error': '没有解析到有效提交码'}, ensure_ascii=False))
        sys.exit(1)
    days = merge(objs)
    for d in days:
        days[d]['stats'] = finalize(days[d])

    ds = sorted(days)
    if not a.out:
        if len(ds) == 1:
            wk = days[ds[0]]['info'].get('wk', '')
            a.out = ('校务日志_第%s周_%s.xlsx' % (wk, ds[0])) if wk else ('校务日志_%s.xlsx' % ds[0])
        else:
            a.out = '校务日志汇总_%s_至_%s.xlsx' % (ds[0], ds[-1])

    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    for d in ds:
        for grades, tag in ((GRADES[0:3], '(123)'), (GRADES[3:6], '(456)')):
            y, mo, dd = d.split('-')
            ws = wb.create_sheet('%d月%d日%s' % (int(mo), int(dd), tag))
            write_day_sheet(ws, days[d], grades, tag == '(456)')
    if len(ds) > 1:
        write_summary(wb, days)
    wb.save(a.out)

    report = {'output': a.out, 'days': []}
    for d in ds:
        day = days[d]
        report['days'].append({
            'date': d, 'week': day['info'].get('wk'), 'weather': day['info'].get('w'),
            'srcs': day['srcs'], 'conflicts': day['conf'],
            'missing': day['stats']['missing'], 'complete_classes': day['stats']['complete'],
            'kd_auto': day['stats']['kd_auto'],
            'over_max': day['stats']['over'],
        })
    print(json.dumps(report, ensure_ascii=False, indent=1))


if __name__ == '__main__':
    main()
