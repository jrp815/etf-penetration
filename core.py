# -*- coding: utf-8 -*-
"""
ETF持仓穿透分析 - 网页版核心模块
供 Streamlit 网页应用调用
"""

import sys, re, time, requests, io
from collections import defaultdict
sys.stdout.reconfigure(encoding='utf-8')

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── 不可穿透类型 ───────────────────────────────────────────────────────────
NO_PENETRATE = {
    '511360': ('货币/债券基金', '短融ETF持有短期债券，无股票持仓'),
    '159985': ('商品ETF',       '豆粕ETF跟踪豆粕期货，无股票持仓'),
    '159934': ('商品ETF',       '黄金ETF持有黄金现货，无股票持仓'),
    '159687': ('海外QDII',      '亚太精选为QDII，持仓披露不同'),
    '159980': ('无数据',        '有色ETF暂无持仓披露数据'),
}

# ── 共享 Session ─────────────────────────────────────────────────────────────
_session = requests.Session()
_session.headers.update({
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
    'Referer': 'https://fundf10.eastmoney.com/',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
    'Accept-Language': 'zh-CN,zh;q=0.9',
})

def _parse_hk_row(row):
    """从港股ETF的单行HTML提取 (股票名称, 占净值比例)"""
    hk_m = re.search(
        r"<a href='//quote\.eastmoney\.com/unify/r/\d+\.\d+'>([^<]{2,20})</a>",
        row
    )
    if not hk_m:
        return None
    name = hk_m.group(1).strip()
    if name.endswith('ETF') or '指数' in name:
        return None
    tds = re.findall(r'<td[^>]*>([^<]*)</td>', row)
    if len(tds) >= 2:
        ratio_str = tds[1].strip()
        if ratio_str.endswith('%'):
            try:
                return (name, float(ratio_str.rstrip('%')))
            except:
                pass
    return None

def fetch_holdings(code, progress_callback=None):
    """从东方财富抓取ETF持仓，返回 [(股票名称, 占净值%)] 或 None"""
    url = (f'https://fundf10.eastmoney.com/FundArchivesDatas.aspx'
           f'?type=jjcc&code={code}&topline=50&year=&month=&rt=0.{abs(hash(code)) % 900 + 100}')
    
    try:
        r = _session.get(url, timeout=12)
        r.encoding = 'utf-8'
        text = r.text
        time.sleep(0.6)

        # 提取 content 内容
        ci = text.find('content:')
        ei = text.find('</div>",arryear')
        if ci >= 0 and ei > ci:
            text = text[ci + 1:ei]
            text = text.replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>')

        # 只保留最新季度
        first_table_end = text.find('</table>')
        if first_table_end > 0:
            text = text[:first_table_end]

        rows = re.findall(r'<tr>(.*?)</tr>', text, re.DOTALL)
        if not rows:
            return None

        results = []
        for row in rows:
            # A股ETF
            ratios_a = re.findall(r"<td class='tor'>([\d\.]+)%</td>", row)
            if ratios_a:
                toc_links = re.findall(r"class='to[lc]'[^>]*><a[^>]*>([^<]+)</a>", row)
                for link in toc_links:
                    name = link.strip()
                    if len(name) == 6 and name.isdigit():
                        continue
                    if len(name) == 4 and name.isdigit():
                        continue
                    if name and not name.endswith('ETF'):
                        try:
                            ratio = float(ratios_a[0])
                            results.append((name, ratio))
                            break
                        except:
                            pass
            else:
                # 港股ETF
                hk_result = _parse_hk_row(row)
                if hk_result:
                    results.append(hk_result)

        return results if results else None

    except Exception as e:
        if progress_callback:
            progress_callback(f'⚠️ {code} 抓取失败: {str(e)}')
        return None

def analyze_etf_penetration(input_file_obj, progress_callback=None):
    """
    核心分析函数
    input_file_obj: 上传的Excel文件对象（BytesIO或文件路径）
    progress_callback: 进度回调函数，接收 (当前进度%, 状态消息)
    返回: (output_excel_bytes, stats_dict)
    """
    
    # 1. 读取持仓
    if isinstance(input_file_obj, str):
        wb_in = openpyxl.load_workbook(input_file_obj)
    else:
        wb_in = openpyxl.load_workbook(io.BytesIO(input_file_obj.read()))
    
    ws_in = wb_in['Sheet1']
    
    portfolio = []
    for row in ws_in.iter_rows(min_row=5, values_only=True):
        if row[0] is None:
            continue
        seq     = int(row[0])
        code    = str(row[1]).zfill(6)
        name    = str(row[2])
        qty     = float(row[3])
        cost    = float(row[5])
        price   = float(row[6])
        mkt_val = float(row[13])
        portfolio.append((seq, code, name, qty, cost, price, mkt_val))
    
    total_mkt_val = sum(p[6] for p in portfolio)
    
    if progress_callback:
        progress_callback(5, f'✓ 读取完成：{len(portfolio)} 只ETF，总市值 {total_mkt_val:,.2f} 元')
    
    # 2. 抓取持仓
    penetration = defaultdict(lambda: {'amount': 0.0, 'etf_count': 0})
    skipped = []
    total_etfs = len(portfolio)
    
    for idx, (seq, code, name, qty, cost, price, mkt_val) in enumerate(portfolio, 1):
        progress_pct = 5 + int(85 * idx / total_etfs)
        
        if code in NO_PENETRATE:
            skipped.append((code, name, NO_PENETRATE[code][0]))
            if progress_callback:
                progress_callback(progress_pct, f'  [{idx:02d}] {name}({code}) → 跳过（{NO_PENETRATE[code][0]}）')
            continue
        
        if progress_callback:
            progress_callback(progress_pct, f'  [{idx:02d}] {name}({code}) 抓取中...')
        
        holdings = fetch_holdings(code, progress_callback)
        
        if holdings is None:
            skipped.append((code, name, '无数据'))
            continue
        
        if progress_callback:
            progress_callback(progress_pct, f'  [{idx:02d}] {name}({code}) 抓取中... 获取 {len(holdings)} 只持仓')
        
        for stock_name, ratio in holdings:
            amount = mkt_val * ratio / 100.0
            penetration[stock_name]['amount'] += amount
            penetration[stock_name]['etf_count'] += 1
    
    if progress_callback:
        progress_callback(95, f'✓ 穿透完成：{len(penetration)} 只股票，穿透市值 {sum(v["amount"] for v in penetration.values()):,.2f} 元')
    
    # 3. 生成输出Excel
    output_buffer = io.BytesIO()
    generate_output_excel(portfolio, total_mkt_val, penetration, skipped, output_buffer)
    output_buffer.seek(0)
    
    if progress_callback:
        progress_callback(100, '✓ 文件已生成，准备下载...')
    
    stats = {
        'total_etfs': total_etfs,
        'total_mkt_val': total_mkt_val,
        'penetrated_stocks': len(penetration),
        'penetrated_amount': sum(v['amount'] for v in penetration.values()),
        'skipped': skipped,
        'top20': sorted(penetration.items(), key=lambda x: x[1]['amount'], reverse=True)[:20]
    }
    
    return output_buffer, stats

def generate_output_excel(portfolio, total_mkt_val, penetration, skipped, output_buffer):
    """生成输出Excel文件"""
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = '穿透分析'
    
    # 样式
    def fill(hex_c): return PatternFill('solid', fgColor=hex_c)
    def font(bold=False, color='000000', size=10):
        return Font(bold=bold, color=color, size=size, name='微软雅黑')
    def align(h='center', v='center', wrap=False):
        return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    def border():
        s = Side(style='thin', color='CCCCCC')
        return Border(left=s, right=s, top=s, bottom=s)
    
    # 写入数据
    headers = ['排名', '股票名称', '间接持股金额(元)', '穿透占比', '来源ETF数']
    ws_out.append(headers)
    
    sorted_stocks = sorted(penetration.items(), key=lambda x: x[1]['amount'], reverse=True)
    
    for rank, (stock_name, data) in enumerate(sorted_stocks, 1):
        amount = data['amount']
        pct = amount / total_mkt_val * 100
        ws_out.append([rank, stock_name, amount, f'{pct:.2f}%', data['etf_count']])
    
    # 保存
    wb_out.save(output_buffer)

# ── 测试代码 ────────────────────────────────────────────────────────────────
if __name__ == '__main__':
    # 测试用
    import sys
    if len(sys.argv) > 1:
        input_path = sys.argv[1]
        print(f'测试分析: {input_path}')
        
        def print_progress(pct, msg):
            print(f'[{pct:3d}%] {msg}')
        
        output_buf, stats = analyze_etf_penetration(input_path, print_progress)
        
        output_path = input_path.replace('.xlsx', '_穿透分析.xlsx')
        with open(output_path, 'wb') as f:
            f.write(output_buf.read())
        
        print(f'\n✓ 输出文件: {output_path}')
        print(f'TOP 5:')
        for i, (stock, data) in enumerate(stats['top20'][:5], 1):
            print(f'  {i}. {stock}: {data["amount"]:,.2f} 元')
    else:
        print('用法: python etf_penetration_web.py <input_excel_path>')
