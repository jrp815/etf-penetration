# -*- coding: utf-8 -*-
"""
ETF持仓穿透分析 - Streamlit 网页版
使用方法: streamlit run etf_penetration_app.py
"""

import streamlit as st
import sys, io, time
sys.stdout.reconfigure(encoding='utf-8')

# 导入核心模块
from etf_penetration_web import analyze_etf_penetration

# ── 页面配置 ─────────────────────────────────────────────────────────────
st.set_page_config(
    page_title='ETF持仓穿透分析',
    page_icon='📊',
    layout='wide',
    initial_sidebar_state='collapsed'
)

# ── 标题 ─────────────────────────────────────────────────────────────────
st.title('📊 ETF持仓穿透分析系统')
st.markdown('上传您的ETF持仓Excel文件，自动分析穿透持仓')
st.divider()

# ── 文件上传 ─────────────────────────────────────────────────────────────
with st.container():
    col1, col2 = st.columns([2, 1])
    
    with col1:
        uploaded_file = st.file_uploader(
            '📁 上传持仓Excel文件',
            type=['xlsx', 'xls'],
            help='Excel格式：Sheet1从第5行起，A-K列，第14列为市值'
        )
    
    with col2:
        st.markdown('<br>', unsafe_allow_html=True)
        analyze_btn = st.button(
            '🚀 开始分析',
            type='primary',
            use_container_width=True,
            disabled=(uploaded_file is None)
        )

# ── 分析逻辑 ─────────────────────────────────────────────────────────────
if analyze_btn and uploaded_file is not None:
    # 进度条和状态
    progress_bar = st.progress(0)
    status_text = st.empty()
    
    # 进度回调函数
    def update_progress(pct, msg):
        progress_bar.progress(pct / 100.0)
        status_text.text(msg)
    
    try:
        # 执行分析
        output_buffer, stats = analyze_etf_penetration(
            uploaded_file,
            progress_callback=update_progress
        )
        
        # 成功提示
        st.success('✅ 分析完成！')
        progress_bar.empty()
        status_text.empty()
        
        # ── 显示统计信息 ─────────────────────────────────────────────────
        st.divider()
        st.subheader('📈 分析结果')
        
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric('ETF总数', f"{stats['total_etfs']} 只")
        with col2:
            st.metric('总市值', f"{stats['total_mkt_val']:,.0f} 元")
        with col3:
            st.metric('穿透股票数', f"{stats['penetrated_stocks']} 只")
        with col4:
            penetration_rate = stats['penetrated_amount'] / stats['total_mkt_val'] * 100
            st.metric('穿透率', f"{penetration_rate:.1f}%")
        
        # ── TOP 20 表格 ──────────────────────────────────────────────────
        st.divider()
        st.subheader('🏆 间接持股 TOP 20')
        
        top20_data = []
        for i, (stock_name, data) in enumerate(stats['top20'], 1):
            amount = data['amount']
            pct = amount / stats['total_mkt_val'] * 100
            top20_data.append({
                '排名': i,
                '股票名称': stock_name,
                '间接持股金额(元)': f'{amount:,.2f}',
                '穿透占比': f'{pct:.2f}%',
                '来源ETF数': data['etf_count']
            })
        
        st.dataframe(
            top20_data,
            use_container_width=True,
            hide_index=True
        )
        
        # ── 无法穿透的ETF ───────────────────────────────────────────────
        if stats['skipped']:
            with st.expander(f"⚠️ 无法穿透的ETF ({len(stats['skipped'])}只)", expanded=False):
                for code, name, reason in stats['skipped']:
                    st.text(f'  {code} {name} → {reason}')
        
        # ── 下载按钮 ─────────────────────────────────────────────────────
        st.divider()
        st.subheader('📥 下载完整报告')
        
        st.download_button(
            label='💾 下载完整Excel报告',
            data=output_buffer,
            file_name='ETF穿透分析_结果.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            type='primary',
            use_container_width=True
        )
        
        st.info('💡 Excel报告包含完整的穿透分析结果，可用于进一步分析。')
        
    except Exception as e:
        st.error(f'❌ 分析失败: {str(e)}')
        st.exception(e)
        
        # 重置文件指针
        uploaded_file.seek(0)

# ── 使用说明 ─────────────────────────────────────────────────────────────
if uploaded_file is None:
    st.divider()
    with st.expander('📖 使用说明', expanded=True):
        st.markdown("""
        ### 文件格式要求
        
        上传的Excel文件需要满足以下格式：
        - **工作表名称**: `Sheet1`
        - **数据起始行**: 第5行
        - **必要列** (按顺序):
          1. A列: 序号
          2. B列: 证券代码 (6位数字)
          3. C列: 证券名称
          4. D列: 持仓数量
          5. F列: 成本价
          6. G列: 最新价
          7. N列: 最新市值 (第14列)
        
        ### 分析流程
        
        1. **上传文件**: 点击上方"上传持仓Excel文件"按钮
        2. **开始分析**: 点击"开始分析"按钮
        3. **等待完成**: 系统会自动抓取ETF持仓数据（约5-10分钟）
        4. **查看结果**: 查看TOP 20间接持股
        5. **下载报告**: 下载完整的Excel分析报告
        
        ### 注意事项
        
        - 分析过程需要访问东方财富网获取数据，请确保网络连接正常
        - 根据ETF数量不同，分析时间会有所不同（通常5-10分钟）
        - 部分ETF（如货币ETF、商品ETF）无法穿透，会跳过
        - 建议单次分析不超过50只ETF
        """)

# ── 页脚 ─────────────────────────────────────────────────────────────────
st.divider()
st.markdown(
    '<div style="text-align: center; color: gray; font-size: 12px;">'
    'ETF持仓穿透分析系统 v1.0 | Powered by Streamlit'
    '</div>',
    unsafe_allow_html=True
)
