from flask import Flask, render_template, send_file, redirect, url_for
import io, base64, datetime, numpy as np
import matplotlib
matplotlib.rcParams["font.family"] = "IPAGothic"
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates

app = Flask(__name__)

def get_nikkei_data(period_days=90):
    try:
        import yfinance as yf
        end = datetime.datetime.today()
        start = end - datetime.timedelta(days=period_days + 30)
        df = yf.download('^N225', start=start, end=end, auto_adjust=True, progress=False)
        if df.empty:
            raise ValueError("No data")
        df.columns = [c[0] if isinstance(c, tuple) else c for c in df.columns]
        df = df[['Open','High','Low','Close','Volume']].copy()
        df.index = df.index.tz_localize(None)
        df = df.tail(period_days)
        df.index.name = '日付'
        df.columns = ['始値','高値','安値','終値','出来高']
        return df, False
    except Exception:
        return _demo_data(period_days), True

def _demo_data(days):
    import pandas as pd
    np.random.seed(42)
    end = datetime.date.today()
    dates, d = [], end - datetime.timedelta(days=days*2)
    while len(dates) < days and d <= end:
        if d.weekday() < 5:
            dates.append(d)
        d += datetime.timedelta(days=1)
    dates = dates[-days:]
    closes = [66000.0]
    for _ in range(len(dates)-1):
        closes.append(closes[-1] * (1 + np.random.normal(0, 0.01)))
    rows = []
    for c in closes:
        o = c * (1 + np.random.normal(0, 0.003))
        h = max(o,c) * (1 + abs(np.random.normal(0, 0.004)))
        l = min(o,c) * (1 - abs(np.random.normal(0, 0.004)))
        v = max(0, int(np.random.normal(1_200_000, 200_000)))
        rows.append([round(o,2), round(h,2), round(l,2), round(c,2), v])
    df = pd.DataFrame(rows, index=dates, columns=['始値','高値','安値','終値','出来高'])
    df.index.name = '日付'
    return df

def make_chart(df):
    """matplotlibでグラフ生成 → base64文字列で返す"""
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(11, 6),
                                    gridspec_kw={'height_ratios': [3, 1]},
                                    facecolor='#F0F4F8')
    fig.subplots_adjust(hspace=0.08)

    dates = [d if hasattr(d, 'year') else datetime.date.fromisoformat(str(d)) for d in df.index]

    # 終値ライン
    ax1.plot(dates, df['終値'], color='#1F6FBF', linewidth=2, zorder=3)
    ax1.fill_between(dates, df['終値'], alpha=0.1, color='#1F6FBF')
    ax1.set_facecolor('#FFFFFF')
    ax1.set_ylabel('株価（円）', fontsize=10)
    ax1.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, _: f'¥{x:,.0f}'))
    ax1.grid(axis='y', color='#E0E8F0', linewidth=0.8)
    ax1.spines[['top','right']].set_visible(False)
    ax1.tick_params(labelbottom=False)

    # 出来高バー
    ax2.bar(dates, df['出来高'], color='#1F6FBF', alpha=0.5, width=0.8)
    ax2.set_facecolor('#FFFFFF')
    ax2.set_ylabel('出来高', fontsize=9)
    ax2.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, _: f'{x/1e6:.1f}M'))
    ax2.grid(axis='y', color='#E0E8F0', linewidth=0.8)
    ax2.spines[['top','right']].set_visible(False)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter('%m/%d'))
    ax2.xaxis.set_major_locator(mdates.AutoDateLocator())
    plt.xticks(rotation=30, fontsize=9)

    fig.suptitle('日経平均株価 終値チャート', fontsize=13, fontweight='bold',
                 color='#1F3864', y=0.98)

    buf = io.BytesIO()
    plt.savefig(buf, format='png', dpi=130, bbox_inches='tight',
                facecolor='#F0F4F8')
    plt.close(fig)
    buf.seek(0)
    return base64.b64encode(buf.read()).decode()

def build_excel(df, is_demo):
    import openpyxl
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "日経平均データ"

    hfill  = PatternFill("solid", start_color="1F3864")
    afill  = PatternFill("solid", start_color="EBF3FB")
    hfont  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    tfont  = Font(name="Arial", bold=True, size=14, color="1F3864")
    dfont  = Font(name="Arial", size=10)
    bs     = Side(style="thin", color="B0C4DE")
    border = Border(left=bs, right=bs, top=bs, bottom=bs)
    ca     = Alignment(horizontal="center", vertical="center")
    ra     = Alignment(horizontal="right",  vertical="center")

    label = "【デモデータ】" if is_demo else ""
    ws.merge_cells("A1:G1")
    ws["A1"] = f"日経平均株価 {label}株価データ"
    ws["A1"].font = tfont; ws["A1"].alignment = ca
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:G2")
    ws["A2"] = f"生成日時: {datetime.datetime.now().strftime('%Y年%m月%d日 %H:%M')}"
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="666666")
    ws["A2"].alignment = Alignment(horizontal="right")

    ws.append([])
    ws.row_dimensions[3].height = 5

    headers = ["日付","始値","高値","安値","終値","出来高","前日比(%)"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(4, col, h)
        c.font=hfont; c.fill=hfill; c.alignment=ca; c.border=border
    ws.row_dimensions[4].height = 22

    ds = 5
    for i, row in enumerate(df.itertuples()):
        r = ds + i
        ws.cell(r,1, row.Index.strftime("%Y/%m/%d") if hasattr(row.Index,'strftime') else str(row.Index))
        for j, val in enumerate([row.始値, row.高値, row.安値, row.終値], 2):
            ws.cell(r, j, round(float(val), 2))
        ws.cell(r, 6, int(row.出来高))
        if i == 0:
            ws.cell(r, 7, "-")
        else:
            ws.cell(r, 7, f"=(E{r}-E{r-1})/E{r-1}")
            ws.cell(r, 7).number_format = "0.00%"
        fill = afill if i%2==0 else PatternFill("solid", start_color="FFFFFF")
        for col in range(1,8):
            c = ws.cell(r, col)
            c.font=dfont; c.fill=fill; c.border=border
            if col in (2,3,4,5): c.number_format='#,##0.00'; c.alignment=ra
            elif col==6: c.number_format='#,##0'; c.alignment=ra
            elif col==1: c.alignment=ca

    de = ds + len(df) - 1
    sr = de + 2
    labels_s = ["集計","平均始値","最高値","最安値","平均終値","合計出来高",""]
    formulas  = ["", f"=AVERAGE(B{ds}:B{de})", f"=MAX(C{ds}:C{de})",
                 f"=MIN(D{ds}:D{de})", f"=AVERAGE(E{ds}:E{de})",
                 f"=SUM(F{ds}:F{de})", ""]
    for col, (lab, frm) in enumerate(zip(labels_s, formulas), 1):
        c = ws.cell(sr, col, lab if col==1 else frm)
        c.fill = PatternFill("solid", start_color="D6E4F0")
        c.font = Font(name="Arial", bold=True, size=10)
        c.border = border
        if col in (2,3,4,5): c.number_format='#,##0.00'; c.alignment=ra
        elif col==6: c.number_format='#,##0'; c.alignment=ra

    for i,w in enumerate([12,12,12,12,12,14,12],1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A5"

    # チャートシート
    ws2 = wb.create_sheet("チャート")
    ws2["A1"] = "日経平均 終値チャート"
    ws2["A1"].font = Font(name="Arial", bold=True, size=14, color="1F3864")
    chart = LineChart()
    chart.title = "日経平均株価 終値推移"
    chart.style = 10; chart.height = 14; chart.width = 28
    chart.y_axis.title = "株価（円）"; chart.x_axis.title = "日付"
    chart.add_data(Reference(ws, min_col=5, min_row=ds, max_row=de))
    chart.add_data(Reference(ws, min_col=3, min_row=ds, max_row=de))
    chart.add_data(Reference(ws, min_col=4, min_row=ds, max_row=de))
    chart.set_categories(Reference(ws, min_col=1, min_row=ds, max_row=de))
    titles = ["終値","高値","安値"]
    colors = ["1F6FBF","C00000","00B050"]
    widths = [20000,10000,10000]
    for s, t, col, w in zip(chart.series, titles, colors, widths):
        s.title = SeriesLabel(v=t)
        s.graphicalProperties.line.solidFill = col
        s.graphicalProperties.line.width = w
    ws2.add_chart(chart, "A3")

    # サマリーシート
    ws3 = wb.create_sheet("サマリー")
    ws3.merge_cells("A1:C1")
    ws3["A1"] = "日経平均 サマリー統計"
    ws3["A1"].font = Font(name="Arial", bold=True, size=14, color="1F3864")
    i0, i1 = df.index[0], df.index[-1]
    fmt = lambda d: d.strftime('%Y/%m/%d') if hasattr(d,'strftime') else str(d)
    stats = [
        ("期間", f"{fmt(i0)} 〜 {fmt(i1)}"),
        ("営業日数", f"{len(df)} 日"),
        ("", ""),
        ("最高値（高値）", f"¥{df['高値'].max():,.2f}"),
        ("最安値（安値）", f"¥{df['安値'].min():,.2f}"),
        ("期間騰落率", f"{((df['終値'].iloc[-1]/df['終値'].iloc[0])-1)*100:.2f}%"),
        ("平均終値",    f"¥{df['終値'].mean():,.2f}"),
        ("終値標準偏差", f"¥{df['終値'].std():,.2f}"),
        ("平均出来高",   f"{int(df['出来高'].mean()):,} 株"),
    ]
    for j, (k, v) in enumerate(stats, 3):
        ws3.cell(j,1,k).font = Font(name="Arial", bold=bool(k), size=10)
        ws3.cell(j,2,v).font = Font(name="Arial", size=10)
    ws3.column_dimensions["A"].width = 20
    ws3.column_dimensions["B"].width = 28

    bio = io.BytesIO()
    wb.save(bio); bio.seek(0)
    return bio

@app.route("/")
def index():
    return redirect(url_for('show', period=90))

@app.route("/period/<int:period>")
def show(period):
    period = max(30, min(365, period))
    df, is_demo = get_nikkei_data(period)
    chart_b64 = make_chart(df)

    # テーブル用データ
    recent = df.tail(10)
    table = []
    closes = list(df['終値'])
    for i, row in enumerate(recent.itertuples()):
        idx = list(df.index).index(row.Index)
        prev_close = df['終値'].iloc[idx-1] if idx > 0 else None
        chg = ((float(row.終値) - float(prev_close)) / float(prev_close) * 100) if prev_close else None
        table.append({
            'date':  row.Index.strftime('%Y/%m/%d') if hasattr(row.Index,'strftime') else str(row.Index),
            'open':  f"{row.始値:,.2f}",
            'high':  f"{row.高値:,.2f}",
            'low':   f"{row.安値:,.2f}",
            'close': f"{row.終値:,.2f}",
            'vol':   f"{int(row.出来高):,}",
            'chg':   f"{chg:+.2f}" if chg is not None else "-",
            'chg_pos': chg > 0 if chg is not None else None,
        })

    stats = {
        'latest_date':  df.index[-1].strftime('%Y/%m/%d') if hasattr(df.index[-1],'strftime') else str(df.index[-1]),
        'latest_close': f"{df['終値'].iloc[-1]:,.2f}",
        'period_high':  f"{df['高値'].max():,.2f}",
        'period_low':   f"{df['安値'].min():,.2f}",
        'change_pct':   f"{((df['終値'].iloc[-1]/df['終値'].iloc[0])-1)*100:+.2f}",
        'change_pos':   df['終値'].iloc[-1] >= df['終値'].iloc[0],
    }

    return render_template('index.html',
        period=period, is_demo=is_demo,
        chart_b64=chart_b64, table=table, stats=stats)

@app.route("/download/<int:period>")
def download(period):
    period = max(30, min(365, period))
    df, is_demo = get_nikkei_data(period)
    bio = build_excel(df, is_demo)
    label = "demo_" if is_demo else ""
    fname = f"nikkei225_{label}{datetime.date.today().strftime('%Y%m%d')}_{period}days.xlsx"
    return send_file(bio,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True, download_name=fname)

if __name__ == "__main__":
    app.run(debug=True, port=5000)
