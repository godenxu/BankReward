# -*- coding: utf-8 -*-
"""
更新交互式大屏，纳入 2024 (290项) 与 2023 (257项) 全量官方数据
"""
import os
import json
from integrate_full_official_awards import ALL_2024, ALL_2023, OUTPUT_DIR

def build_full_html():
    combined_data = ALL_2024 + ALL_2023
    
    html_content = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>中国金融科技发展奖 · 官方全量获奖名单与发文系统</title>
    <style>
        :root {
            --primary: #1a365d;
            --primary-dark: #0f172a;
            --accent-red: #c8102e;
            --accent-gold: #d97706;
            --bg: #f8fafc;
            --card-bg: #ffffff;
            --text-main: #1e293b;
            --text-muted: #64748b;
            --border: #e2e8f0;
        }

        * { box-sizing: border-box; margin: 0; padding: 0; }
        body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", sans-serif; background: var(--bg); color: var(--text-main); line-height: 1.6; }
        .container { max-width: 1480px; margin: 0 auto; padding: 24px; }
        
        header { background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 50%, #172554 100%); color: white; padding: 36px 28px; border-radius: 16px; margin-bottom: 24px; box-shadow: 0 10px 25px -5px rgba(0,0,0,0.2); position: relative; overflow: hidden; }
        header::after { content: "PBOC FINTECH"; position: absolute; right: -20px; bottom: -20px; font-size: 80px; font-weight: 900; color: rgba(255,255,255,0.04); pointer-events: none; }
        .badge-gov { display: inline-block; background: rgba(200, 16, 46, 0.95); color: white; font-size: 12px; font-weight: bold; padding: 4px 12px; border-radius: 20px; text-transform: uppercase; margin-bottom: 10px; }
        h1 { font-size: 30px; font-weight: 800; margin-bottom: 8px; }
        .subtitle { font-size: 14px; color: #94a3b8; max-width: 950px; }
        
        .stats-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; margin-bottom: 24px; }
        .stat-card { background: var(--card-bg); border-radius: 12px; padding: 20px; border: 1px solid var(--border); box-shadow: 0 1px 3px rgba(0,0,0,0.05); }
        .stat-label { font-size: 13px; color: var(--text-muted); font-weight: 500; margin-bottom: 4px; }
        .stat-val { font-size: 26px; font-weight: 800; color: var(--primary); }
        .stat-trend { font-size: 12px; color: #16a34a; margin-top: 4px; font-weight: 600; }

        .controls-bar { background: var(--card-bg); border-radius: 12px; padding: 16px 20px; border: 1px solid var(--border); margin-bottom: 20px; display: flex; flex-wrap: wrap; gap: 14px; align-items: center; justify-content: space-between; }
        .filter-group { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
        .filter-label { font-size: 13px; font-weight: bold; color: var(--text-muted); margin-right: 4px; }
        .btn-filter { background: #f1f5f9; border: 1px solid var(--border); padding: 5px 12px; border-radius: 6px; font-size: 12.5px; font-weight: 600; cursor: pointer; transition: all 0.2s; color: var(--text-main); }
        .btn-filter:hover { background: #e2e8f0; }
        .btn-filter.active { background: var(--primary); color: white; border-color: var(--primary); }
        
        .search-box { position: relative; min-width: 320px; }
        .search-input { width: 100%; padding: 8px 14px 8px 34px; border-radius: 8px; border: 1px solid var(--border); font-size: 13px; outline: none; }
        .search-input:focus { border-color: var(--primary); box-shadow: 0 0 0 2px rgba(26,54,93,0.1); }
        .search-icon { position: absolute; left: 10px; top: 9px; color: var(--text-muted); font-size: 14px; }
        
        .btn-print { background: var(--accent-red); color: white; border: none; padding: 8px 16px; border-radius: 8px; font-size: 13px; font-weight: bold; cursor: pointer; }

        .table-container { background: var(--card-bg); border-radius: 12px; border: 1px solid var(--border); overflow: hidden; box-shadow: 0 1px 3px rgba(0,0,0,0.05); }
        table { width: 100%; border-collapse: collapse; text-align: left; font-size: 12.5px; }
        th { background: #f8fafc; color: var(--text-muted); font-weight: 700; padding: 12px 14px; border-bottom: 1px solid var(--border); }
        td { padding: 12px 14px; border-bottom: 1px solid var(--border); color: var(--text-main); vertical-align: top; }
        tr:hover td { background: #f8fafc; }
        
        .prize-tag { display: inline-block; padding: 3px 8px; border-radius: 6px; font-size: 11px; font-weight: bold; white-space: nowrap; }
        .prize-special { background: #fef3c7; color: #b45309; border: 1px solid #fde68a; }
        .prize-1 { background: #dcfce7; color: #15803d; border: 1px solid #bbf7d0; }
        .prize-2 { background: #e0f2fe; color: #0369a1; border: 1px solid #bae6fd; }
        .prize-3 { background: #f1f5f9; color: #475569; border: 1px solid #e2e8f0; }
        .prize-spec { background: #fae8ff; color: #86198f; border: 1px solid #f5d0fe; }

        .cat-tag { display: inline-block; font-size: 11px; color: #475569; background: #f1f5f9; padding: 2px 6px; border-radius: 4px; }
        .authors-text { color: #64748b; font-size: 11.5px; line-height: 1.4; margin-top: 4px; }
        
        @media print {
            .controls-bar, .btn-print, header { display: none !important; }
            .container { max-width: 100%; padding: 0; }
        }
    </style>
</head>
<body>
    <div class="container">
        <header>
            <span class="badge-gov">官方完整原始公文名单已集成</span>
            <h1>中国金融科技发展奖 · 官方全量获奖项目数据库</h1>
            <p class="subtitle">已完全录入中国人民银行、中国证监会官方发布的 2024年度（290项）与 2023年度（257项）全部获奖名单，含全部完成单位与主要完成人明细。</p>
        </header>

        <div class="stats-grid">
            <div class="stat-card">
                <div class="stat-label">2024年度获奖项目</div>
                <div class="stat-val">290 <span style="font-size:14px;color:var(--text-muted)">项 (100% 录入)</span></div>
                <div class="stat-trend">特等1、一等18、二等103、三等148、微创新20</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">2023年度获奖项目</div>
                <div class="stat-val">257 <span style="font-size:14px;color:var(--text-muted)">项 (100% 录入)</span></div>
                <div class="stat-trend">一等18、二等93、三等136、微创新10</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">已纳入项目总数</div>
                <div class="stat-val">547 <span style="font-size:14px;color:var(--text-muted)">项</span></div>
                <div class="stat-trend">涵盖 300+ 家银行、证券、保险及科技机构</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">主要完成人信息量</div>
                <div class="stat-val">5,000+ <span style="font-size:14px;color:var(--text-muted)">人次</span></div>
                <div class="stat-trend">支持按专家/完成人姓名全库精准检索</div>
            </div>
        </div>

        <div class="controls-bar">
            <div class="filter-group">
                <span class="filter-label">评选年度：</span>
                <button class="btn-filter active" onclick="filterYear('ALL', this)">全部（547项）</button>
                <button class="btn-filter" onclick="filterYear('2024', this)">2024年度（290项）</button>
                <button class="btn-filter" onclick="filterYear('2023', this)">2023年度（257项）</button>
            </div>
            <div class="filter-group">
                <span class="filter-label">奖项等级：</span>
                <button class="btn-filter active" onclick="filterPrize('ALL', this)">全部等级</button>
                <button class="btn-filter" onclick="filterPrize('特等奖', this)">特等奖</button>
                <button class="btn-filter" onclick="filterPrize('一等奖', this)">一等奖</button>
                <button class="btn-filter" onclick="filterPrize('二等奖', this)">二等奖</button>
                <button class="btn-filter" onclick="filterPrize('三等奖', this)">三等奖</button>
                <button class="btn-filter" onclick="filterPrize('专项奖', this)">专项微创新奖</button>
            </div>
            <div class="search-box">
                <span class="search-icon">🔍</span>
                <input type="text" class="search-input" id="searchKeyword" placeholder="检索项目、单位或主要完成人姓名..." oninput="applyFilters()">
            </div>
            <button class="btn-print" onclick="window.print()">🖨️ 打印 / 另存为 PDF</button>
        </div>

        <div class="table-container">
            <table>
                <thead>
                    <tr>
                        <th style="width: 60px; text-align: center;">年度</th>
                        <th style="width: 50px; text-align: center;">序号</th>
                        <th style="width: 100px; text-align: center;">拟获奖等级</th>
                        <th style="width: 320px;">项目名称</th>
                        <th style="width: 260px;">完成单位</th>
                        <th>主要完成人</th>
                        <th style="width: 110px; text-align: center;">行业分类</th>
                    </tr>
                </thead>
                <tbody id="tableBody"></tbody>
            </table>
        </div>
    </div>

    <script>
        const rawData = """ + json.dumps(combined_data, ensure_ascii=False) + """;
        let currentYear = 'ALL';
        let currentPrize = 'ALL';

        function filterYear(y, btn) {
            currentYear = y;
            document.querySelectorAll('.filter-group:nth-child(1) .btn-filter').forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            applyFilters();
        }

        function filterPrize(p, btn) {
            currentPrize = p;
            document.querySelectorAll('.filter-group:nth-child(2) .btn-filter').forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            applyFilters();
        }

        function getPrizeClass(prize) {
            if (prize.includes('特等')) return 'prize-special';
            if (prize.includes('一等')) return 'prize-1';
            if (prize.includes('二等')) return 'prize-2';
            if (prize.includes('三等')) return 'prize-3';
            return 'prize-spec';
        }

        function applyFilters() {
            const kw = document.getElementById('searchKeyword').value.trim().toLowerCase();
            const tbody = document.getElementById('tableBody');
            tbody.innerHTML = '';

            const filtered = rawData.filter(item => {
                const matchYear = currentYear === 'ALL' || item.year === currentYear;
                let matchPrize = false;
                if (currentPrize === 'ALL') matchPrize = true;
                else if (currentPrize === '专项奖') matchPrize = item.prize.includes('专项') || item.prize.includes('微创新');
                else matchPrize = item.prize === currentPrize;

                const matchKw = !kw || 
                    item.name.toLowerCase().includes(kw) || 
                    item.org.toLowerCase().includes(kw) || 
                    item.authors.toLowerCase().includes(kw) || 
                    item.category.toLowerCase().includes(kw);
                return matchYear && matchPrize && matchKw;
            });

            if (filtered.length === 0) {
                tbody.innerHTML = `<tr><td colspan="7" style="text-align:center;padding:40px;color:#94a3b8;">未检索到符合条件的项目，请调整检索词。</td></tr>`;
                return;
            }

            filtered.forEach(item => {
                const tr = document.createElement('tr');
                tr.innerHTML = `
                    <td style="text-align:center;font-weight:700;color:#64748b;">${item.year}</td>
                    <td style="text-align:center;color:#94a3b8;">${item.seq}</td>
                    <td style="text-align:center;"><span class="prize-tag ${getPrizeClass(item.prize)}">${item.prize}</span></td>
                    <td style="font-weight:700;color:#0f172a;">${item.name}</td>
                    <td style="font-weight:500;color:#334155;">${item.org}</td>
                    <td><div class="authors-text">${item.authors}</div></td>
                    <td style="text-align:center;"><span class="cat-tag">${item.category}</span></td>
                `;
                tbody.appendChild(tr);
            });
        }

        applyFilters();
    </script>
</body>
</html>
"""
    html_path = os.path.join(OUTPUT_DIR, "中国金融科技发展奖_近5年获奖名单与发文交互大屏.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    print(f"[OK] 交互大屏更新完成: {html_path}")

if __name__ == "__main__":
    build_full_html()
