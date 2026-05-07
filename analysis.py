"""
ELEC7082 AIF Project 2026 - Complete Market Analysis
Author: [Your Name]
Date: May 2026

Complete analysis covering:
1. Log returns and annualized risk/return (Std, VaR, CVaR)
2. Directional Change analysis (NDC, TMV, trend returns, DC-VaR/CVaR)
3. Correlation / co-movement between markets
4. Time period comparison (2019-2023 vs 2024-2025)
5. Volatility clustering detection
6. Portfolio optimization
7. Original finding: Gold's DC asymmetry
"""

import xlwings as xw
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy import stats
from scipy.optimize import minimize
import os
import warnings
warnings.filterwarnings('ignore')

OUTPUT_DIR = r'c:\Users\11194009\long\new\output'
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ============================================================
# 1. DATA LOADING via xlwings (TrustView transparent decryption)
# ============================================================
print("=" * 60)
print("1. LOADING DATA...")
print("=" * 60)

wb = xw.Book(r'c:\Users\11194009\long\new\Data2019-25_for_Project2026.xlsx')

index_sheets = ['AEX', 'AS51', 'SENSEX', 'FCHI', '930050', 'GDAXI', 'DJI', 'FTSE', 'HSI', 'IBEX', 'N225', 'NDX', 'SPX', 'SSMI', 'STI', 'GC', 'B']
name_map = {
    'AEX': 'AEX(Netherlands)', 'AS51': 'ASX(Australia)', 'SENSEX': 'SENSEX(India)',
    'FCHI': 'CAC40(France)', '930050': 'CSI(China)', 'GDAXI': 'DAX(Germany)',
    'DJI': 'DowJones(US)', 'FTSE': 'FTSE100(UK)', 'HSI': 'HangSeng(HK)',
    'IBEX': 'IBEX(Spain)', 'N225': 'Nikkei(Japan)', 'NDX': 'Nasdaq100(US)',
    'SPX': 'SP500(US)', 'SSMI': 'SMI(Swiss)', 'STI': 'STI(Singapore)',
    'GC': 'Gold', 'B': 'BrentOil'
}

all_data = {}
for sheet_name in index_sheets:
    ws = wb.sheets[sheet_name]
    raw = ws.used_range.value
    headers = raw[0]
    data_rows = raw[1:]
    df = pd.DataFrame(data_rows, columns=headers)
    df['Date'] = pd.to_datetime(df['Date'])
    df.set_index('Date', inplace=True)
    col_name = df.columns[0]
    df[col_name] = pd.to_numeric(df[col_name], errors='coerce')
    all_data[name_map[sheet_name]] = df[col_name]

wb.close()

prices = pd.DataFrame(all_data).sort_index()
log_returns = np.log(prices / prices.shift(1)).dropna(how='all')

print(f"Data shape: {prices.shape[0]} days, {prices.shape[1]} markets")
print(f"Date range: {prices.index[0].date()} to {prices.index[-1].date()}")
print(f"Markets: {list(prices.columns)}")

# ============================================================
# 2. RISK AND RETURN METRICS
# ============================================================
print("\n" + "=" * 60)
print("2. RISK AND RETURN ANALYSIS")
print("=" * 60)

def compute_metrics(returns, trading_days=252):
    """Compute annualized return, volatility, Sharpe, VaR, CVaR"""
    metrics = {}
    for col in returns.columns:
        r = returns[col].dropna()
        ann_return = r.mean() * trading_days
        ann_vol = r.std() * np.sqrt(trading_days)
        sharpe = ann_return / ann_vol if ann_vol > 0 else 0
        var_95 = np.percentile(r, 5)
        cvar_95 = r[r <= var_95].mean()
        var_99 = np.percentile(r, 1)
        cvar_99 = r[r <= var_99].mean()
        cum_ret = (1 + r).cumprod()
        peak = cum_ret.expanding().max()
        drawdown = (cum_ret - peak) / peak
        max_dd = drawdown.min()

        metrics[col] = {
            'Ann. Return (%)': ann_return * 100,
            'Ann. Volatility (%)': ann_vol * 100,
            'Sharpe Ratio': sharpe,
            'VaR 95% (daily)': var_95 * 100,
            'CVaR 95% (daily)': cvar_95 * 100,
            'VaR 99% (daily)': var_99 * 100,
            'CVaR 99% (daily)': cvar_99 * 100,
            'Max Drawdown (%)': max_dd * 100,
            'Skewness': r.skew(),
            'Kurtosis': r.kurtosis()
        }
    return pd.DataFrame(metrics).T

metrics_all = compute_metrics(log_returns)
print("\n--- Full Period (2019-2025) ---")
print(metrics_all.round(4).to_string())
metrics_all.round(4).to_csv(os.path.join(OUTPUT_DIR, 'risk_return_metrics.csv'))

# ============================================================
# 3. TIME PERIOD COMPARISON: 2019-2023 vs 2024+
# ============================================================
print("\n" + "=" * 60)
print("3. TIME PERIOD COMPARISON: 2019-2023 vs 2024+")
print("=" * 60)

ret_period1 = log_returns[log_returns.index < '2024-01-01']
ret_period2 = log_returns[log_returns.index >= '2024-01-01']

metrics_p1 = compute_metrics(ret_period1)
metrics_p2 = compute_metrics(ret_period2)

comparison = pd.DataFrame({
    'Return 2019-23 (%)': metrics_p1['Ann. Return (%)'],
    'Return 2024+ (%)': metrics_p2['Ann. Return (%)'],
    'Vol 2019-23 (%)': metrics_p1['Ann. Volatility (%)'],
    'Vol 2024+ (%)': metrics_p2['Ann. Volatility (%)'],
    'Sharpe 2019-23': metrics_p1['Sharpe Ratio'],
    'Sharpe 2024+': metrics_p2['Sharpe Ratio'],
    'CVaR95 2019-23 (%)': metrics_p1['CVaR 95% (daily)'],
    'CVaR95 2024+ (%)': metrics_p2['CVaR 95% (daily)'],
})
print(comparison.round(4).to_string())
comparison.round(4).to_csv(os.path.join(OUTPUT_DIR, 'period_comparison.csv'))

# ============================================================
# 4. CORRELATION ANALYSIS
# ============================================================
print("\n" + "=" * 60)
print("4. CORRELATION ANALYSIS")
print("=" * 60)

corr_matrix = log_returns.corr()
corr_matrix.round(3).to_csv(os.path.join(OUTPUT_DIR, 'correlation_matrix.csv'))

pairs = []
cols = corr_matrix.columns
for i in range(len(cols)):
    for j in range(i + 1, len(cols)):
        pairs.append((cols[i], cols[j], corr_matrix.iloc[i, j]))

pairs_sorted = sorted(pairs, key=lambda x: abs(x[2]), reverse=True)
print("\nTop 10 most correlated pairs:")
for a, b, c in pairs_sorted[:10]:
    print(f"  {a} <-> {b}: {c:.4f}")
print("\nLeast correlated pairs (Gold):")
for a, b, c in pairs_sorted[-5:]:
    print(f"  {a} <-> {b}: {c:.4f}")

# ============================================================
# 5. DIRECTIONAL CHANGE ANALYSIS (Deep)
# ============================================================
print("\n" + "=" * 60)
print("5. DIRECTIONAL CHANGE ANALYSIS")
print("=" * 60)

def directional_change_detailed(prices_series, theta):
    """Full DC analysis returning trend-level details."""
    prices_clean = prices_series.dropna()
    if len(prices_clean) < 2:
        return pd.DataFrame()

    trends = []
    mode = 'up'
    extreme_price = prices_clean.iloc[0]
    extreme_idx = prices_clean.index[0]
    trend_start_idx = prices_clean.index[0]
    trend_start_price = prices_clean.iloc[0]

    for i in range(1, len(prices_clean)):
        current_price = prices_clean.iloc[i]
        current_idx = prices_clean.index[i]

        if mode == 'up':
            if current_price > extreme_price:
                extreme_price = current_price
                extreme_idx = current_idx
            elif (extreme_price - current_price) / extreme_price >= theta:
                trend_return = np.log(extreme_price / trend_start_price)
                duration = (extreme_idx - trend_start_idx).days
                trends.append({
                    'type': 'upturn', 'start_date': trend_start_idx,
                    'end_date': extreme_idx, 'duration_days': duration,
                    'log_return': trend_return, 'start_price': trend_start_price,
                    'end_price': extreme_price
                })
                mode = 'down'
                trend_start_idx = extreme_idx
                trend_start_price = extreme_price
                extreme_price = current_price
                extreme_idx = current_idx
        else:
            if current_price < extreme_price:
                extreme_price = current_price
                extreme_idx = current_idx
            elif (current_price - extreme_price) / extreme_price >= theta:
                trend_return = np.log(extreme_price / trend_start_price)
                duration = (extreme_idx - trend_start_idx).days
                trends.append({
                    'type': 'downturn', 'start_date': trend_start_idx,
                    'end_date': extreme_idx, 'duration_days': duration,
                    'log_return': trend_return, 'start_price': trend_start_price,
                    'end_price': extreme_price
                })
                mode = 'up'
                trend_start_idx = extreme_idx
                trend_start_price = extreme_price
                extreme_price = current_price
                extreme_idx = current_idx

    return pd.DataFrame(trends)

# Analyze with theta = 2%
theta = 0.02
dc_details = {}
dc_risk_metrics = {}

print(f"\nDetailed DC Analysis (theta = {theta*100}%):")
print("-" * 90)
print(f"{'Market':<20} {'NDC':>5} {'Avg Up':>8} {'Avg Down':>9} {'Up Dur':>7} {'Dn Dur':>7} {'DC-VaR5%':>9} {'DC-CVaR5%':>10}")
print("-" * 90)

for col in prices.columns:
    trends_df = directional_change_detailed(prices[col], theta)
    dc_details[col] = trends_df

    if len(trends_df) > 0:
        up_trends = trends_df[trends_df['type'] == 'upturn']
        down_trends = trends_df[trends_df['type'] == 'downturn']

        ndc = len(trends_df)
        avg_up_return = up_trends['log_return'].mean() * 100 if len(up_trends) > 0 else 0
        avg_down_return = down_trends['log_return'].mean() * 100 if len(down_trends) > 0 else 0
        avg_up_duration = up_trends['duration_days'].mean() if len(up_trends) > 0 else 0
        avg_down_duration = down_trends['duration_days'].mean() if len(down_trends) > 0 else 0

        all_returns = trends_df['log_return'].values
        dc_var_95 = np.percentile(all_returns, 5) * 100
        dc_cvar_95 = all_returns[all_returns <= np.percentile(all_returns, 5)].mean() * 100 if len(all_returns) > 5 else dc_var_95

        dc_risk_metrics[col] = {
            'NDC': ndc,
            'Avg Upturn (%)': round(avg_up_return, 2),
            'Avg Downturn (%)': round(avg_down_return, 2),
            'Avg Up Duration (days)': round(avg_up_duration, 1),
            'Avg Down Duration (days)': round(avg_down_duration, 1),
            'DC-VaR 95% (%)': round(dc_var_95, 2),
            'DC-CVaR 95% (%)': round(dc_cvar_95, 2),
            'TMV': round(trends_df['log_return'].abs().sum(), 4),
            'Up/Down Ratio': round(len(up_trends) / max(len(down_trends), 1), 2)
        }

        print(f"{col:<20} {ndc:>5} {avg_up_return:>7.2f}% {avg_down_return:>8.2f}% {avg_up_duration:>6.1f}d {avg_down_duration:>6.1f}d {dc_var_95:>8.2f}% {dc_cvar_95:>9.2f}%")

dc_risk_df = pd.DataFrame(dc_risk_metrics).T
dc_risk_df.to_csv(os.path.join(OUTPUT_DIR, 'dc_detailed_metrics.csv'))

# Also compute for multiple thresholds
thetas = [0.01, 0.02, 0.05, 0.10]
dc_summary = {}
for col in prices.columns:
    dc_summary[col] = {}
    for th in thetas:
        events = directional_change_detailed(prices[col], th)
        if len(events) > 0:
            ndc = len(events)
            tmv = events['log_return'].abs().sum()
            avg_mag = events['log_return'].abs().mean()
            total_days = (prices[col].dropna().index[-1] - prices[col].dropna().index[0]).days
            avg_duration = total_days / ndc if ndc > 0 else 0
        else:
            ndc, tmv, avg_mag, avg_duration = 0, 0, 0, 0
        dc_summary[col][f'NDC(theta={th})'] = ndc
        dc_summary[col][f'TMV(theta={th})'] = round(tmv, 4)
        dc_summary[col][f'AvgMag(theta={th})'] = round(avg_mag, 4)
        dc_summary[col][f'AvgDays(theta={th})'] = round(avg_duration, 1)

dc_multi_df = pd.DataFrame(dc_summary).T
dc_multi_df.to_csv(os.path.join(OUTPUT_DIR, 'directional_change.csv'))

# Traditional vs DC comparison
trad_metrics = {}
for col in log_returns.columns:
    r = log_returns[col].dropna()
    trad_metrics[col] = {
        'Trad VaR 95% (daily %)': np.percentile(r, 5) * 100,
        'Trad CVaR 95% (daily %)': r[r <= np.percentile(r, 5)].mean() * 100,
    }
trad_df = pd.DataFrame(trad_metrics).T

comparison_risk = pd.DataFrame({
    'Trad VaR 95% (daily)': trad_df['Trad VaR 95% (daily %)'],
    'DC VaR 95% (per trend)': dc_risk_df['DC-VaR 95% (%)'],
    'Trad CVaR 95% (daily)': trad_df['Trad CVaR 95% (daily %)'],
    'DC CVaR 95% (per trend)': dc_risk_df['DC-CVaR 95% (%)'],
    'DC Avg Downturn (%)': dc_risk_df['Avg Downturn (%)'],
    'DC Avg Up Duration': dc_risk_df['Avg Up Duration (days)'],
    'DC Avg Down Duration': dc_risk_df['Avg Down Duration (days)'],
})
comparison_risk.round(3).to_csv(os.path.join(OUTPUT_DIR, 'traditional_vs_dc_comparison.csv'))

print("\n--- Traditional vs DC Risk Comparison ---")
print(comparison_risk.round(3).to_string())

# ============================================================
# 6. VOLATILITY CLUSTERING
# ============================================================
print("\n" + "=" * 60)
print("6. VOLATILITY CLUSTERING ANALYSIS")
print("=" * 60)

def ljung_box_squared(returns, lags=10):
    """Test for volatility clustering using Ljung-Box on squared returns"""
    r = returns.dropna()
    r_squared = r ** 2
    n = len(r_squared)
    r_sq_demean = r_squared - r_squared.mean()
    var_r_sq = np.var(r_sq_demean)

    acf_vals = []
    for k in range(1, lags + 1):
        c = np.sum(r_sq_demean[k:].values * r_sq_demean[:-k].values) / (n * var_r_sq)
        acf_vals.append(c)

    Q = n * (n + 2) * np.sum([(acf_vals[k-1]**2) / (n - k) for k in range(1, lags + 1)])
    p_value = 1 - stats.chi2.cdf(Q, lags)
    return Q, p_value, acf_vals[0]

vol_cluster_results = {}
for col in log_returns.columns:
    Q, p, acf1 = ljung_box_squared(log_returns[col])
    vol_cluster_results[col] = {
        'LB Q-stat': round(Q, 2),
        'p-value': f'{p:.6f}',
        'Clustering?': 'YES' if p < 0.05 else 'NO',
        'ACF(1) sq.returns': round(acf1, 4)
    }

vol_df = pd.DataFrame(vol_cluster_results).T
print(vol_df.to_string())
vol_df.to_csv(os.path.join(OUTPUT_DIR, 'volatility_clustering.csv'))

# ============================================================
# 7. ORIGINAL FINDING: Gold's DC Asymmetry
# ============================================================
print("\n" + "=" * 60)
print("7. ORIGINAL FINDING: Gold's Unique DC Behavior")
print("=" * 60)

gold_trends = dc_details['Gold']
sp500_trends = dc_details['SP500(US)']
oil_trends = dc_details['BrentOil']

gold_up = gold_trends[gold_trends['type'] == 'upturn']
gold_down = gold_trends[gold_trends['type'] == 'downturn']
sp_up = sp500_trends[sp500_trends['type'] == 'upturn']
sp_down = sp500_trends[sp500_trends['type'] == 'downturn']

print(f"\n{'Metric':<35} {'Gold':>12} {'SP500(US)':>12} {'BrentOil':>12}")
print("-" * 75)
print(f"{'Avg upturn magnitude (%)':<35} {gold_up['log_return'].mean()*100:>11.2f}% {sp_up['log_return'].mean()*100:>11.2f}% {oil_trends[oil_trends['type']=='upturn']['log_return'].mean()*100:>11.2f}%")
print(f"{'Avg downturn magnitude (%)':<35} {gold_down['log_return'].mean()*100:>11.2f}% {sp_down['log_return'].mean()*100:>11.2f}% {oil_trends[oil_trends['type']=='downturn']['log_return'].mean()*100:>11.2f}%")
print(f"{'Avg upturn duration (days)':<35} {gold_up['duration_days'].mean():>11.1f}d {sp_up['duration_days'].mean():>11.1f}d {oil_trends[oil_trends['type']=='upturn']['duration_days'].mean():>11.1f}d")
print(f"{'Avg downturn duration (days)':<35} {gold_down['duration_days'].mean():>11.1f}d {sp_down['duration_days'].mean():>11.1f}d {oil_trends[oil_trends['type']=='downturn']['duration_days'].mean():>11.1f}d")
print(f"{'DC-CVaR 95% (%)':<35} {dc_risk_metrics['Gold']['DC-CVaR 95% (%)']:>11.2f}% {dc_risk_metrics['SP500(US)']['DC-CVaR 95% (%)']:>11.2f}% {dc_risk_metrics['BrentOil']['DC-CVaR 95% (%)']:>11.2f}%")
print(f"{'Up/Down magnitude ratio':<35} {abs(gold_up['log_return'].mean()/gold_down['log_return'].mean()):>12.2f} {abs(sp_up['log_return'].mean()/sp_down['log_return'].mean()):>12.2f} {abs(oil_trends[oil_trends['type']=='upturn']['log_return'].mean()/oil_trends[oil_trends['type']=='downturn']['log_return'].mean()):>12.2f}")

# ============================================================
# 8. PORTFOLIO OPTIMIZATION
# ============================================================
print("\n" + "=" * 60)
print("8. PORTFOLIO OPTIMIZATION")
print("=" * 60)

portfolio_assets = ['SP500(US)', 'Nasdaq100(US)', 'DAX(Germany)', 'SENSEX(India)', 'Gold', 'BrentOil']
port_returns = log_returns[portfolio_assets].dropna()

def portfolio_performance(weights, mean_returns, cov_matrix):
    ret = np.sum(mean_returns * weights) * 252
    vol = np.sqrt(np.dot(weights.T, np.dot(cov_matrix * 252, weights)))
    return ret, vol

def neg_sharpe(weights, mean_returns, cov_matrix, rf=0.02):
    ret, vol = portfolio_performance(weights, mean_returns, cov_matrix)
    return -(ret - rf) / vol

def portfolio_vol(weights, mean_returns, cov_matrix):
    return np.sqrt(np.dot(weights.T, np.dot(cov_matrix * 252, weights)))

mean_ret = port_returns.mean()
cov_mat = port_returns.cov()
n_assets = len(portfolio_assets)

constraints = {'type': 'eq', 'fun': lambda w: np.sum(w) - 1}
bounds = tuple((0, 0.5) for _ in range(n_assets))
init_weights = np.array([1/n_assets] * n_assets)

opt_sharpe = minimize(neg_sharpe, init_weights, args=(mean_ret, cov_mat),
                      method='SLSQP', bounds=bounds, constraints=constraints)
opt_minvol = minimize(portfolio_vol, init_weights, args=(mean_ret, cov_mat),
                      method='SLSQP', bounds=bounds, constraints=constraints)
eq_weights = np.array([1/n_assets] * n_assets)

print("\n--- Portfolio Comparison ---")
print(f"{'Portfolio':<25} {'Return':>8} {'Volatility':>11} {'Sharpe':>8} | Weights")
print("-" * 100)

for name, w in [('Max Sharpe', opt_sharpe.x), ('Min Variance', opt_minvol.x), ('Equal Weight', eq_weights)]:
    ret, vol = portfolio_performance(w, mean_ret, cov_mat)
    sharpe = (ret - 0.02) / vol
    weights_str = ', '.join([f"{portfolio_assets[i]}:{w[i]:.1%}" for i in range(n_assets) if w[i] > 0.01])
    print(f"{name:<25} {ret*100:>7.2f}% {vol*100:>10.2f}% {sharpe:>7.3f}  | {weights_str}")

port_results = pd.DataFrame({
    'Max Sharpe': opt_sharpe.x,
    'Min Variance': opt_minvol.x,
    'Equal Weight': eq_weights
}, index=portfolio_assets)
port_results.to_csv(os.path.join(OUTPUT_DIR, 'portfolio_weights.csv'))

# Efficient Frontier
target_returns = np.linspace(0.02, 0.20, 20)
ef_vols = []
ef_rets = []
for target in target_returns:
    constraints_ef = [
        {'type': 'eq', 'fun': lambda w: np.sum(w) - 1},
        {'type': 'eq', 'fun': lambda w, t=target: np.sum(mean_ret * w) * 252 - t}
    ]
    result = minimize(portfolio_vol, init_weights, args=(mean_ret, cov_mat),
                      method='SLSQP', bounds=bounds, constraints=constraints_ef)
    if result.success:
        ret, vol = portfolio_performance(result.x, mean_ret, cov_mat)
        ef_rets.append(ret * 100)
        ef_vols.append(vol * 100)

# ============================================================
# 9. GENERATE ALL CHARTS
# ============================================================
print("\n" + "=" * 60)
print("9. GENERATING CHARTS...")
print("=" * 60)

# Chart 1: Risk-Return scatter
fig, ax = plt.subplots(figsize=(12, 8))
x = metrics_all['Ann. Volatility (%)']
y = metrics_all['Ann. Return (%)']
ax.scatter(x, y, s=100, alpha=0.7, edgecolors='black')
for i, label in enumerate(metrics_all.index):
    ax.annotate(label, (x.iloc[i], y.iloc[i]), fontsize=8, ha='left', va='bottom')
ax.set_xlabel('Annualized Volatility (%)')
ax.set_ylabel('Annualized Return (%)')
ax.set_title('Risk vs Return (2019-2025)')
ax.axhline(y=0, color='gray', linestyle='--', alpha=0.5)
ax.grid(True, alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'risk_return_scatter.png'), dpi=150)
plt.close()

# Chart 2: Correlation heatmap
fig, ax = plt.subplots(figsize=(14, 10))
im = ax.imshow(corr_matrix.values, cmap='RdYlGn', vmin=-1, vmax=1)
ax.set_xticks(range(len(corr_matrix.columns)))
ax.set_yticks(range(len(corr_matrix.columns)))
ax.set_xticklabels(corr_matrix.columns, rotation=45, ha='right', fontsize=8)
ax.set_yticklabels(corr_matrix.columns, fontsize=8)
plt.colorbar(im)
ax.set_title('Correlation Matrix of Log Returns')
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'correlation_heatmap.png'), dpi=150)
plt.close()

# Chart 3: Rolling volatility
fig, ax = plt.subplots(figsize=(14, 7))
selected = ['SP500(US)', 'HangSeng(HK)', 'Gold', 'BrentOil', 'DAX(Germany)', 'Nikkei(Japan)']
for col in selected:
    if col in log_returns.columns:
        rolling_vol = log_returns[col].rolling(30).std() * np.sqrt(252) * 100
        ax.plot(rolling_vol.index, rolling_vol.values, label=col, alpha=0.8)
ax.set_xlabel('Date')
ax.set_ylabel('30-day Rolling Volatility (Ann. %)')
ax.set_title('Rolling Volatility - Evidence of Volatility Clustering')
ax.legend(loc='upper right', fontsize=8)
ax.grid(True, alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'rolling_volatility.png'), dpi=150)
plt.close()

# Chart 4: Cumulative returns
fig, ax = plt.subplots(figsize=(14, 7))
cum_returns = (1 + log_returns).cumprod()
for col in cum_returns.columns:
    ax.plot(cum_returns.index, cum_returns[col].values, label=col, alpha=0.7)
ax.set_xlabel('Date')
ax.set_ylabel('Cumulative Return (1 = start)')
ax.set_title('Cumulative Returns (2019-2025)')
ax.legend(loc='upper left', fontsize=7, ncol=3)
ax.grid(True, alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'cumulative_returns.png'), dpi=150)
plt.close()

# Chart 5: Period comparison
fig, axes = plt.subplots(1, 2, figsize=(16, 8))
idx = range(len(comparison))
width = 0.35
axes[0].barh([i - width/2 for i in idx], comparison['Return 2019-23 (%)'], width, label='2019-2023', color='steelblue')
axes[0].barh([i + width/2 for i in idx], comparison['Return 2024+ (%)'], width, label='2024+', color='coral')
axes[0].set_yticks(idx)
axes[0].set_yticklabels(comparison.index, fontsize=7)
axes[0].set_xlabel('Annualized Return (%)')
axes[0].set_title('Return: 2019-2023 vs 2024+')
axes[0].legend()
axes[0].grid(True, alpha=0.3, axis='x')
axes[1].barh([i - width/2 for i in idx], comparison['Vol 2019-23 (%)'], width, label='2019-2023', color='steelblue')
axes[1].barh([i + width/2 for i in idx], comparison['Vol 2024+ (%)'], width, label='2024+', color='coral')
axes[1].set_yticks(idx)
axes[1].set_yticklabels(comparison.index, fontsize=7)
axes[1].set_xlabel('Annualized Volatility (%)')
axes[1].set_title('Volatility: 2019-2023 vs 2024+')
axes[1].legend()
axes[1].grid(True, alpha=0.3, axis='x')
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'period_comparison.png'), dpi=150)
plt.close()

# Chart 6: DC trend return distributions
fig, axes = plt.subplots(2, 3, figsize=(15, 10))
compare_markets = ['Gold', 'SP500(US)', 'Nasdaq100(US)', 'HangSeng(HK)', 'DAX(Germany)', 'BrentOil']
for i, col in enumerate(compare_markets):
    ax = axes[i // 3, i % 3]
    trends = dc_details[col]
    if len(trends) > 0:
        up_rets = trends[trends['type'] == 'upturn']['log_return'] * 100
        down_rets = trends[trends['type'] == 'downturn']['log_return'] * 100
        ax.hist(up_rets, bins=20, alpha=0.6, color='green', label=f'Upturns (n={len(up_rets)})')
        ax.hist(down_rets, bins=20, alpha=0.6, color='red', label=f'Downturns (n={len(down_rets)})')
        ax.axvline(x=0, color='black', linestyle='--', alpha=0.5)
        ax.set_title(f'{col} DC Trend Returns (theta=2%)', fontsize=10)
        ax.set_xlabel('Log Return (%)')
        ax.legend(fontsize=8)
        ax.grid(True, alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'dc_trend_distributions.png'), dpi=150)
plt.close()

# Chart 7: Efficient Frontier
fig, ax = plt.subplots(figsize=(10, 7))
if ef_vols:
    ax.plot(ef_vols, ef_rets, 'b-', linewidth=2, label='Efficient Frontier')
for i, asset in enumerate(portfolio_assets):
    r = mean_ret[asset] * 252 * 100
    v = port_returns[asset].std() * np.sqrt(252) * 100
    ax.scatter(v, r, s=100, zorder=5)
    ax.annotate(asset, (v, r), fontsize=9, ha='left', va='bottom')
ret_ms, vol_ms = portfolio_performance(opt_sharpe.x, mean_ret, cov_mat)
ret_mv, vol_mv = portfolio_performance(opt_minvol.x, mean_ret, cov_mat)
ax.scatter(vol_ms*100, ret_ms*100, marker='*', s=300, color='gold', zorder=6, label='Max Sharpe')
ax.scatter(vol_mv*100, ret_mv*100, marker='*', s=300, color='green', zorder=6, label='Min Variance')
ax.set_xlabel('Annualized Volatility (%)')
ax.set_ylabel('Annualized Return (%)')
ax.set_title('Efficient Frontier & Individual Assets')
ax.legend()
ax.grid(True, alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'efficient_frontier.png'), dpi=150)
plt.close()

# Chart 8: Traditional vs DC CVaR
fig, ax = plt.subplots(figsize=(12, 7))
x_pos = range(len(comparison_risk))
width = 0.35
ax.barh([p - width/2 for p in x_pos], comparison_risk['Trad CVaR 95% (daily)'].abs(), width,
        label='Traditional CVaR (daily)', color='steelblue', alpha=0.8)
ax.barh([p + width/2 for p in x_pos], comparison_risk['DC CVaR 95% (per trend)'].abs(), width,
        label='DC CVaR (per trend)', color='coral', alpha=0.8)
ax.set_yticks(x_pos)
ax.set_yticklabels(comparison_risk.index, fontsize=8)
ax.set_xlabel('|CVaR| at 95% confidence (%)')
ax.set_title('Traditional vs Directional Change CVaR Comparison')
ax.legend()
ax.grid(True, alpha=0.3, axis='x')
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'trad_vs_dc_cvar.png'), dpi=150)
plt.close()

# Chart 9: Gold vs SP500 DC scatter
fig, axes = plt.subplots(1, 2, figsize=(12, 5))
for i, (col, trends) in enumerate([('Gold', gold_trends), ('SP500(US)', sp500_trends)]):
    ax = axes[i]
    up = trends[trends['type'] == 'upturn']
    down = trends[trends['type'] == 'downturn']
    ax.scatter(up['duration_days'], up['log_return']*100, color='green', alpha=0.6, label='Upturns', s=50)
    ax.scatter(down['duration_days'], down['log_return']*100, color='red', alpha=0.6, label='Downturns', s=50)
    ax.axhline(y=0, color='black', linestyle='--', alpha=0.3)
    ax.set_xlabel('Duration (days)')
    ax.set_ylabel('Trend Return (%)')
    ax.set_title(f'{col}: Duration vs Return per DC Trend')
    ax.legend()
    ax.grid(True, alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'gold_vs_sp500_dc_scatter.png'), dpi=150)
plt.close()

# Chart 10: DC NDC comparison
fig, ax = plt.subplots(figsize=(12, 7))
ndc_values = [dc_risk_metrics[col]['NDC'] for col in prices.columns]
ax.barh(range(len(prices.columns)), ndc_values, color='teal', alpha=0.7)
ax.set_yticks(range(len(prices.columns)))
ax.set_yticklabels(prices.columns, fontsize=8)
ax.set_xlabel('Number of Directional Changes (theta=2%)')
ax.set_title('Directional Change Frequency (NDC) by Market')
ax.grid(True, alpha=0.3, axis='x')
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, 'dc_ndc_comparison.png'), dpi=150)
plt.close()

print("\n" + "=" * 60)
print("ANALYSIS COMPLETE!")
print(f"All outputs saved to: {OUTPUT_DIR}")
print("=" * 60)
print("\nFiles generated:")
for f in sorted(os.listdir(OUTPUT_DIR)):
    print(f"  - {f}")
