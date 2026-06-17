# -*- coding: utf-8 -*-
import os
import math
import random
import json
from io import BytesIO
from datetime import datetime
from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# ---------- 配置（可自定义） ----------
MAX_ATTEMPTS = 5000

# ---------- 核心生成算法（与原版一致，兼容多组） ----------
def generate_numbers(lsl, usl, target_pp, target_ppk, n, max_attempts=MAX_ATTEMPTS):
    if n <= 0 or lsl >= usl:
        return None, None, None, None, None
    target_center = (lsl + usl) / 2.0
    target_sigma = (usl - lsl) / (6 * target_pp)
    gen_sigma = max(target_sigma * 0.85, 1e-6)

    for _ in range(max_attempts):
        samples = []
        for _ in range(n):
            while True:
                x = random.gauss(target_center, gen_sigma)
                if lsl <= x <= usl:
                    samples.append(x)
                    break
        mean_val = sum(samples) / n
        if n == 1:
            std_val = 0.0
            if lsl <= samples[0] <= usl:
                return samples, mean_val, std_val, samples[0], samples[0]
            else:
                continue
        else:
            variance = sum((x - mean_val) ** 2 for x in samples) / (n - 1)
            if variance <= 1e-12:
                continue
            std_val = math.sqrt(variance)

        pp = (usl - lsl) / (6 * std_val) if std_val > 0 else float('inf')
        if pp <= target_pp:
            continue
        if n >= 2 and std_val > 0:
            ppk_lower = (mean_val - lsl) / (3 * std_val)
            ppk_upper = (usl - mean_val) / (3 * std_val)
            ppk = min(ppk_lower, ppk_upper)
            if ppk <= target_ppk:
                continue
        return samples, mean_val, std_val, max(samples), min(samples)
    return None, None, None, None, None

# ---------- 统计指标计算函数 ----------
def compute_stats(data, lsl, usl):
    n = len(data)
    if n == 0:
        return {}
    avg = sum(data) / n
    if n == 1:
        s = 0.0
    else:
        s = math.sqrt(sum((x - avg) ** 2 for x in data) / (n - 1))
    var = s * s
    max_val = max(data)
    min_val = min(data)
    pp = (usl - lsl) / (6 * s) if s > 0 else float('inf')
    ppk_lower = (avg - lsl) / (3 * s) if s > 0 else float('inf')
    ppk_upper = (usl - avg) / (3 * s) if s > 0 else float('inf')
    ppk = min(ppk_lower, ppk_upper)
    cpk = ppk
    # 偏移系数 k（需要 Nom，此处先置 0，后续可扩展）
    k = 0.0
    return {
        'Avg': avg,
        's': s,
        'Var': var,
        'Max': max_val,
        'Min': min_val,
        'Pp': pp,
        'Ppk': ppk,
        'Cpk': cpk,
        'k': k
    }

# ---------- Flask 路由 ----------
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate():
    data = request.get_json()
    mode = data.get('mode')
    try:
        lsl = float(data['lsl'])
        usl = float(data['usl'])
        num_groups = int(data['num_groups'])
        nums_per_group = int(data['nums_per_group'])
        decimal = int(data['decimal'])
        selected_stats = data.get('stats', [])  # 用户选中的指标键名列表
    except (ValueError, KeyError):
        return jsonify({'error': '参数格式错误'}), 400

    if lsl >= usl:
        return jsonify({'error': '规格下限必须小于上限'}), 400

    # 正向生成
    if mode == 'forward':
        try:
            target_pp = float(data['target_pp'])
            target_ppk = float(data['target_ppk'])
        except:
            return jsonify({'error': '目标 Pp/Ppk 无效'}), 400
        if target_pp <= 0 or target_ppk <= 0:
            return jsonify({'error': 'Pp 和 Ppk 必须大于 0'}), 400
        groups = []
        for _ in range(num_groups):
            samples, _, _, _, _ = generate_numbers(lsl, usl, target_pp, target_ppk, nums_per_group)
            if samples is None:
                return jsonify({'error': f'第 {len(groups)+1} 组生成失败，请放宽规格或降低目标值'}), 400
            groups.append(samples)

    # 反向推算（从输入数据）
    else:  # backward
        raw_data = data.get('raw_data')
        if not raw_data or len(raw_data) == 0:
            return jsonify({'error': '请提供至少一组数据'}), 400
        groups = []
        for grp in raw_data:
            try:
                nums = [float(x) for x in grp]
            except:
                return jsonify({'error': '数据包含非数字内容'}), 400
            if len(nums) != nums_per_group:
                return jsonify({'error': f'每组数据个数应为 {nums_per_group}，但收到 {len(nums)}'}), 400
            groups.append(nums)

    # 计算每组统计指标
    results = []
    for grp in groups:
        stats = compute_stats(grp, lsl, usl)
        # 只保留用户选中的指标
        filtered = {k: stats.get(k, None) for k in selected_stats if k in stats}
        results.append({
            'data': grp,
            'stats': filtered
        })

    # 按小数位数格式化
    def fmt(val):
        if isinstance(val, float):
            return round(val, decimal)
        return val

    for res in results:
        res['data'] = [fmt(x) for x in res['data']]
        res['stats'] = {k: fmt(v) for k, v in res['stats'].items()}

    return jsonify({'results': results})

@app.route('/export', methods=['POST'])
def export():
    data = request.get_json()
    results = data.get('results')
    if not results:
        return jsonify({'error': '无数据可导出'}), 400

    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for idx, res in enumerate(results):
            df_data = pd.DataFrame(res['data'], columns=['随机数值'])
            df_stats = pd.DataFrame([res['stats']])
            # 每个组两个 Sheet
            df_data.to_excel(writer, sheet_name=f'组{idx+1}_数据', index=False)
            df_stats.to_excel(writer, sheet_name=f'组{idx+1}_统计', index=False)
    output.seek(0)
    return send_file(output, download_name=f'随机数结果_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                     as_attachment=True)

@app.route('/upload', methods=['POST'])
def upload():
    """接收上传的 Excel 文件，解析为多组数据（每列为一组）"""
    if 'file' not in request.files:
        return jsonify({'error': '未上传文件'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '文件名为空'}), 400
    try:
        df = pd.read_excel(file, header=None)
    except Exception as e:
        return jsonify({'error': f'解析文件失败：{str(e)}'}), 400

    # 每列为一组数据，忽略空列
    groups = []
    for col in df.columns:
        col_data = df[col].dropna().tolist()
        if col_data:
            groups.append(col_data)
    if not groups:
        return jsonify({'error': '未读取到有效数据'}), 400
    # 取第一组长度作为每组个数（要求所有组长度一致）
    nums_per_group = len(groups[0])
    for g in groups:
        if len(g) != nums_per_group:
            return jsonify({'error': f'各组数据个数不一致，请检查（需均为 {nums_per_group}）'}), 400
    # 转为二维列表
    raw_data = groups
    return jsonify({'raw_data': raw_data, 'nums_per_group': nums_per_group})

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=False)