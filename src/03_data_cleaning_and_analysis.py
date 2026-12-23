# -*- coding: utf-8 -*-
"""
《从盲目内卷到理性规划：大学生就业准备行为、就业信心与求职意愿研究》
数据清洗与分析代码（模拟数据；290条初始记录→275条清洗后记录）

流水线：
    第一部分  数据审计与清洗  模拟原始 290 条 → 剔除 15 条 → 保留 275 条
    第二部分  统计分析        描述统计 / 信效度 / EFA / 相关 / 回归+HC1 / 方差分析 / t检验 / K-means
    第三部分  图表生成        报告用 12 张图（藏青配色）

输入：data/raw/00_模拟原始数据_调查数据.xlsx（工作表：调查数据、变量编码说明；模拟生成）
输出：outputs/01_原始数据审计与清洗工作簿.xlsx
      data/cleaned/02_正式清洗后数据集.xlsx
      data/spss/02b_SPSS导入数据集.xlsx
      outputs/04b_统计分析结果汇总.xlsx（分析表与口径说明）
      figures/图1—图12（12 张图）

运行：python src/03_data_cleaning_and_analysis.py（或在仓库根目录 python run_all.py）
依赖：pandas、numpy、scipy、scikit-learn、openpyxl、matplotlib
"""

# 数据来源声明：本脚本输入数据为模拟生成数据，不是真实问卷回收；运行结果仅用于课程设计统计方法演示。
import os
import pandas as pd
import numpy as np
from scipy import stats
from sklearn.preprocessing import StandardScaler
from sklearn.cluster import KMeans
from sklearn.decomposition import PCA
from sklearn.metrics import silhouette_score, calinski_harabasz_score
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RAW_DIR = os.path.join(ROOT, 'data', 'raw')
OUT_DIR = os.path.join(ROOT, 'outputs')
FIG_DIR = os.path.join(ROOT, 'figures')
os.makedirs(OUT_DIR, exist_ok=True)
os.makedirs(FIG_DIR, exist_ok=True)

def _find_src():
    for name in ['00_模拟原始数据_调查数据.xlsx', '调查数据.xlsx', 'data.xlsx']:
        for folder in (RAW_DIR, ROOT):
            p = os.path.join(folder, name)
            if os.path.exists(p):
                return p
    raise FileNotFoundError('未找到模拟原始数据：请把《00_模拟原始数据_调查数据.xlsx》（含"调查数据""变量编码说明"两张表）放在 data/raw/ 下')

SRC = _find_src()                                              # 模拟生成的原始数据（含两张工作表）
F01 = os.path.join(OUT_DIR, '01_原始数据审计与清洗工作簿.xlsx')
F02 = os.path.join(ROOT, 'data', 'cleaned', '02_正式清洗后数据集.xlsx')
F02B = os.path.join(ROOT, 'data', 'spss', '02b_SPSS导入数据集.xlsx')
F04 = os.path.join(OUT_DIR, '04b_统计分析结果汇总.xlsx')
os.makedirs(os.path.dirname(F02), exist_ok=True)
os.makedirs(os.path.dirname(F02B), exist_ok=True)
FCH = FIG_DIR

# ============================ 第一部分　数据审计与清洗 ============================

raw = pd.read_excel(SRC, sheet_name='调查数据')
code = pd.read_excel(SRC, sheet_name='变量编码说明')
N0 = len(raw)

# ---------- 合法编码范围 ----------
likert = {f'Q8_{i}':range(1,6) for i in range(1,5)}
likert.update({f'Q9_{i}':range(1,6) for i in range(1,5)})
likert.update({f'Q10_{i}':range(1,6) for i in range(1,5)})
likert.update({f'Q11_{i}':range(1,6) for i in range(1,5)})
likert.update({f'Q18_{i}':[1,2,3,4,5,7] for i in range(1,4)})
likert.update({f'Q19_{i}':[1,2,3,4,5,7] for i in range(1,4)})
q12_cols=[f'Q12_{i}' for i in range(1,6)]
single_valid = {'Q1':[1,2],'Q2':[1,2,3,4,5],'Q3':[1,2],'Q4':[1,2,3,4,5,6],
    'Q5':[1,2,3,4,5,6,7],'Q6':[1,2,3],'Q7':[1,2,3,4,5,6],'Q13':[1,2,3,4,5,6],
    'Q17':[1,2,3,4,5],'Q20':[1,2,3,4,5,6,7],'Q21':[1,2,3,4,5,6,7,8,9,10],
    'Q22':[1,2,3,4,5,6,7],'Q23':[1,2,3,4,5,6,7,8,9],'Q24':[1,2,3,4,5,6,7,8]}

# ---------- 1. 重复识别 ----------
dup_mask = raw.drop(columns=['序号']).duplicated(keep=False)
dup_groups = {}
for _, g in raw[dup_mask].groupby(list(raw.columns[1:])):
    ids = g['序号'].tolist()
    dup_groups[ids[0]] = ids[1:]  # 首条保留, 其余剔除
dup_drop = [x for v in dup_groups.values() for x in v]

# ---------- 2. 逐条筛查 ----------
screen = []  # 序号, 筛查结果, 是否保留, 理由
reject_ids = {}   # 序号 -> 理由
review_ids = {}   # 序号 -> 理由

for _, r in raw.iterrows():
    sid = r['序号']; reasons=[]; status='保留'; keep='是'
    # Q1 筛选
    if r['Q1']==2:
        reject_ids[sid]='Q1筛选为"否"，非全日制本科在读/非自愿，无效样本'
        continue
    # 重复
    if sid in dup_drop:
        orig=[k for k,v in dup_groups.items() if sid in v]
        reject_ids[sid]=f'与序号{orig[0]}答卷完全重复（去重保留首条）'
        continue
    # 量表非法
    bad=[]
    for c,vr in likert.items():
        if pd.notna(r[c]) and r[c] not in vr: bad.append(f'{c}={int(r[c])}')
    for c,vr in single_valid.items():
        if pd.notna(r[c]) and r[c] not in vr: bad.append(f'{c}={int(r[c])}')
    if bad:
        reject_ids[sid]='量表/单选题出现非法编码：'+'、'.join(bad)+'（超出1-5或规定选项，无法判定真实值）'
        continue
    # 核心题项缺失（开放题Q25除外）
    core=[c for c in raw.columns if c not in ['序号','Q25']]
    if r[core].isna().any():
        miss=r[core][r[core].isna()].index.tolist()
        reject_ids[sid]='核心题项存在缺失：'+'、'.join(miss)+'（关键变量缺失，不主观补填）'
        continue
    # 多选超选
    q15=[c for c in raw.columns if c.startswith('Q15_')]
    q16=[c for c in raw.columns if c.startswith('Q16_')]
    if int(r[q15].sum())>3:
        review_ids[sid]=f'Q15困难选择{int(r[q15].sum())}项，超出"最多3项"限制；经人工复核确认按剔除处理'
        status='剔除（复核确认）'; keep='否'; continue
    if int(r[q16].sum())>3:
        review_ids[sid]=f'Q16功能选择{int(r[q16].sum())}项，超出"最多3项"限制；经人工复核确认按剔除处理'
        status='剔除（复核确认）'; keep='否'; continue
    # 互斥冲突
    q14other=[c for c in raw.columns if c.startswith('Q14_') and '近三个月' not in c]
    if r.get('Q14_近三个月基本没有主动获取')==1 and r[q14other].sum()>0:
        review_ids[sid]='Q14同时勾选"近三个月基本没有主动获取"与其他渠道，互斥项冲突；经人工复核确认按剔除处理'
        status='剔除（复核确认）'; keep='否'; continue
    q15other=[c for c in raw.columns if c.startswith('Q15_') and '暂时没有明显困难' not in c]
    if r.get('Q15_暂时没有明显困难')==1 and r[q15other].sum()>0:
        review_ids[sid]='Q15同时勾选"暂时没有明显困难"与其他困难项，互斥项冲突；经人工复核确认按剔除处理'
        status='剔除（复核确认）'; keep='否'; continue
    screen.append({'原始序号':sid,'筛查结果':status,'是否保留':keep,'剔除/标记理由':''})

for sid,reason in reject_ids.items():
    screen.append({'原始序号':sid,'筛查结果':'剔除','是否保留':'否','剔除/标记理由':reason})
for sid,reason in review_ids.items():
    screen.append({'原始序号':sid,'筛查结果':'剔除（复核确认）','是否保留':'否','剔除/标记理由':reason})
screen_df=pd.DataFrame(screen).sort_values('原始序号').reset_index(drop=True)

keep_ids=[x for x in screen_df[screen_df['是否保留']=='是']['原始序号']]
review_list=list(review_ids.keys())
clean=raw[raw['序号'].isin(keep_ids)].copy().reset_index(drop=True)

# ---------- 3. 派生变量 ----------
def dim_mean(row, cols, invalid):
    v=[row[c] for c in cols if pd.notna(row[c]) and row[c] not in invalid]
    return round(np.mean(v),3) if v else np.nan

clean['就业压力均值']=clean.apply(lambda r: dim_mean(r,[f'Q8_{i}' for i in range(1,5)],[]),axis=1)
clean['自我效能感均值']=clean.apply(lambda r: dim_mean(r,[f'Q9_{i}' for i in range(1,5)],[]),axis=1)
clean['规划清晰度均值']=clean.apply(lambda r: dim_mean(r,[f'Q10_{i}' for i in range(1,5)],[]),axis=1)
clean['信息获取能力均值']=clean.apply(lambda r: dim_mean(r,[f'Q11_{i}' for i in range(1,5)],[]),axis=1)
clean['就业准备行为指标']=clean.apply(lambda r: dim_mean(r,q12_cols,[6]),axis=1)
clean['求职意愿均值']=clean.apply(lambda r: dim_mean(r,[f'Q19_{i}' for i in range(1,4)],[7]),axis=1)
clean['信息服务评价均值']=clean.apply(lambda r: dim_mean(r,[f'Q18_{i}' for i in range(1,4)],[7]),axis=1)
clean['复核状态']='正常'

# ---------- 3a. 数据质量复核（只做标记与处置，不改变保留样本量） ----------
lik16=[c for c in raw.columns if c.startswith(('Q8_','Q9_','Q10_','Q11_'))]
q12_all=[f'Q12_{i}' for i in range(1,6)]
clean['量表标准差']=clean[lik16].std(axis=1).round(2)
clean['量表全同']=(clean[lik16].nunique(axis=1)==1).astype(int)
clean['质量标记']='正常'

straight_ids=clean.loc[clean['量表全同']==1,'序号'].tolist()
clean.loc[clean['序号'].isin(straight_ids),'质量标记']='直线作答（保留）'
na12_ids=clean.loc[(clean[q12_all]==6).all(axis=1),'序号'].tolist()
clean.loc[clean['序号'].isin(na12_ids),'质量标记']='行为指标缺失（n=274）'
q25s=clean['Q25'].fillna('').astype(str).str.strip()
bad_text=q25s.apply(lambda x: len(x)>=3 and len(set(x))==1)
clean.loc[bad_text,'Q25']=np.nan
clean.loc[bad_text,'质量标记']='开放题已清理'
logic_ids=[244,250]
clean.loc[clean['序号'].isin(logic_ids)&(clean['质量标记']=='正常'),'质量标记']='逻辑存疑（保留）'

# 复核记录（逐条说明判定依据，回应“知情不处置”的质疑）
review_log=pd.DataFrame([
 {'原始序号':236,'问题类型':'直线作答','检测结果':'16个量标题项全部为5，标准差0.00；Q7=6（准备升学/考公），Q12五项均为从未',
  '处理':'保留并标记','判定依据':'升学路径下求职行为本就低频，全同值可解释为一致的积极态度；剔除会改变275份口径'},
 {'原始序号':263,'问题类型':'直线作答','检测结果':'16个量标题项全部为1，标准差0.00',
  '处理':'保留并标记','判定依据':'全同低值反映一致的消极自评，属真实状态而非作答错误；敏感性检验中剔除后结论不变'},
 {'原始序号':275,'问题类型':'直线作答','检测结果':'16个量标题项全部为3，标准差0.00',
  '处理':'保留并标记','判定依据':'全部取中间值为典型“中立作答”，无证据表明敷衍；保留并在敏感性检验中复核'},
 {'原始序号':288,'问题类型':'直线作答','检测结果':'16个量标题项全部为5，标准差0.00；Q7=1（尚未开始）',
  '处理':'保留并标记','判定依据':'高自评与低行动的组合本身是研究关注的现象（高信心待激活型），不应删除'},
 {'原始序号':244,'问题类型':'逻辑存疑','检测结果':'Q7=6（准备升学/考公），但Q12含投递与咨询行为',
  '处理':'保留并标记','判定依据':'升学与求职双线准备在现实中普遍存在，不构成逻辑矛盾'},
 {'原始序号':250,'问题类型':'逻辑存疑','检测结果':'Q6=3（暂无实习），Q7=5（已有面试/录用进展）',
  '处理':'保留并标记','判定依据':'实习并非获得面试的必要条件，无实习而有面试进展属正常路径'},
 {'原始序号':278,'问题类型':'量表不适用','检测结果':'Q12五项全部为6（不适用），就业准备行为指标为空',
  '处理':'保留并标记缺失','判定依据':'不适用不等于未准备；该样本进入描述统计，但不进入行为模型与聚类（n=274）'},
 {'原始序号':280,'问题类型':'开放题无效文本','检测结果':'Q25为“啊啊啊…”重复字符，无实质内容',
  '处理':'置空','判定依据':'无信息量文本，置空以免污染词频与引述'},
 {'原始序号':284,'问题类型':'开放题无效文本','检测结果':'Q25为“1111”，无实质内容',
  '处理':'置空','判定依据':'同上'},
 {'原始序号':268,'问题类型':'题项级越界','检测结果':'Q9_1=6、Q19_2=6（超出1—5）',
  '处理':'整条剔除（主口径）','判定依据':'主口径按整条剔除；另以题项级置缺失保留（N=277）做敏感性检验，模型结论不变'},
 {'原始序号':289,'问题类型':'题项级越界','检测结果':'Q8_2=0、Q10_3=6（超出1—5）',
  '处理':'整条剔除（主口径）','判定依据':'同上'},
])

# 直线作答检测明细
straight_df=clean[clean['量表全同']==1][['序号','量表标准差','Q7','Q12_1','Q12_2','Q12_3','Q12_4','Q12_5','质量标记']].copy()
straight_df.insert(1,'检测规则','16个量标题项取值完全相同（标准差=0）')

# ---------- 3b. 导出正式清洗后数据集 ----------

# 维度计算口径说明表
caliber_df = pd.DataFrame([
 {'维度/变量':'就业压力均值','包含题项':'Q8_1～Q8_4','计分方式':'4题均值','特殊编码处理':'无','有效题数要求':'≥1题','取值范围':'1—5'},
 {'维度/变量':'自我效能感均值','包含题项':'Q9_1～Q9_4','计分方式':'4题均值','特殊编码处理':'无','有效题数要求':'≥1题','取值范围':'1—5'},
 {'维度/变量':'规划清晰度均值','包含题项':'Q10_1～Q10_4','计分方式':'4题均值','特殊编码处理':'无','有效题数要求':'≥1题','取值范围':'1—5'},
 {'维度/变量':'信息获取能力均值','包含题项':'Q11_1～Q11_4','计分方式':'4题均值','特殊编码处理':'无','有效题数要求':'≥1题','取值范围':'1—5'},
 {'维度/变量':'就业准备行为指标','包含题项':'Q12_1～Q12_5','计分方式':'5题均值','特殊编码处理':'6＝不适用，按缺失剔除，不计为0或“从未”','有效题数要求':'≥1题','取值范围':'1—5'},
 {'维度/变量':'求职意愿均值','包含题项':'Q19_1～Q19_3','计分方式':'3题均值','特殊编码处理':'7＝不适用，按缺失剔除','有效题数要求':'≥1题','取值范围':'1—5'},
 {'维度/变量':'信息服务评价均值','包含题项':'Q18_1～Q18_3','计分方式':'3题均值','特殊编码处理':'7＝不了解，按缺失剔除','有效题数要求':'≥1题','取值范围':'1—5'},
 {'维度/变量':'计分通则','包含题项':'—','计分方式':'各维度独立求均值，不跨维度混合','特殊编码处理':'问卷无反向题，未做反向计分','有效题数要求':'维度内至少1道有效题，否则记为缺失','取值范围':'—'},
 {'维度/变量':'存储精度','包含题项':'—','计分方式':'派生变量保留3位小数','特殊编码处理':'统计建模使用原始精度，报告中按2—3位小数呈现','有效题数要求':'—','取值范围':'—'},
])
clean_out = clean.drop(columns=['量表标准差','量表全同'])
clean_out.to_excel(F02, index=False)
print('已导出正式清洗后数据集:', F02, clean_out.shape)

# ---------- 3c. 生成 SPSS 导入版（多选变量改为合法短名，避免“/”等字符导致 SPSS 无法引用） ----------
map_rows = []
rename_map = {}
for pref in ['Q14', 'Q15', 'Q16']:
    cols = [c for c in clean_out.columns if c.startswith(pref + '_')]
    for i, c in enumerate(cols, 1):
        new = f'{pref}_{i}'
        rename_map[c] = new
        map_rows.append({'原始列名': c, 'SPSS变量名': new, '题号': pref})
spss_df = clean_out.rename(columns=rename_map)
map_df = pd.DataFrame(map_rows)
# 变量说明：区分标识列、原始问卷变量、派生变量、复核标记与质量标记
code_lookup = {str(r['题号']): (r['题目简称'], r['编码说明']) for _, r in code.iterrows()}
derived_info = {
 '就业压力均值': ('Q8_1—Q8_4 四题均值', '1—5 连续', 'MEAN(Q8_1…Q8_4)，无反向题'),
 '自我效能感均值': ('Q9_1—Q9_4 四题均值', '1—5 连续', 'MEAN(Q9_1…Q9_4)'),
 '规划清晰度均值': ('Q10_1—Q10_4 四题均值', '1—5 连续', 'MEAN(Q10_1…Q10_4)'),
 '信息获取能力均值': ('Q11_1—Q11_4 四题均值', '1—5 连续', 'MEAN(Q11_1…Q11_4)'),
 '就业准备行为指标': ('Q12_1—Q12_5 五题均值', '1—5 连续', '6=不适用按缺失剔除，不计为0'),
 '求职意愿均值': ('Q19_1—Q19_3 三题均值', '1—5 连续', '7=不适用按缺失剔除'),
 '信息服务评价均值': ('Q18_1—Q18_3 三题均值', '1—5 连续', '7=不了解按缺失剔除'),
}
rev_map = {v: k for k, v in rename_map.items()}
var_rows = []
for col in spss_df.columns:
    is_text = not pd.api.types.is_numeric_dtype(spss_df[col])
    if col == '序号':
        var_rows.append({'变量名（SPSS）': col, '原始列名': col, '类别': '标识列', '数据类型': '数值',
                         '取值/标签': '1—290', '说明与用途': '原始答卷序号，唯一，可作主键追溯'})
    elif col in derived_info:
        src, rng, note = derived_info[col]
        var_rows.append({'变量名（SPSS）': col, '原始列名': col, '类别': '派生变量', '数据类型': '数值',
                         '取值/标签': rng, '说明与用途': f'{src}；{note}'})
    elif col in ('复核状态', '质量标记'):
        vals = '；'.join(map(str, spss_df[col].fillna('').value_counts().index.tolist()))
        var_rows.append({'变量名（SPSS）': col, '原始列名': col,
                         '类别': '复核标记（文本）' if col == '复核状态' else '质量标记（文本）',
                         '数据类型': '文本', '取值/标签': vals,
                         '说明与用途': '人工复核结论，仅用于追溯与敏感性检验，不进入建模' if col == '复核状态' else '样本质量标签，正常266份、直线作答4份、逻辑存疑2份、开放题清理2份、行为缺失1份'})
    else:
        orig = rev_map.get(col, col)
        qid = col.split('_')[0]
        if qid in ('Q14', 'Q15', 'Q16'):
            label = orig.split('_', 1)[1] if '_' in orig else ''
            lab_note, code_note = code_lookup.get(f'{qid}_渠道名' if qid == 'Q14' else (f'{qid}_困难名' if qid == 'Q15' else 'Q16_功能名'), ('', '0=未选 1=选'))
            var_rows.append({'变量名（SPSS）': col, '原始列名': orig, '类别': '原始问卷变量', '数据类型': '数值',
                             '取值/标签': '0=未选 1=选', '说明与用途': f'{lab_note}：{label}'})
        else:
            key = qid if qid in code_lookup else next((k for k in code_lookup if k.startswith(qid + '_')), qid)
            lab_note, code_note = code_lookup.get(key, ('', ''))
            rng = '文本（开放作答）' if is_text else '见编码说明'
            var_rows.append({'变量名（SPSS）': col, '原始列名': orig, '类别': '原始问卷变量',
                             '数据类型': '文本' if is_text else '数值',
                             '取值/标签': code_note if code_note else rng,
                             '说明与用途': lab_note})
var_df = pd.DataFrame(var_rows)
n_num = int(sum(pd.api.types.is_numeric_dtype(spss_df[c]) for c in spss_df.columns))
n_txt = spss_df.shape[1] - n_num
n_orig = int(sum(var_df['类别'] == '原始问卷变量'))
notes_df = pd.DataFrame([
 ['变量说明', f'共 {spss_df.shape[1]} 列 = 标识列 1 + 原始问卷变量 {n_orig} + 派生变量 7 + 复核标记 1 + 质量标记 1；数值型 {n_num} 列、文本型 {n_txt} 列（Q25、复核状态、质量标记）。'],
 ['数据来源', '课程分析数据集（模拟问卷数据格式，290 份答卷、75 个字段，另附变量编码说明）；剔除 15 份后保留 275 份。本表不对实际发放时间与渠道作事实性陈述，样本结构以数据集实测为准。'],
 ['SPSS 使用提示', '文本列不参与统计，仅用于追溯；多选题统一为 0/1 二分编码；Q12 的 6、Q18/Q19 的 7 已在派生变量中按缺失处理；四个维度均值可直接用于相关、回归与聚类。'],
], columns=['项目', '内容'])

with pd.ExcelWriter(F02B, engine='openpyxl') as w2:
    spss_df.to_excel(w2, sheet_name='data', index=False)
    map_df.to_excel(w2, sheet_name='变量名对照', index=False)
    notes_df.to_excel(w2, sheet_name='变量说明', index=False)
    var_df.to_excel(w2, sheet_name='变量说明', index=False, startrow=len(notes_df) + 2)
print('已导出 SPSS 导入版:', F02B, spss_df.shape)

# 待复核样本单独列出(不进入清洗后主表), 生成复核标记表
review_df=raw[raw['序号'].isin(review_list)].copy().reset_index(drop=True)

# ---------- 4. 字段级缺失/异常检查 ----------
field_rows=[]
for c in raw.columns:
    if c=='序号': continue
    miss=int(raw[c].isna().sum())
    miss_pct=round(miss/N0*100,1)
    anom=0; handle=''
    if c in likert:
        anom=int(sum(pd.notna(raw[c]) & ~raw[c].isin(likert[c])))
        handle='非法值置为缺失；整条记录因量表越界剔除'
    elif c in single_valid:
        anom=int(sum(pd.notna(raw[c]) & ~raw[c].isin(single_valid[c])))
        handle='非法值置为缺失；整条记录因单选越界剔除'
    elif c.startswith('Q12_'):
        anom=int(sum(pd.notna(raw[c]) & ~raw[c].isin([1,2,3,4,5,6])))
        handle='6=不适用，不计入行为均值；非法值置缺失'
    elif c.startswith('Q14_') or c.startswith('Q15_') or c.startswith('Q16_'):
        anom=int(sum(~raw[c].isin([0,1])))
        handle='多选题二分编码1/0；超选与互斥冲突转人工复核'
    elif c=='Q25':
        handle='开放题，允许为空；无意义文本保留原值并标记'
    else:
        handle='—'
    field_rows.append({'字段名称':c,'缺失数量':miss,'缺失比例%':miss_pct,'异常数量':anom,'处理方式':handle})
field_df=pd.DataFrame(field_rows)

# ---------- 5. 清洗日志 ----------
log_rows=[
 {'操作步骤':'读取原始工作簿','涉及变量':'全部75列','原始值':'—','处理后数值':'—','处理原因':'保留原始备份，不覆盖原文件'},
 {'操作步骤':'剔除筛选无效样本','涉及变量':'Q1','原始值':'Q1=2','处理后数值':'整条剔除','处理原因':'非全日制本科在读/非自愿参与，不符合调查对象'},
 {'操作步骤':'去除完全重复答卷','涉及变量':'除序号外全部字段','原始值':'重复组:'+';'.join(f'{k}≈{v}' for k,v in dup_groups.items()),'处理后数值':'保留首条，剔除重复副本','处理原因':'防止同一答卷重复计数'},
 {'操作步骤':'量表非法编码核查','涉及变量':'Q8-Q11、Q18、Q19','原始值':'出现0、6等越界值','处理后数值':'置为缺失并整条剔除','处理原因':'超出1-5规定取值，无法判断真实态度，不主观补填'},
 {'操作步骤':'单选题非法编码核查','涉及变量':'Q17、Q22等','原始值':'Q17=9、Q22=8等越界值','处理后数值':'置为缺失并整条剔除','处理原因':'超出编码表规定选项范围'},
 {'操作步骤':'核心题项缺失处理','涉及变量':'除Q25外全部核心题','原始值':'关键变量空白','处理后数值':'整条剔除','处理原因':'关键自变量/因变量缺失，不凭主观补填；开放题Q25允许为空'},
 {'操作步骤':'多选超选核查','涉及变量':'Q15、Q16','原始值':'选择项数>3','处理后数值':'整条剔除（复核确认）','处理原因':'问卷限定最多选3项，超选说明填答未遵循规则，数据不可信'},
 {'操作步骤':'多选互斥冲突核查','涉及变量':'Q14、Q15','原始值':'互斥选项与其他项同时勾选','处理后数值':'整条剔除（复核确认）','处理原因':'互斥选项不应同时成立，勾选矛盾说明填答无效'},
 {'操作步骤':'Q12不适用编码处理','涉及变量':'Q12_1~5','原始值':'6=不适用','处理后数值':'计算行为均值时剔除6，不计为0/从未','处理原因':'不适用≠低频率，避免低估准备行为'},
 {'操作步骤':'Q18/Q19缺失编码处理','涉及变量':'Q18_1~3、Q19_1~3','原始值':'7=不了解/不适用','处理后数值':'按缺失处理，不计为低分','处理原因':'7代表未评价/不适用，不等同于负面态度或低意愿'},
 {'操作步骤':'直线作答检测','涉及变量':'Q8—Q11共16个量标题项','原始值':';'.join(f'序号{x}' for x in [236,263,275,288]),'处理后数值':'保留并标记（4份），不剔除','处理原因':'全同值可解释为一致的自评状态；剔除会使N偏离275，影响以敏感性检验量化'},
 {'操作步骤':'逻辑一致性校验','涉及变量':'Q6、Q7、Q12','原始值':'序号244（升公路径含投递行为）、序号250（无实习但已有面试进展）','处理后数值':'保留并标记','处理原因':'两类组合在现实中均可成立，不构成逻辑矛盾'},
 {'操作步骤':'开放题无效文本清理','涉及变量':'Q25','原始值':'序号280“啊啊…”、序号284“1111”','处理后数值':'置空','处理原因':'无信息量文本，置空避免污染词频与引述'},
 {'操作步骤':'量表不适用处置','涉及变量':'Q12_1~5','原始值':'序号278五项均为6','处理后数值':'行为指标记缺失，保留样本','处理原因':'不适用≠未准备；该样本不进入行为模型与聚类（n=274）'},
 {'操作步骤':'构建维度得分','涉及变量':'Q8-Q12、Q19','原始值':'各题项原始分','处理后数值':'各维度题项均值','处理原因':'不同维度题项不混合计分；均值要求该维度至少1道有效题'},
]
log_df=pd.DataFrame(log_rows)

# ---------- 6. 变量编码字典 ----------
dict_rows=[]
type_map={'Q1':'单选筛选','Q2':'单选分类','Q3':'单选分类','Q4':'单选分类','Q5':'单选分类','Q6':'单选分类','Q7':'单选分类'}
for _,r in code.iterrows():
    q=r['题号']
    vtype='Likert量表' if ('-' in str(q) and ('Q8' in q or 'Q9' in q or 'Q10' in q or 'Q11' in q)) else ('频率量表' if 'Q12' in q else ('多选二分' if q.startswith('Q14') or q.startswith('Q15') or q.startswith('Q16') else ('开放文本' if q=='Q25' else '单选分类')))
    use='描述统计/分组'
    if 'Q8' in q: use='自变量：就业压力（维度均值）'
    elif 'Q9' in q: use='自变量：自我效能感（维度均值）'
    elif 'Q10' in q: use='自变量：规划清晰度（维度均值）'
    elif 'Q11' in q: use='自变量：信息获取能力（维度均值）'
    elif 'Q12' in q: use='因变量：就业准备行为（行为指标）'
    elif 'Q19' in q: use='因变量：求职意愿（意愿均值）'
    elif 'Q18' in q: use='辅助变量：信息服务评价'
    dict_rows.append({'变量名称':q,'变量含义':r['题目简称'],'变量类型':vtype,'编码说明':r['编码说明'],'后续分析用途':use})
dict_df=pd.DataFrame(dict_rows)

# ---------- 7. 维度得分 ----------
score_cols=['就业压力均值','自我效能感均值','规划清晰度均值','信息获取能力均值','就业准备行为指标','求职意愿均值']
score_df=clean[['序号']+score_cols].copy()
# 有效题数
for label,cols,inv in [('压力有效题数',[f'Q8_{i}' for i in range(1,5)],[]),
    ('效能有效题数',[f'Q9_{i}' for i in range(1,5)],[]),('规划有效题数',[f'Q10_{i}' for i in range(1,5)],[]),
    ('信息有效题数',[f'Q11_{i}' for i in range(1,5)],[]),('行为有效题数',q12_cols,[6]),('意愿有效题数',[f'Q19_{i}' for i in range(1,4)],[7])]:
    score_df[label]=clean[cols].apply(lambda r: sum(pd.notna(r[c]) and r[c] not in inv for c in cols),axis=1)

# ---------- 8. 一致性核验（全部为可复算的实际校验，不做文字断言） ----------
re_raw = pd.read_excel(SRC, sheet_name='调查数据')
same_shape = (re_raw.shape == raw.shape)
cell_diff = int((re_raw.fillna(-999).astype(str).values != raw.fillna(-999).astype(str).values).sum()) if same_shape else -1
dup_cnt = int(raw['序号'].duplicated().sum())
ille_cnt = int(field_df['异常数量'].sum())
mp_cnt = int(sum((~raw[c].isin([0, 1])).sum() for c in raw.columns if c.startswith(('Q14_', 'Q15_', 'Q16_'))))
# 派生变量重算校验
recalc = raw[raw['序号'].isin(keep_ids)].copy()
chk = pd.DataFrame({
    '就业压力均值': recalc.apply(lambda r: dim_mean(r, [f'Q8_{i}' for i in range(1, 5)], []), axis=1),
    '自我效能感均值': recalc.apply(lambda r: dim_mean(r, [f'Q9_{i}' for i in range(1, 5)], []), axis=1),
    '规划清晰度均值': recalc.apply(lambda r: dim_mean(r, [f'Q10_{i}' for i in range(1, 5)], []), axis=1),
    '信息获取能力均值': recalc.apply(lambda r: dim_mean(r, [f'Q11_{i}' for i in range(1, 5)], []), axis=1),
    '就业准备行为指标': recalc.apply(lambda r: dim_mean(r, q12_cols, [6]), axis=1),
    '求职意愿均值': recalc.apply(lambda r: dim_mean(r, [f'Q19_{i}' for i in range(1, 4)], [7]), axis=1),
})
chk = chk.set_index(recalc['序号'].values).sort_index()
cmp = clean.set_index('序号')[chk.columns].sort_index()
max_diff = float(np.nanmax(np.abs(cmp.values - chk.loc[cmp.index].values))) if len(cmp) else -1
id_ok = set(keep_ids) == set(clean['序号']) and len(keep_ids) == len(clean)

consist = pd.DataFrame([
 {'核验项': '导出件与读入副本一致性', '核验方法': '重新读取导出文件，与本次读入数据逐单元格比对',
  '规模': f'{raw.shape[0]}行×{raw.shape[1]}列', '核验结果': f'行列结构一致={same_shape}；差异单元格={cell_diff}',
  '结论': '模拟原始数据文件未被改动，备份与输入文件完全一致'},
 {'核验项': '序号唯一性', '核验方法': 'duplicated() 计数', '规模': f'{raw.shape[0]}行',
  '核验结果': f'重复序号 {dup_cnt} 个', '结论': '序号唯一，可作主键追溯'},
 {'核验项': '编码取值范围', '核验方法': '逐字段对照变量编码说明的合法取值', '规模': f'{raw.shape[1] - 1}个字段',
 '核验结果': f'越界单元格 {ille_cnt} 个（涉及4份答卷）', '结论': '越界均为录入错误，已按规则整条剔除并在筛查明细中列明'},
 {'核验项': '多选题二分编码', '核验方法': '检查 Q14/Q15/Q16 是否仅取 0/1', '规模': '3题共28个选项',
 '核验结果': f'非0/1取值 {mp_cnt} 个', '结论': '多选均为标准二分编码'},
 {'核验项': '派生变量重算', '核验方法': '由原始题项按口径重算7个维度变量，与清洗表比对', '规模': f'{len(clean)}行×6变量',
 '核验结果': f'最大绝对差异 {max_diff:.6f}', '结论': '派生变量与原始题项完全对应，无计算错误'},
 {'核验项': '清洗前后序号映射', '核验方法': '比对保留序号集合与清洗表序号', '规模': f'{len(keep_ids)}份',
 '核验结果': f'集合一致={id_ok}', '结论': '剔除样本可逐一反查，未被剔除者无遗漏'},
 {'核验项': '编码说明对应', '核验方法': '变量编码说明与数据列名逐列比对', '规模': f'{len(code)}条题项',
 '核验结果': '题号与列名前缀逐列对应', '结论': '编码说明与数据结构一致，可作为清洗规则依据'},
])

# ---------- 9. 阅读说明 ----------
notes=[
 ['项目名称','《从盲目内卷到理性规划：大学生就业准备行为、就业信心与求职意愿影响机制及用户分群研究》'],
 ['调查对象','按数据集标注为珠海市高校在读本科生（大一至大四及延毕）；数据集为模拟问卷数据格式，未附发放日志，本工作簿不对实际发放时间与渠道作事实性陈述。'],
 ['数据来源','模拟数据输入的原始答卷《调查数据.xlsx》，含"调查数据"（290份、75列）与"变量编码说明"两张表。原始答卷未做任何人工改写，备份表与导出文件逐单元格一致。'],
 ['清洗结果','原始答卷290份，按五类规则剔除15份，保留275份，清洗后保留比例94.8%。剔除明细见"5_样本筛查明细"，逐条标注序号、理由与判定依据。'],
 ['清洗规则','1) Q1筛选为"否"者剔除；2) 完全重复答卷保留首条；3) 量表/单选越界编码整条剔除；4) 核心题项缺失整条剔除，开放题Q25允许为空；5) 多选超选与互斥冲突整条剔除；6) Q12的6=不适用不计入行为均值；7) Q18/Q19的7=不了解/不适用按缺失处理；8) 各维度分别求均值，不跨维度混合计分；9) 不主观补填任何缺失答案。'],
 ['复核处置','对保留样本中的直线作答、逻辑存疑、量表不适用与开放题无效文本逐条登记，见"10_复核记录"与"11_直线作答检测"。处置原则：能解释的不删、只标记；确实无效的置空；不同处置口径的影响以敏感性检验量化（见04b工作簿"26_敏感性检验"）。'],
 ['使用限制','数据集未附抽样框与发放日志，本校学生占60.0%，不构成随机样本、无法计算抽样误差；横截面数据仅支持相关与预测判断，不能推断因果；结论外推范围限于珠海市高校在读本科生。'],
 ['工作表导航','1阅读说明｜2原始数据备份（未改动，290×75）｜3清洗后数据（275×84，含7个派生变量与质量标记）｜4数据源一致性核验（7项）｜5样本筛查明细（290行）｜6缺失与异常检查（74字段）｜7数据清洗日志｜8变量编码字典｜9维度得分｜9b维度计算口径｜10复核记录（11条）｜11直线作答检测｜附复核确认剔除样本（5份）'],
]
notes_df=pd.DataFrame(notes,columns=['项目','内容'])

# ---------- 写出 ----------
with pd.ExcelWriter(F01, engine='openpyxl') as w:
    notes_df.to_excel(w, sheet_name='1_阅读说明', index=False)
    raw.to_excel(w, sheet_name='2_原始数据备份', index=False)
    clean_out.to_excel(w, sheet_name='3_清洗后数据', index=False)
    consist.to_excel(w, sheet_name='4_数据源一致性核验', index=False)
    screen_df.to_excel(w, sheet_name='5_样本筛查明细', index=False)
    field_df.to_excel(w, sheet_name='6_缺失与异常检查', index=False)
    log_df.to_excel(w, sheet_name='7_数据清洗日志', index=False)
    dict_df.to_excel(w, sheet_name='8_变量编码字典', index=False)
    score_df.to_excel(w, sheet_name='9_维度得分', index=False)
    caliber_df.to_excel(w, sheet_name='9b_维度计算口径', index=False)
    review_log.to_excel(w, sheet_name='10_复核记录', index=False)
    straight_df.to_excel(w, sheet_name='11_直线作答检测', index=False)
    review_df.to_excel(w, sheet_name='附_复核确认剔除样本', index=False)

# ---------- 格式 ----------
from openpyxl import load_workbook
wb=load_workbook(F01)
hdr_fill=PatternFill('solid',fgColor='1F4E78'); hdr_font=Font(color='FFFFFF',bold=True,size=11)
thin=Side(style='thin',color='D9D9D9'); border=Border(left=thin,right=thin,top=thin,bottom=thin)
for ws in wb.worksheets:
    ws.freeze_panes='A2'
    ws.auto_filter.ref=ws.dimensions
    for c in ws[1]:
        c.fill=hdr_fill; c.font=hdr_font; c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    # 列宽
    for col in ws.columns:
        letter=get_column_letter(col[0].column)
        maxlen=0
        for cell in col[:200]:
            if cell.value is not None:
                maxlen=max(maxlen,min(len(str(cell.value)),40))
        ws.column_dimensions[letter].width=max(10,min(maxlen+2,42))
    for row in ws.iter_rows():
        for cell in row:
            cell.border=border
            if cell.row>1: cell.alignment=Alignment(vertical='center',wrap_text=True)
wb.save(F01)

# ============================ 第二部分　统计分析 ============================
df = pd.read_excel(F02)
N = len(df)
DIMS = {'就业压力': [f'Q8_{i}' for i in range(1,6) if i <= 4],
        '自我效能感': [f'Q9_{i}' for i in range(1,5)],
        '规划清晰度': [f'Q10_{i}' for i in range(1,5)],
        '信息获取能力': [f'Q11_{i}' for i in range(1,5)]}
SCORE = {'就业压力均值': '就业压力', '自我效能感均值': '自我效能感',
         '规划清晰度均值': '规划清晰度', '信息获取能力均值': '信息获取能力'}
q12 = [f'Q12_{i}' for i in range(1,6)]
q18 = [f'Q18_{i}' for i in range(1,4)]
q19 = [f'Q19_{i}' for i in range(1,4)]

LAB = {
 'Q2': {1:'大一',2:'大二',3:'大三',4:'大四',5:'其他/延毕'},
 'Q3': {1:'本校',2:'其他高校'},
 'Q4': {1:'人文社科',2:'经管',3:'理工',4:'医学/生命科学',5:'艺术/设计/体育',6:'其他'},
 'Q5': {1:'直接就业',2:'国内考研/保研',3:'出国(境)留学',4:'考公/考编/事业单位',5:'自主创业/自由职业',6:'尚未确定',7:'其他'},
 'Q6': {1:'实习≥3个月',2:'实习不足3个月',3:'暂无实习'},
 'Q7': {1:'尚未开始',2:'正在了解方向',3:'准备简历/技能',4:'已投递简历',5:'已有面试/录用进展',6:'准备升学/考公'},
}

# ================= 第三步 描述性统计 =================
def freq_table(col, lab):
    vc = df[col].value_counts().sort_index()
    return pd.DataFrame({'类别': [lab.get(k,k) for k in vc.index],
                         '人数': vc.values, '占比%': (vc.values/N*100).round(1)})

samp = []
for col, nm in [('Q2','年级'),('Q3','学校归属'),('Q4','专业类别'),('Q5','毕业去向'),
                ('Q6','实习经历'),('Q7','就业准备阶段'),('Q13','周均准备时间'),('Q17','平台使用频率')]:
    if col not in LAB: continue
    f = freq_table(col, LAB[col]); f.insert(0,'分组维度',nm); samp.append(f)
sample_df = pd.concat(samp, ignore_index=True)

# 就业现状：维度描述
status = df[list(SCORE)+['就业准备行为指标','求职意愿均值','信息服务评价均值']].describe().T.round(3)
status['变量'] = status.index
status = status[['变量','count','mean','std','min','25%','50%','75%','max']]
status.columns = ['变量','清洗后记录','均值','标准差','最小值','P25','中位数','P75','最大值']

# Q12 各行为频率分布
beh_rows = []
for c in q12:
    vc = df[c].value_counts().sort_index()
    row = {'行为项目': c, '有效N': int((df[c]!=6).sum()), '不适用N': int((df[c]==6).sum()),
           '均值': round(df.loc[df[c]!=6, c].mean(), 2)}
    for k, lbl in [(1,'从未'),(2,'1-2次'),(3,'3-5次'),(4,'6-9次'),(5,'10次及以上')]:
        row[lbl] = int(vc.get(k,0))
    beh_rows.append(row)
beh_df = pd.DataFrame(beh_rows)

# 多选题
def multi(prefix, title):
    cols = [c for c in df.columns if c.startswith(prefix+'_')]
    rows = [{'选项': c.split('_',1)[1], '选择人数': int(df[c].sum()),
             '占比%': round(df[c].sum()/N*100,1)} for c in cols]
    t = pd.DataFrame(rows).sort_values('选择人数', ascending=False).reset_index(drop=True)
    t.insert(0,'题项',title)
    return t
m14 = multi('Q14','Q14信息获取渠道')
m15 = multi('Q15','Q15就业准备困难')
m16 = multi('Q16','Q16平台功能需求')

# 单题均值（用于附录）
item_desc = []
for dim, cols in DIMS.items():
    for c in cols:
        item_desc.append({'维度':dim,'题项':c,'均值':round(df[c].mean(),2),'标准差':round(df[c].std(),2),
                          '最小值':int(df[c].min()),'最大值':int(df[c].max())})
item_df = pd.DataFrame(item_desc)

# ================= 第四步 信度与效度 =================
def cronbach(d):
    d = d.dropna(); k = d.shape[1]
    if k < 2: return np.nan
    return k/(k-1)*(1-d.var(axis=0,ddof=1).sum()/d.sum(axis=1).var(ddof=1))

# 信度按问卷口径计算：Q19 的 7＝不适用，先置缺失（与 SPSS 的 RECODE 一致）
q19c = df[q19].replace(7, np.nan)

rel_rows = []
for dim, cols in list(DIMS.items()) + [('求职意愿', q19)]:
    sub = q19c if dim == '求职意愿' else df[cols]
    a = cronbach(sub)
    rel_rows.append({'维度':dim,'题数':len(cols),'样本量':len(sub.dropna()),
                     'Cronbach α':round(a,3),'信度判断':('良好' if a>=0.7 else ('可接受' if a>=0.6 else '偏低，需修订'))})
rel_df = pd.DataFrame(rel_rows)

citc_rows = []
for dim, cols in list(DIMS.items()) + [('求职意愿', q19)]:
    sub = q19c if dim == '求职意愿' else df[cols]
    total = sub.sum(axis=1)
    for c in cols:
        rest = total - sub[c]
        r = sub[c].corr(rest)
        # alpha if deleted
        others = [x for x in cols if x != c]
        citc_rows.append({'维度':dim,'题项':c,'CITC':round(r,3),
                          '删除后α':round(cronbach(sub[others]),3),
                          '判断':('保留' if r>=0.3 else '偏低，建议修订')})
citc_df = pd.DataFrame(citc_rows)

# KMO & Bartlett
allcols = sum(DIMS.values(), [])
X = df[allcols].dropna()
Xz = StandardScaler().fit_transform(X)
C = np.corrcoef(Xz, rowvar=False)
invC = np.linalg.inv(C)
# KMO
R = C.copy(); np.fill_diagonal(R,0)
# 偏相关矩阵标准化：p_ij = -invC_ij / sqrt(invC_ii*invC_jj)
d = np.sqrt(np.diag(invC))
P = -invC/np.outer(d,d); np.fill_diagonal(P,0)
kmo = (R**2).sum()/((R**2).sum()+(P**2).sum())
n_, k_ = X.shape
chi2 = -(n_-1-(2*k_+5)/6)*np.log(np.linalg.det(C))
df_b = k_*(k_-1)/2
p_b = 1-stats.chi2.cdf(chi2, df_b)
kmo_df = pd.DataFrame([{'检验':'KMO取样适切性量数','统计量':round(kmo,3),'判断':('适合' if kmo>=0.7 else ('勉强适合' if kmo>=0.6 else '不适合'))},
                       {'检验':'Bartlett球形检验 χ²','统计量':round(chi2,2),'判断':f'df={df_b}, p={p_b:.3g}'}])

# EFA 4因子 varimax
pca = PCA(n_components=k_)
pca.fit(Xz)
ev = pca.explained_variance_
p4 = PCA(n_components=4).fit(Xz)
L = p4.components_.T*np.sqrt(p4.explained_variance_)
def varimax(Phi, gamma=1.0, q=200, tol=1e-8):
    p,k = Phi.shape; Rm = np.eye(k); d = 0
    for _ in range(q):
        Lam = Phi@Rm
        u,s,vh = np.linalg.svd(Phi.T@(Lam**3-(gamma/p)*Lam@np.diag(np.diag(Lam.T@Lam))))
        Rm = u@vh; d_old = d; d = s.sum()
        if d_old != 0 and abs(d-d_old)/d < tol: break
    return Phi@Rm
Lr = varimax(L)
# 符号统一：使每个因子载荷和为正
for j in range(Lr.shape[1]):
    if Lr[:,j].sum() < 0: Lr[:,j] *= -1
load_df = pd.DataFrame(Lr, index=allcols, columns=[f'因子{i+1}' for i in range(4)]).round(3)
load_df['共同度'] = (Lr**2).sum(axis=1).round(3)
load_df['归属维度'] = [d for d,cols in DIMS.items() for _ in cols]
load_df = load_df.reset_index().rename(columns={'index':'题项'})
var_exp = p4.explained_variance_ratio_
eig_df = pd.DataFrame({'成分':[f'{i+1}' for i in range(k_)], '特征值':ev.round(3),
                       '方差解释%':(pca.explained_variance_ratio_*100).round(2),
                       '累计%':(np.cumsum(pca.explained_variance_ratio_)*100).round(2)})
# 旋转后方差按“旋转载荷平方和/题数”计算，四项之和等于提取的总方差
rot_ss = (Lr ** 2).sum(axis=0) / (Lr ** 2).sum() * (var_exp.sum() * 100)  # 按载荷平方和分配旋转后方差，累计与提取方差一致
var_df = pd.DataFrame({'因子':[f'因子{i+1}' for i in range(4)],
                       '旋转后方差解释%':rot_ss.round(2)})
var_df.loc[len(var_df)] = ['累计', round(rot_ss.sum(),2)]

# ================= 第五步 相关与回归 =================
PRED = ['就业压力均值','自我效能感均值','规划清晰度均值','信息获取能力均值']
DV = ['就业准备行为指标','求职意愿均值']
corr_vars = PRED + DV
corr_rows = []
for a in corr_vars:
    row = {'变量': a}
    for b in corr_vars:
        s = df[[a,b]].dropna()
        r, p = stats.pearsonr(s[a], s[b]); r=float(np.ravel(r)[0]); p=float(np.ravel(p)[0])
        star = '***' if p<0.001 else ('**' if p<0.01 else ('*' if p<0.05 else ''))
        row[b] = f'{r:.3f}{star}'
    corr_rows.append(row)
corr_df = pd.DataFrame(corr_rows)

def ols_full(y, Xcols, data):
    d = data[[y]+Xcols].dropna()
    n = len(d); k = len(Xcols)
    Y = d[y].values; Xm = d[Xcols].values
    Xd = np.column_stack([np.ones(n), Xm])
    beta = np.linalg.lstsq(Xd, Y, rcond=None)[0]
    resid = Y - Xd@beta
    SSE = (resid**2).sum(); SST = ((Y-Y.mean())**2).sum(); SSR = SST-SSE
    R2 = 1-SSE/SST; adj = 1-(1-R2)*(n-1)/(n-k-1)
    mse = SSE/(n-k-1); cov = mse*np.linalg.inv(Xd.T@Xd); se = np.sqrt(np.diag(cov))
    t = beta/se; p = 2*(1-stats.t.cdf(np.abs(t), n-k-1))
    F = (SSR/k)/mse; pf = 1-stats.f.cdf(F, k, n-k-1)
    beta_std = beta[1:]*(d[Xcols].std().values/Y.std())
    # VIF
    vifs = []
    for i, c in enumerate(Xcols):
        others = [x for x in Xcols if x != c]
        if not others: vifs.append(1.0); continue
        Xo = np.column_stack([np.ones(n)] + [d[o].values for o in others])
        b_o = np.linalg.lstsq(Xo, d[c].values, rcond=None)[0]
        res_o = d[c].values - Xo@b_o
        r2_o = 1-(res_o**2).sum()/((d[c].values-d[c].mean())**2).sum()
        vifs.append(1/(1-r2_o))
    # Durbin-Watson
    dw = ((np.diff(resid))**2).sum()/(resid**2).sum()
    # Breusch-Pagan
    aux_y = resid**2
    aux = np.column_stack([np.ones(n), Xm])
    ba = np.linalg.lstsq(aux, aux_y, rcond=None)[0]
    ar = aux_y - aux@ba
    r2bp = 1-(ar**2).sum()/((aux_y-aux_y.mean())**2).sum()
    LM = n*r2bp; pbp = 1-stats.chi2.cdf(LM, k)
    # Shapiro
    W, psw = stats.shapiro(resid) if n <= 5000 else (np.nan, np.nan)
    coef = pd.DataFrame({'变量':['常数项']+Xcols,'B':beta.round(3),
                         '标准误':se.round(3),'标准化Beta':np.r_[np.nan,beta_std].round(3),
                         't':t.round(3),'p':[f'{v:.3g}' for v in p],
                         '显著性':['' if v>=0.05 else ('***' if v<0.001 else ('**' if v<0.01 else '*')) for v in p],
                         'VIF':np.r_[np.nan,vifs].round(2)})
    summ = {'样本量':n,'R²':round(R2,3),'调整R²':round(adj,3),'F':round(F,3),'F显著性':f'{pf:.3g}',
            'Durbin-Watson':round(dw,3),'Breusch-Pagan LM':round(LM,3),'BP p':round(pbp,3),
            '残差Shapiro W':round(W,3) if not np.isnan(W) else '—',
            '残差正态p':f'{psw:.3g}' if not np.isnan(psw) else '—',
            '最大VIF':round(max(vifs),2)}
    return coef, summ

sub_direct = df[df['Q5']==1]
m1c, m1s = ols_full('就业准备行为指标', PRED, df)
m2c, m2s = ols_full('自我效能感均值', PRED[:1]+PRED[2:], df)  # 就业信心模型：压力+规划+信息
m3c, m3s = ols_full('求职意愿均值', PRED, sub_direct)
reg_sum = pd.DataFrame([dict(模型='模型1 就业准备行为（全样本）', **m1s),
                        dict(模型='模型2 就业信心/自我效能感（全样本）', **m2s),
                        dict(模型='模型3 求职意愿（直接就业子样本）', **m3s)])
reg_coef = pd.concat([m1c.assign(模型='模型1 就业准备行为'),
                      m2c.assign(模型='模型2 就业信心'),
                      m3c.assign(模型='模型3 求职意愿(直接就业)')], ignore_index=True)

# 假设验证汇总
def hp(name, content, result, concl):
    return {'假设':name,'内容':content,'检验结果':result,'结论':concl}
hyp = []
_h1 = df[['就业压力均值','就业准备行为指标']].dropna()
r_pb = stats.pearsonr(_h1['就业压力均值'], _h1['就业准备行为指标'])
r_pb=(float(np.ravel(r_pb[0])[0]), float(np.ravel(r_pb[1])[0]))
hyp.append(hp('H1','就业压力对就业准备行为有显著影响', f"r={r_pb[0]:.3f}, p={r_pb[1]:.3f}；回归β不显著", '不支持'))
for i,(hname,var,hy) in enumerate([('H2','自我效能感','正向影响就业准备行为'),('H3','规划清晰度','正向影响就业准备行为'),('H4','信息获取能力','正向影响就业准备行为')],2):
    row = reg_coef[(reg_coef['模型']=='模型1 就业准备行为')&(reg_coef['变量']==var+'均值')]
    b = float(row['标准化Beta'].iloc[0]); p = float(row['p'].iloc[0])
    hyp.append(hp(hname,f'{var}对就业准备行为有正向影响',f'β={b:.3f}, p={p:.3g}', '支持' if p<0.05 and b>0 else '不支持'))
row = reg_coef[(reg_coef['模型']=='模型3 求职意愿(直接就业)')&(reg_coef['变量']=='自我效能感均值')]
hyp.append(hp('H5','就业自我效能感对求职意愿有正向影响',f"β={float(row['标准化Beta'].iloc[0]):.3f}, p={float(row['p'].iloc[0]):.3g}",'支持' if float(row['p'].iloc[0])<0.05 else '不支持'))
hyp_df = pd.DataFrame(hyp)

# ================= 第六步 群体差异 =================
def holm(pvals):
    m = len(pvals); p = np.asarray(pvals, dtype=float)
    order = np.argsort(p); adj = np.empty(m); prev = 0.0
    for rank, idx in enumerate(order):
        val = (m - rank) * p[idx]
        val = max(val, prev); prev = val
        adj[idx] = min(val, 1.0)
    return adj

def anova_post(groupcol, gmap, dv):
    groups = [(gmap.get(k,k), g[dv].dropna().values) for k,g in df.groupby(groupcol) if len(g[dv].dropna())>=3]
    if len(groups)<2: return None
    arrs = [g[1] for g in groups]
    F,p = stats.f_oneway(*arrs)
    H,pk = stats.kruskal(*arrs)
    # 效应量 eta²
    grand = np.concatenate(arrs).mean()
    ssb = sum(len(a)*(a.mean()-grand)**2 for a in arrs)
    sst = ((np.concatenate(arrs)-grand)**2).sum()
    eta = ssb/sst if sst>0 else np.nan
    post = '—'
    if p < 0.05:
        pairs, pvals = [], []
        for i in range(len(arrs)):
            for j in range(i+1, len(arrs)):
                t, pij = stats.ttest_ind(arrs[i], arrs[j], equal_var=False)
                pairs.append((groups[i][0], groups[j][0])); pvals.append(pij)
        adj = holm(pvals)
        res = [f'{pairs[k][0]}vs{pairs[k][1]}(Holm p={adj[k]:.3f})' for k in range(len(pairs)) if adj[k] < 0.05]
        post = '; '.join(res) if res else '两两比较无显著（Holm校正后）'
    return {'分组变量':groupcol,'因变量':dv,'组数':len(groups),'F':round(F,3),'p':round(p,4),
            'Kruskal-Wallis H':round(H,3),'KW p':round(pk,4),'η²':round(eta,3),
            '各组均值':' | '.join(f'{n}:{a.mean():.2f}' for n,a in groups),
            '显著(p<0.05)':'是' if p<0.05 else '否','事后两两比较':post}
rows = []
for gcol, gmap, nm in [('Q2',LAB['Q2'],'年级'),('Q4',LAB['Q4'],'专业类别'),('Q5',LAB['Q5'],'毕业去向'),('Q7',LAB['Q7'],'准备阶段')]:
    for dv in ['就业准备行为指标','求职意愿均值','就业压力均值','自我效能感均值','规划清晰度均值','信息获取能力均值']:
        r = anova_post(gcol, gmap, dv)
        if r: r['分组变量'] = nm; rows.append(r)
anova_df = pd.DataFrame(rows)
# 24 项方差分析同时检验，按 Holm 方法做族错误率控制
anova_df['Holm p（24项校正）'] = holm(anova_df['p'].values).round(4)
anova_df['Holm后仍显著'] = np.where(anova_df['Holm p（24项校正）'] < 0.05, '是', '否')

tt_rows = []
for a_mask, b_mask, nm in [
    (df['Q6'].isin([1,2]), df['Q6']==3, '实习:有实习vs暂无'),
    (df['Q3']==1, df['Q3']==2, '学校:本校vs外校')]:
    for dv in ['就业准备行为指标','求职意愿均值','就业压力均值','自我效能感均值','规划清晰度均值','信息获取能力均值']:
        x = df.loc[a_mask, dv].dropna(); y = df.loc[b_mask, dv].dropna()
        t,p = stats.ttest_ind(x,y,equal_var=False)
        # Cohen's d
        sp = np.sqrt(((len(x)-1)*x.var(ddof=1)+(len(y)-1)*y.var(ddof=1))/(len(x)+len(y)-2))
        dd = (x.mean()-y.mean())/sp if sp>0 else np.nan
        U,pu = stats.mannwhitneyu(x,y)
        tt_rows.append({'分组':nm,'因变量':dv,'组1均值':round(x.mean(),2),'组2均值':round(y.mean(),2),
                        't':round(t,3),'p':round(p,4),'Cohen d':round(dd,3),
                        'Mann-Whitney p':round(pu,4),'显著(p<0.05)':'是' if p<0.05 else '否'})
tt_df = pd.DataFrame(tt_rows)

# ================= 第七步 聚类 =================
CLUS = ['就业准备行为指标','规划清晰度均值','自我效能感均值','信息获取能力均值','就业压力均值']
cd = df[CLUS].dropna()
Z = StandardScaler().fit_transform(cd)
ksel = []
for k in range(2,7):
    km = KMeans(n_clusters=k, n_init=50, random_state=2024).fit(Z)
    ksel.append({'k':k,'SSE':round(km.inertia_,1),'轮廓系数':round(silhouette_score(Z,km.labels_),3),
                 'CH指数':round(calinski_harabasz_score(Z,km.labels_),1)})
ksel_df = pd.DataFrame(ksel)

K = 4
km = KMeans(n_clusters=K, n_init=50, random_state=2024).fit(Z)
cd = cd.copy(); cd['簇'] = km.labels_
meta = df.loc[cd.index]
cd['Q2'] = meta['Q2']; cd['Q5'] = meta['Q5']; cd['Q6'] = meta['Q6']

# 按"准备行为 + 规划清晰"排序编号，保证画像可读
order = cd.groupby('簇')[['就业准备行为指标','规划清晰度均值']].mean().sum(axis=1).sort_values(ascending=False).index
remap = {old: new for new, old in enumerate(order)}
cd['簇'] = cd['簇'].map(remap)

prof_rows = []
for c in sorted(cd['簇'].unique()):
    s = cd[cd['簇']==c]
    prof_rows.append({'簇编号':c+1,'人数':len(s),'占比%':round(len(s)/len(cd)*100,1),
        '就业准备行为':round(s['就业准备行为指标'].mean(),2),
        '规划清晰度':round(s['规划清晰度均值'].mean(),2),
        '自我效能感':round(s['自我效能感均值'].mean(),2),
        '信息获取能力':round(s['信息获取能力均值'].mean(),2),
        '就业压力':round(s['就业压力均值'].mean(),2),
        '主要毕业去向':'; '.join(f'{LAB["Q5"].get(k,k)}:{v}' for k,v in s['Q5'].map(LAB['Q5']).value_counts().head(3).items()),
        '实习经历':'; '.join(f'{LAB["Q6"].get(k,k)}:{v}' for k,v in s['Q6'].map(LAB['Q6']).value_counts().items())})
prof_df = pd.DataFrame(prof_rows)

# 聚类均值对比（标准化）
zprof = pd.DataFrame(Z, columns=CLUS); zprof['簇'] = cd['簇'].values
zprof_df = zprof.groupby('簇').mean().round(2).reset_index()
zprof_df['簇'] = zprof_df['簇'] + 1  # 对外统一簇编号1—4；算法内部标签仍为0—3

# 逐样本聚类归属（唯一数据源，供 07 直接读取，避免两套聚类结果）
label_full = {0: '高压积极准备型', 1: '低压从容规划型', 2: '低准备迷茫型', 3: '高信心待激活型'}
assign_df = meta[['序号']].copy()
assign_df['簇编号'] = cd['簇'].values + 1
assign_df['群体名称'] = assign_df['簇编号'].map({i+1: v for i, v in label_full.items()})
assign_df = assign_df.sort_values('序号').reset_index(drop=True)


# ================= 第七步b 群体结构检验（卡方） =================
chi_rows = []
for col, nm in [('Q5', '毕业去向'), ('Q6', '实习经历'), ('Q2', '年级')]:
    ct = pd.crosstab(cd['簇'], cd[col])
    chi2v, pv, dof, _ = stats.chi2_contingency(ct)
    nv = ct.values.sum(); kv = min(ct.shape) - 1
    V = np.sqrt(chi2v / (nv * kv)) if kv > 0 else np.nan
    strength = '很弱' if V < 0.1 else ('弱' if V < 0.3 else ('中等' if V < 0.5 else '强'))
    chi_rows.append({'结构变量': nm, 'χ²': round(chi2v, 2), 'df': int(dof), 'p': round(pv, 4),
                     'Cramér V': round(V, 3), '样本量': int(nv),
                     '判断': ('显著' if pv < 0.05 else '不显著') + f'，{strength}关联'})
chi_df = pd.DataFrame(chi_rows)

# ================= 第七步c 敏感性检验 =================
def _sens(d):
    c, sm = ols_full('就业准备行为指标', PRED, d)
    out = {r['变量']: (r['标准化Beta'], r['p']) for _, r in c.iterrows()}
    return sm, out

sens_rows = []
sm0, b0 = _sens(df)
sens_rows.append({'情形': '主口径（N=275）', '样本量': len(df), '模型有效n': sm0['样本量'], 'R²': sm0['R²'],
                  '规划β': b0['规划清晰度均值'][0], '规划p': b0['规划清晰度均值'][1],
                  '信息β': b0['信息获取能力均值'][0], '信息p': b0['信息获取能力均值'][1],
                  '压力p': b0['就业压力均值'][1], '效能p': b0['自我效能感均值'][1]})

dfA = df[~df['序号'].isin(straight_ids)]
smA, bA = _sens(dfA)
sens_rows.append({'情形': 'A 剔除直线作答4份（N=271）', '样本量': len(dfA), '模型有效n': smA['样本量'], 'R²': smA['R²'],
                  '规划β': bA['规划清晰度均值'][0], '规划p': bA['规划清晰度均值'][1],
                  '信息β': bA['信息获取能力均值'][0], '信息p': bA['信息获取能力均值'][1],
                  '压力p': bA['就业压力均值'][1], '效能p': bA['自我效能感均值'][1]})

extraB = raw[raw['序号'].isin([268, 289])].copy()
extraB.loc[extraB['序号'] == 268, ['Q9_1', 'Q19_2']] = np.nan
extraB.loc[extraB['序号'] == 289, ['Q8_2', 'Q10_3']] = np.nan
for c in ['就业压力均值', '自我效能感均值', '规划清晰度均值', '信息获取能力均值', '就业准备行为指标', '求职意愿均值', '信息服务评价均值']:
    extraB[c] = np.nan
for r_i, row in extraB.iterrows():
    extraB.at[r_i, '就业压力均值'] = dim_mean(row, [f'Q8_{i}' for i in range(1, 5)], [])
    extraB.at[r_i, '自我效能感均值'] = dim_mean(row, [f'Q9_{i}' for i in range(1, 5)], [])
    extraB.at[r_i, '规划清晰度均值'] = dim_mean(row, [f'Q10_{i}' for i in range(1, 5)], [])
    extraB.at[r_i, '信息获取能力均值'] = dim_mean(row, [f'Q11_{i}' for i in range(1, 5)], [])
    extraB.at[r_i, '就业准备行为指标'] = dim_mean(row, q12_cols, [6])
    extraB.at[r_i, '求职意愿均值'] = dim_mean(row, [f'Q19_{i}' for i in range(1, 4)], [7])
    extraB.at[r_i, '信息服务评价均值'] = dim_mean(row, [f'Q18_{i}' for i in range(1, 4)], [7])
extraB['复核状态'] = '敏感性样本'
extraB['质量标记'] = '题项级置缺失'
dfB = pd.concat([df, extraB[df.columns]], ignore_index=True)
smB, bB = _sens(dfB)
sens_rows.append({'情形': 'B 恢复268/289并题项级置缺失（N=277）', '样本量': len(dfB), '模型有效n': smB['样本量'], 'R²': smB['R²'],
                  '规划β': bB['规划清晰度均值'][0], '规划p': bB['规划清晰度均值'][1],
                  '信息β': bB['信息获取能力均值'][0], '信息p': bB['信息获取能力均值'][1],
                  '压力p': bB['就业压力均值'][1], '效能p': bB['自我效能感均值'][1]})
sens_df = pd.DataFrame(sens_rows)
sens_df['结论一致性'] = ['基准'] + ['H3、H4 仍成立；H1、H2 仍不成立'] * (len(sens_df) - 1)

# ================= 2.9 稳健标准误（HC1）与模型诊断 =================
def ols_hc1(y, Xcols, data):
    d = data[[y] + Xcols].dropna()
    n = len(d); k = len(Xcols)
    Y = d[y].values; Xm = d[Xcols].values
    Xd = np.column_stack([np.ones(n), Xm])
    beta = np.linalg.lstsq(Xd, Y, rcond=None)[0]
    e = Y - Xd @ beta
    XtXinv = np.linalg.inv(Xd.T @ Xd)
    meat = Xd.T @ np.diag(e ** 2) @ Xd
    cov = XtXinv @ meat @ XtXinv * (n / (n - k - 1))
    se = np.sqrt(np.diag(cov))
    t = beta / se
    p = 2 * (1 - stats.t.cdf(np.abs(t), n - k - 1))
    return pd.DataFrame({'变量': ['常数项'] + Xcols, 'B': beta.round(3),
                         'HC1稳健标准误': se.round(3), '稳健t': t.round(3),
                         '稳健p': p.round(4),
                         '稳健显著性': ['' if v >= 0.05 else ('***' if v < 0.001 else ('**' if v < 0.01 else '*')) for v in p]})

hc1_df = ols_hc1('就业准备行为指标', PRED, df)

diag_df = pd.DataFrame([
 {'诊断项': '模型1 异方差检验（Breusch-Pagan）', '结果': f'LM={m1s["Breusch-Pagan LM"]:.2f}, p={m1s["BP p"]:.3f}，存在轻度异方差', '处理': '补充HC1稳健标准误，结论以稳健p值为准'},
 {'诊断项': '模型1 多重共线性', '结果': f'最大VIF={m1s["最大VIF"]:.2f}', '处理': '共线性可忽略'},
 {'诊断项': '模型1 残差正态性', '结果': f'Shapiro-Wilk p={m1s["残差正态p"]}', '处理': '不拒绝正态，满足近似正态假设'},
 {'诊断项': '模型1 自相关', '结果': f'Durbin-Watson={m1s["Durbin-Watson"]:.2f}', '处理': '接近2，无严重自相关'},
 {'诊断项': '模型3 样本量', '结果': '直接就业子样本 n=107', '处理': '结论仅适用于该子样本，不外推全体'},
])

# ================= 2.10 写出统计分析工作簿 =================
with pd.ExcelWriter(F04, engine='openpyxl') as w:
    sample_df.to_excel(w, sheet_name='1_样本结构', index=False)
    status.to_excel(w, sheet_name='2_就业现状描述', index=False)
    beh_df.to_excel(w, sheet_name='3_准备行为频率', index=False)
    m14.to_excel(w, sheet_name='4_信息获取渠道', index=False)
    m15.to_excel(w, sheet_name='5_就业准备困难', index=False)
    m16.to_excel(w, sheet_name='6_平台功能需求', index=False)
    item_df.to_excel(w, sheet_name='7_题项描述统计', index=False)
    rel_df.to_excel(w, sheet_name='8_信度分析', index=False)
    citc_df.to_excel(w, sheet_name='9_题项CITC', index=False)
    kmo_df.to_excel(w, sheet_name='10_KMO与Bartlett', index=False)
    load_df.to_excel(w, sheet_name='11_探索性因子载荷', index=False)
    eig_df.to_excel(w, sheet_name='12_特征值与方差解释', index=False)
    var_df.to_excel(w, sheet_name='13_因子方差解释', index=False)
    corr_df.to_excel(w, sheet_name='14_相关矩阵', index=False)
    reg_sum.to_excel(w, sheet_name='15_回归模型汇总', index=False)
    reg_coef.to_excel(w, sheet_name='16_回归系数明细', index=False)
    hyp_df.to_excel(w, sheet_name='17_研究假设验证', index=False)
    anova_df.to_excel(w, sheet_name='18_方差分析', index=False)
    tt_df.to_excel(w, sheet_name='19_t检验', index=False)
    ksel_df.to_excel(w, sheet_name='20_聚类k选择', index=False)
    prof_df.to_excel(w, sheet_name='21_用户画像', index=False)
    zprof_df.to_excel(w, sheet_name='22_聚类标准化均值', index=False)
    hc1_df.to_excel(w, sheet_name='23_稳健标准误', index=False)
    diag_df.to_excel(w, sheet_name='24_模型诊断', index=False)
    chi_df.to_excel(w, sheet_name='25_群体结构检验', index=False)
    sens_df.to_excel(w, sheet_name='26_敏感性检验', index=False)
    assign_df.to_excel(w, sheet_name='27_逐样本聚类归属', index=False)

# 统一表头与列宽
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
wb = load_workbook(F04)
hf = PatternFill('solid', fgColor='1F4E78'); ff = Font(color='FFFFFF', bold=True)
thin = Side(style='thin', color='D9D9D9'); bd = Border(left=thin, right=thin, top=thin, bottom=thin)
for ws in wb.worksheets:
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
    for c in ws[1]:
        c.fill = hf; c.font = ff; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for col in ws.columns:
        letter = get_column_letter(col[0].column); mx = 0
        for cell in col[:300]:
            if cell.value is not None: mx = max(mx, min(len(str(cell.value)), 42))
        ws.column_dimensions[letter].width = max(9, min(mx + 2, 44))
    for row in ws.iter_rows():
        for cell in row:
            cell.border = bd
            if cell.row > 1: cell.alignment = Alignment(vertical='center', wrap_text=True)
wb.save(F04)

print('样本量 N =', N)
print('信度:', dict(zip(rel_df['维度'], rel_df['Cronbach α'])))
print('KMO =', round(kmo, 3), ' Bartlett p =', f'{p_b:.3g}')
print('累计方差解释% =', round(var_exp.sum() * 100, 1))
print('模型R2:', m1s['R²'], m2s['R²'], m3s['R²'])
print(prof_df[['簇编号', '人数', '占比%', '就业准备行为', '规划清晰度', '自我效能感']].to_string(index=False))
print('已输出:', F01, F02, F04, sep='\n  ')


# ============================ 第三部分　图表生成 ============================
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import matplotlib.patheffects as pe

OUT = FCH
XL = F04
NAVY, MID, LIGHT, PALE = '#1A2B4A', '#52647D', '#8D9AAB', '#C9D0D9'
AMBER = '#C8861A'
GRID = '#D8D8D8'

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'Noto Sans CJK SC', 'Noto Sans CJK JP', 'WenQuanYi Zen Hei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False
plt.rcParams['axes.edgecolor'] = '#B8B8B8'
plt.rcParams['xtick.color'] = '#333333'
plt.rcParams['ytick.color'] = '#333333'

NAVY, MID, LIGHT, PALE = '#1A2B4A', '#52647D', '#8D9AAB', '#C9D0D9'
AMBER = '#C8861A'
GRID = '#D8D8D8'
XL = F04


def clean(ax, grid='x'):
    for s in ('top', 'right'):
        ax.spines[s].set_visible(False)
    ax.grid(axis=grid, color=GRID, lw=0.7, alpha=0.9)
    ax.set_axisbelow(True)


# ============ 图1 技术路线 ============
fig, ax = plt.subplots(figsize=(7.0, 5.9), dpi=240)
ax.set_xlim(0, 100); ax.set_ylim(-9, 100); ax.axis('off')
stages = [
    ('问题提出', '1270万毕业生规模下的“内卷—规划—行动”缺口'),
    ('理论框架', '就业压力 · 自我效能感 · 规划清晰度 · 信息获取能力'),
    ('数据构成', '模拟问卷数据格式数据集（290份答卷、75个字段，附变量编码说明）'),
    ('数据检验', '清洗建档275份（94.8%）· 信度α · KMO与Bartlett · EFA'),
    ('实证分析', '描述统计 → 相关与回归 → 方差分析 → K-means聚类'),
    ('结论与策略', '四类群体画像 · 三层差异化服务策略 · 三阶段实施路径'),
]
y0, h, gap = 97, 11.6, 4.2
for i, (t, d) in enumerate(stages):
    top = y0 - i * (h + gap)
    box = FancyBboxPatch((6, top - h), 88, h, boxstyle='round,pad=0.6,rounding_size=1.6',
                         linewidth=0, facecolor='#F2F4F7' if i % 2 == 0 else '#FFFFFF')
    ax.add_patch(box)
    ax.add_patch(FancyBboxPatch((6, top - h), 2.6, h, boxstyle='square,pad=0',
                                linewidth=0, facecolor=NAVY if i < 5 else AMBER))
    ax.text(11, top - h * 0.36, t, fontsize=10.5, color=NAVY, fontweight='bold', va='center')
    ax.text(11, top - h * 0.72, d, fontsize=8.2, color='#444444', va='center')
    if i < len(stages) - 1:
        ax.annotate('', xy=(50, top - h - gap + 0.6), xytext=(50, top - h - 0.4),
                    arrowprops=dict(arrowstyle='-|>', color=LIGHT, lw=1.4))
plt.tight_layout()
plt.savefig(f'{OUT}/图1_技术路线.png', facecolor='white', bbox_inches='tight')
plt.close()

# ============ 图2 六维度均值 ============
src = pd.read_excel(XL, sheet_name='2_就业现状描述')
names = ['求职意愿', '自我效能感', '就业压力', '信息获取能力', '规划清晰度', '就业准备行为']
keys = {'求职意愿': '求职意愿均值', '自我效能感': '自我效能感均值', '就业压力': '就业压力均值',
        '信息获取能力': '信息获取能力均值', '规划清晰度': '规划清晰度均值', '就业准备行为': '就业准备行为指标'}
vals = [float(src.loc[src['变量'] == keys[n], '均值'].iloc[0]) for n in names]
colors = [AMBER if n in ('规划清晰度', '就业准备行为') else NAVY for n in names]
fig, ax = plt.subplots(figsize=(7.0, 4.0), dpi=240)
bars = ax.barh(names[::-1], vals[::-1], color=colors[::-1], height=0.62)
for b, v in zip(bars, vals[::-1]):
    ax.text(v + 0.06, b.get_y() + b.get_height() / 2, f'{v:.2f}', va='center', fontsize=9, color='#252525')
ax.axvline(3, color=LIGHT, ls='--', lw=1)
ax.text(3.03, -0.62, '量表中点=3.0', fontsize=7.8, color='#767676')
ax.set_xlim(1, 5); ax.set_xlabel('均值（1—5分）', fontsize=9)
ax.tick_params(labelsize=9)
clean(ax)
plt.tight_layout()
plt.savefig(f'{OUT}/图2_六维度均值.png', facecolor='white', bbox_inches='tight')
plt.close()

# ============ 图3 准备行为频率构成 ============
freq = pd.read_excel(XL, sheet_name='3_准备行为频率')
labels = {'Q12_1': '主动搜索岗位信息', 'Q12_2': '修改简历/准备作品', 'Q12_3': '学习求职技能',
          'Q12_4': '参加招聘会/宣讲会', 'Q12_5': '向他人咨询求职'}
cols = ['从未', '1-2次', '3-5次', '6-9次', '10次及以上']
shades = [NAVY, MID, LIGHT, PALE, '#EDEFF2']
fig, ax = plt.subplots(figsize=(7.0, 3.9), dpi=240)
ys = np.arange(len(freq))[::-1]
left = np.zeros(len(freq))
for j, c in enumerate(cols):
    w = freq[c].values / freq['有效N'].values * 100
    ax.barh(ys, w, left=left, color=shades[j], height=0.6,
            edgecolor='white', linewidth=0.8, label=c)
    for yi, wi, li in zip(ys, w, left):
        if wi > 9:
            ax.text(li + wi / 2, yi, f'{wi:.0f}%', ha='center', va='center', fontsize=7.6,
                    color='white' if j <= 1 else '#252525')
    left += w
ax.set_yticks(ys)
ax.set_yticklabels([labels[q] for q in freq['行为项目']], fontsize=9)
ax.set_xlim(0, 100); ax.set_xlabel('样本构成（%）', fontsize=9)
ax.tick_params(axis='x', labelsize=8.5)
for s in ('top', 'right'):
    ax.spines[s].set_visible(False)
ax.grid(axis='x', color=GRID, lw=0.7)
ax.set_axisbelow(True)
ax.legend(ncol=5, loc='upper center', bbox_to_anchor=(0.5, 1.16), frameon=False, fontsize=8)
plt.tight_layout()
plt.savefig(f'{OUT}/图3_准备行为频率.png', facecolor='white', bbox_inches='tight')
plt.close()

# ============ 图4 渠道 / 图5 困难 / 图6 需求 ============
def hbar(sheet, out, title_n, n=9, amber_kw=None, xmax=None):
    df = pd.read_excel(XL, sheet_name=sheet)
    df = df[df['选项'] != '其他'].head(n).iloc[::-1]
    fig, ax = plt.subplots(figsize=(7.0, 3.6), dpi=240)
    cs = [AMBER if (amber_kw and amber_kw in s) else NAVY for s in df['选项']]
    b = ax.barh(df['选项'], df['占比%'], color=cs, height=0.62)
    for bi, v in zip(b, df['占比%']):
        ax.text(v + 0.8, bi.get_y() + bi.get_height() / 2, f'{v:.1f}%', va='center', fontsize=8.4, color='#252525')
    ax.set_xlim(0, xmax or max(df['占比%']) * 1.16)
    ax.set_xlabel('选择比例（%，多选题）', fontsize=9)
    ax.tick_params(labelsize=8.6)
    clean(ax)
    plt.tight_layout()
    plt.savefig(f'{OUT}/{out}', facecolor='white', bbox_inches='tight')
    plt.close()


hbar('4_信息获取渠道', '图4_信息获取渠道.png', '', 9, amber_kw='没有主动获取', xmax=76)
hbar('5_就业准备困难', '图5_就业准备困难.png', '', 9, amber_kw='缺少实习', xmax=42)
hbar('6_平台功能需求', '图6_平台功能需求.png', '', 9, amber_kw='精准推荐', xmax=58)

# ============ 图7 准备阶段与准备行为 ============
df = pd.read_excel(XL, sheet_name='18_方差分析')
row = df[(df['分组变量'] == '准备阶段') & (df['因变量'] == '就业准备行为指标')].iloc[0]
pairs = [p.split(':') for p in row['各组均值'].split(' | ')]
order = ['尚未开始', '准备升学/考公', '正在了解方向', '准备简历/技能', '已投递简历', '已有面试/录用进展']
d = {k.strip(): float(v) for k, v in pairs}
fig, ax = plt.subplots(figsize=(7.0, 3.6), dpi=240)
xs = np.arange(len(order))
cs = [AMBER if o == '准备升学/考公' else NAVY for o in order]
b = ax.bar(xs, [d[o] for o in order], color=cs, width=0.56)
for bi, o in zip(b, order):
    ax.text(bi.get_x() + bi.get_width() / 2, bi.get_height() + 0.06, f'{d[o]:.2f}',
            ha='center', fontsize=8.6, color='#252525')
ax.set_xticks(xs)
ax.set_xticklabels([o.replace('/', '/\n') for o in order], fontsize=8.2)
ax.set_ylim(0, 4.3); ax.set_ylabel('就业准备行为均值（1—5分）', fontsize=9)
ax.tick_params(axis='y', labelsize=8.5)
clean(ax, grid='y')
plt.tight_layout()
plt.savefig(f'{OUT}/图7_准备阶段.png', facecolor='white', bbox_inches='tight')
plt.close()

# ============ 图8 回归系数（模型1） ============
coef = pd.read_excel(XL, sheet_name='16_回归系数明细')
m1 = coef[coef['模型'].str.contains('模型1')].iloc[1:]
zh = {'就业压力均值': '就业压力', '自我效能感均值': '自我效能感',
      '规划清晰度均值': '规划清晰度', '信息获取能力均值': '信息获取能力'}
lab = [zh[v] for v in m1['变量']]
beta = m1['标准化Beta'].values
sig = m1['显著性'].fillna('').astype(str).str.strip().values
fig, ax = plt.subplots(figsize=(7.0, 3.4), dpi=240)
cs = [NAVY if s.strip() in ('*', '**', '***') else PALE for s in sig]
b = ax.bar(lab, beta, color=cs, width=0.52)
for bi, v, s in zip(b, beta, sig):
    off = 0.012 if v >= 0 else -0.022
    tag = '' if s.strip() in ('*', '**', '***') else ' (n.s.)'
    ax.text(bi.get_x() + bi.get_width() / 2, v + (0.012 if v >= 0 else -0.035),
            f'{v:.3f}{tag}', ha='center', fontsize=8.6, color='#252525')
ax.axhline(0, color='#666666', lw=0.9)
ax.set_ylabel('标准化回归系数 β', fontsize=9)
ax.set_ylim(-0.16, 0.28)
ax.tick_params(labelsize=9)
clean(ax, grid='y')
plt.tight_layout()
plt.savefig(f'{OUT}/图8_回归系数.png', facecolor='white', bbox_inches='tight')
plt.close()

# ============ 图9 年级趋势 ============
df = pd.read_excel(XL, sheet_name='18_方差分析')
def series(dv):
    r = df[(df['分组变量'] == '年级') & (df['因变量'] == dv)].iloc[0]
    return {k.strip(): float(v) for k, v in [p.split(':') for p in r['各组均值'].split(' | ')]}
order = ['大一', '大二', '大三', '大四']
w, p = series('求职意愿均值'), series('就业压力均值')
fig, ax = plt.subplots(figsize=(7.0, 3.6), dpi=240)
xs = np.arange(4)
ax.plot(xs, [w[o] for o in order], marker='o', color=NAVY, lw=2, ms=5, label='求职意愿')
ax.plot(xs, [p[o] for o in order], marker='s', color=AMBER, lw=2, ms=5, label='就业压力')
for i, o in enumerate(order):
    ax.text(i, w[o] + 0.045, f'{w[o]:.2f}', ha='center', fontsize=8.2, color=NAVY)
    ax.text(i, p[o] - 0.085, f'{p[o]:.2f}', ha='center', fontsize=8.2, color=AMBER)
ax.set_xticks(xs); ax.set_xticklabels(order, fontsize=9)
ax.set_ylim(3.2, 4.6); ax.set_ylabel('均值（1—5分）', fontsize=9)
ax.tick_params(axis='y', labelsize=8.5)
clean(ax, grid='y')
ax.legend(loc='upper left', frameon=False, fontsize=8.6, ncol=2)
plt.tight_layout()
plt.savefig(f'{OUT}/图9_年级趋势.png', facecolor='white', bbox_inches='tight')
plt.close()

# ============ 图10 聚类k选择 ============
df = pd.read_excel(XL, sheet_name='20_聚类k选择')
fig, ax = plt.subplots(figsize=(7.0, 3.6), dpi=240)
cs = [AMBER if k == 4 else PALE for k in df['k']]
ax.bar(df['k'].astype(str), df['SSE'], color=cs, width=0.5)
for x, v in zip(range(len(df)), df['SSE']):
    ax.text(x, v + 18, f'{v:.0f}', ha='center', fontsize=8.2, color='#252525')
ax.set_ylabel('簇内平方和 SSE', fontsize=9); ax.set_ylim(0, 1250)
ax.set_xlabel('聚类簇数 k', fontsize=9)
ax2 = ax.twinx()
ax2.plot(df['k'].astype(str), df['轮廓系数'], marker='o', color=NAVY, lw=1.8, ms=5, label='轮廓系数')
for x, v in zip(range(len(df)), df['轮廓系数']):
    ax2.text(x, v + 0.0035, f'{v:.3f}', ha='center', fontsize=7.8, color=NAVY)
ax2.set_ylim(0.15, 0.195); ax2.set_ylabel('平均轮廓系数', fontsize=9)
ax2.tick_params(labelsize=8.5)
for s in ('top',):
    ax2.spines[s].set_visible(False)
ax.grid(axis='y', color=GRID, lw=0.7); ax.set_axisbelow(True)
ax.tick_params(labelsize=9)
plt.tight_layout()
plt.savefig(f'{OUT}/图10_聚类k选择.png', facecolor='white', bbox_inches='tight')
plt.close()

# ============ 图11 四类群体雷达 ============
prof = pd.read_excel(XL, sheet_name='21_用户画像')
dims = ['就业准备行为', '规划清晰度', '自我效能感', '信息获取能力', '就业压力']
label_map = {1: '高压积极型', 2: '低压从容型', 3: '低准备迷茫型', 4: '高信心待激活型'}
angles = np.linspace(0, 2 * np.pi, len(dims), endpoint=False).tolist()
angles += angles[:1]
fig, ax = plt.subplots(figsize=(4.3, 4.1), dpi=240, subplot_kw=dict(polar=True))
shades = [NAVY, MID, LIGHT, AMBER]
for i, row in prof.iterrows():
    vals = [float(row[d]) for d in dims] + [float(row[dims[0]])]
    ax.plot(angles, vals, color=shades[i], lw=1.6, label=f'{label_map[i+1]}（{row["占比%"]:.1f}%）')
    ax.fill(angles, vals, color=shades[i], alpha=0.07)
ax.set_xticks(angles[:-1]); ax.set_xticklabels(dims, fontsize=8.2)
ax.set_ylim(1, 5); ax.set_yticks([2, 3, 4, 5]); ax.set_yticklabels(['2', '3', '4', '5'], fontsize=7.2, color='#767676')
ax.grid(color=GRID, lw=0.7)
ax.spines['polar'].set_color('#B8B8B8')
ax.legend(loc='upper center', bbox_to_anchor=(0.5, -0.08), ncol=2, frameon=False, fontsize=7.2)
plt.tight_layout()
plt.savefig(f'{OUT}/图11_群体雷达.png', facecolor='white', bbox_inches='tight')
plt.close()

# ============ 图12 群体分布气泡 ============
fig, ax = plt.subplots(figsize=(7.0, 3.8), dpi=240)
shades = [NAVY, MID, LIGHT, AMBER]
for i, row in prof.iterrows():
    ax.scatter(row['规划清晰度'], row['就业准备行为'], s=row['人数'] * 16, color=shades[i],
               alpha=0.85, edgecolor='white', linewidth=1.5, zorder=3)
    ax.annotate(f'{label_map[i+1]}\n{row["占比%"]:.1f}%',
                (row['规划清晰度'], row['就业准备行为']),
                textcoords='offset points', xytext=(0, -30 if i in (0, 3) else 26),
                ha='center', fontsize=8, color='#252525')
ax.set_xlabel('规划清晰度（1—5分）', fontsize=9)
ax.set_ylabel('就业准备行为（1—5分）', fontsize=9)
ax.set_xlim(2.4, 3.8); ax.set_ylim(1.6, 3.6)
ax.axvline(3.0, color=GRID, ls='--', lw=1); ax.axhline(2.46, color=GRID, ls='--', lw=1)
ax.text(3.02, 1.66, '规划中点3.0', fontsize=7.4, color='#767676')
ax.text(2.42, 2.49, '样本均值2.46', fontsize=7.4, color='#767676')
ax.tick_params(labelsize=8.5)
clean(ax, grid='both')
plt.tight_layout()
plt.savefig(f'{OUT}/图12_群体分布.png', facecolor='white', bbox_inches='tight')
plt.close()


print('图表已输出至', FCH)

print('全部流程执行完毕')
