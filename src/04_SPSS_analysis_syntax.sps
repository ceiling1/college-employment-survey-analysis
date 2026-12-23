* Encoding: UTF-8.
*** ============================================================.
*** 大学生就业准备行为模拟数据 —— SPSS 分析语法（清洗后N=275）.
*** 配套数据：02b_SPSS导入数据集.xlsx（工作表：data）.
*** 说明：输入为模拟数据，非真实问卷回收。本语法用于SPSS复核；实际运行后请保存原生.spv输出。
*** ============================================================.

*** ---------- 0. 导入数据 ----------.
GET DATA
  /TYPE=XLSX
  /FILE='02b_SPSS导入数据集.xlsx'
  /SHEET=name 'data'
  /READNAMES=ON
  /ASSUMEDSTRWIDTH=32767.
EXECUTE.
DATASET NAME 就业调查 WINDOW=FRONT.

*** ---------- 1. 维度得分（与Python口径一致） ----------.
*** Q8-Q11 四题均值；已清洗无缺失.
COMPUTE 就业压力均值 = MEAN(Q8_1, Q8_2, Q8_3, Q8_4).
COMPUTE 自我效能感均值 = MEAN(Q9_1, Q9_2, Q9_3, Q9_4).
COMPUTE 规划清晰度均值 = MEAN(Q10_1, Q10_2, Q10_3, Q10_4).
COMPUTE 信息获取能力均值 = MEAN(Q11_1, Q11_2, Q11_3, Q11_4).
EXECUTE.

*** Q12：6=不适用 → 系统缺失，不参与行为均值.
RECODE Q12_1 Q12_2 Q12_3 Q12_4 Q12_5 (6=SYSMIS).
COMPUTE 就业准备行为指标 = MEAN(Q12_1, Q12_2, Q12_3, Q12_4, Q12_5).
EXECUTE.

*** Q19：7=暂不考虑/不适用 → 系统缺失，不得记为低意愿.
RECODE Q19_1 Q19_2 Q19_3 (7=SYSMIS).
COMPUTE 求职意愿均值 = MEAN(Q19_1, Q19_2, Q19_3).
EXECUTE.

*** Q18：7=不了解/无法评价 → 系统缺失.
RECODE Q18_1 Q18_2 Q18_3 (7=SYSMIS).
COMPUTE 信息服务评价均值 = MEAN(Q18_1, Q18_2, Q18_3).
EXECUTE.

*** ---------- 2. 第三步：描述性统计与样本画像 ----------.
FREQUENCIES VARIABLES=Q1 Q2 Q3 Q4 Q5 Q6 Q7 Q13 Q17 Q20 Q21 Q22 Q23 Q24
  /ORDER=ANALYSIS.
DESCRIPTIVES VARIABLES=就业压力均值 自我效能感均值 规划清晰度均值 信息获取能力均值
  就业准备行为指标 求职意愿均值 信息服务评价均值
  /STATISTICS=MEAN STDDEV MIN MAX.
FREQUENCIES VARIABLES=Q12_1 Q12_2 Q12_3 Q12_4 Q12_5
  /ORDER=ANALYSIS.
*** 多选题频数（0/1二分变量）.
FREQUENCIES VARIABLES=Q14_1 Q14_2 Q14_3 Q14_4 Q14_5 Q14_6 Q14_7 Q14_8 Q14_9 Q15_1 Q15_2 Q15_3 Q15_4 Q15_5 Q15_6 Q15_7 Q15_8 Q15_9 Q15_10 Q15_11 Q16_1 Q16_2 Q16_3 Q16_4 Q16_5 Q16_6 Q16_7 Q16_8 Q16_9 Q16_10 Q16_11 Q16_12
  /ORDER=ANALYSIS.

*** ---------- 3. 第四步：信度分析 ----------.
RELIABILITY
  /VARIABLES=Q8_1 Q8_2 Q8_3 Q8_4
  /SCALE('就业压力') ALL
  /MODEL=ALPHA
  /STATISTICS=DESCRIPTIVE SCALE CORR
  /SUMMARY=TOTAL.

RELIABILITY
  /VARIABLES=Q9_1 Q9_2 Q9_3 Q9_4
  /SCALE('自我效能感') ALL
  /MODEL=ALPHA
  /STATISTICS=DESCRIPTIVE SCALE CORR
  /SUMMARY=TOTAL.

RELIABILITY
  /VARIABLES=Q10_1 Q10_2 Q10_3 Q10_4
  /SCALE('规划清晰度') ALL
  /MODEL=ALPHA
  /SUMMARY=TOTAL.

RELIABILITY
  /VARIABLES=Q11_1 Q11_2 Q11_3 Q11_4
  /SCALE('信息获取能力') ALL
  /MODEL=ALPHA
  /SUMMARY=TOTAL.

RELIABILITY
  /VARIABLES=Q19_1 Q19_2 Q19_3
  /SCALE('求职意愿') ALL
  /MODEL=ALPHA
  /SUMMARY=TOTAL.

*** ---------- 4. 第四步：效度与探索性因子分析 ----------.
FACTOR
  /VARIABLES=Q8_1 Q8_2 Q8_3 Q8_4 Q9_1 Q9_2 Q9_3 Q9_4
            Q10_1 Q10_2 Q10_3 Q10_4 Q11_1 Q11_2 Q11_3 Q11_4
  /MISSING=LISTWISE
  /ANALYSIS Q8_1 Q8_2 Q8_3 Q8_4 Q9_1 Q9_2 Q9_3 Q9_4
            Q10_1 Q10_2 Q10_3 Q10_4 Q11_1 Q11_2 Q11_3 Q11_4
  /PRINT=INITIAL KMO EXTRACTION ROTATION
  /FORMAT=SORT BLANK(.30)
  /PLOT=EIGEN
  /CRITERIA=MINEIGEN(1) ITERATE(50)
  /EXTRACTION=PC
  /ROTATION=VARIMAX
  /METHOD=CORRELATION.

*** ---------- 5. 第五步：相关分析 ----------.
CORRELATIONS
  /VARIABLES=就业压力均值 自我效能感均值 规划清晰度均值 信息获取能力均值
             就业准备行为指标 求职意愿均值
  /PRINT=TWOTAIL NOSIG
  /MISSING=PAIRWISE.

*** ---------- 6. 第五步：多元线性回归 ----------.
*** 模型1：就业准备行为（全样本）.
REGRESSION
  /MISSING=LISTWISE
  /STATISTICS=COEFF OUTS R ANOVA COLLIN TOL CHANGE
  /CRITERIA=PIN(.05) POUT(.10)
  /NOORIGIN
  /DEPENDENT 就业准备行为指标
  /METHOD=ENTER 就业压力均值 自我效能感均值 规划清晰度均值 信息获取能力均值
  /SCATTERPLOT=(*ZRESID ,*ZPRED)
  /RESIDUALS DURBIN HISTOGRAM(ZRESID) NORMPROB(ZRESID)
  /SAVE MAHAL COOK.

*** 模型2：就业信心（自我效能感，全样本）.
REGRESSION
  /MISSING=LISTWISE
  /STATISTICS=COEFF OUTS R ANOVA COLLIN TOL
  /NOORIGIN
  /DEPENDENT 自我效能感均值
  /METHOD=ENTER 就业压力均值 规划清晰度均值 信息获取能力均值
  /RESIDUALS DURBIN.

*** 模型3：求职意愿（仅 Q5=1 直接就业子样本）.
TEMPORARY.
SELECT IF (Q5 = 1).
REGRESSION
  /MISSING=LISTWISE
  /STATISTICS=COEFF OUTS R ANOVA COLLIN TOL
  /NOORIGIN
  /DEPENDENT 求职意愿均值
  /METHOD=ENTER 就业压力均值 自我效能感均值 规划清晰度均值 信息获取能力均值
  /RESIDUALS DURBIN.

*** ---------- 7. 第六步：群体差异分析 ----------.
*** 年级差异（单因素方差分析）.
ONEWAY 就业准备行为指标 求职意愿均值 就业压力均值 自我效能感均值
       规划清晰度均值 信息获取能力均值 BY Q2
  /STATISTICS=DESCRIPTIVES HOMOGENEITY
  /POSTHOC=LSD ALPHA(0.05)
  /MISSING=ANALYSIS.

*** 专业类别差异.
ONEWAY 就业准备行为指标 规划清晰度均值 BY Q4
  /STATISTICS=DESCRIPTIVES
  /POSTHOC=LSD
  /MISSING=ANALYSIS.

*** 毕业去向差异.
ONEWAY 就业准备行为指标 就业压力均值 BY Q5
  /STATISTICS=DESCRIPTIVES
  /POSTHOC=LSD
  /MISSING=ANALYSIS.

*** 实习经历：独立样本t检验（1/2=有实习，3=暂无）.
RECODE Q6 (1=1) (2=1) (3=0) INTO 有实习.
VALUE LABELS 有实习 1'有实习' 0'暂无实习'.
EXECUTE.
T-TEST GROUPS=有实习(0 1)
  /VARIABLES=就业准备行为指标 求职意愿均值 就业压力均值 自我效能感均值
             规划清晰度均值 信息获取能力均值
  /ES DISPLAY(TRUE)
  /CRITERIA=CI(.95)
  /MISSING=ANALYSIS.

*** 学校归属：本校 vs 其他高校.
T-TEST GROUPS=Q3(1 2)
  /VARIABLES=信息获取能力均值 就业准备行为指标
  /CRITERIA=CI(.95)
  /MISSING=ANALYSIS.

*** 非参数对照（当方差不齐或分布偏态时）.
NPAR TESTS
  /K-W=就业准备行为指标 BY Q2(1 5)
  /MISSING ANALYSIS.

*** ---------- 8. 第七步：K-means 聚类 ----------.
*** 先标准化（避免量纲差异）.
DESCRIPTIVES VARIABLES=就业准备行为指标 规划清晰度均值 自我效能感均值 信息获取能力均值 就业压力均值
  /SAVE
  /STATISTICS=MEAN STDDEV MIN MAX.

*** K=4 主模型（与Python一致：random seed 2024, n_init 50）.
QUICK CLUSTER Z就业准备行为指标 Z规划清晰度均值 Z自我效能感均值
                    Z信息获取能力均值 Z就业压力均值
  /MISSING=LISTWISE
  /CRITERIA=CLUSTER(4) MXITER(50) CONVERGE(0)
  /METHOD=KMEANS(NOUPDATE)
  /SAVE CLUSTER
  /PRINT ID(序号) INITIAL ANOVA CLUSTER.

*** 聚类结果画像.
MEANS TABLES=就业准备行为指标 规划清晰度均值 自我效能感均值 信息获取能力均值 就业压力均值
  BY QCL_1
  /CELLS=MEAN COUNT STDDEV.

*** 备选聚类数比较（轮廓系数需在Python中评估，SPSS用ANOVA与组间距离判断）.
QUICK CLUSTER Z就业准备行为指标 Z规划清晰度均值 Z自我效能感均值
                    Z信息获取能力均值 Z就业压力均值
  /MISSING=LISTWISE
  /CRITERIA=CLUSTER(3) MXITER(50) CONVERGE(0)
  /METHOD=KMEANS(NOUPDATE)
  /SAVE CLUSTER
  /PRINT ANOVA.

*** ---------- 9. 导出 ----------.
*** SAVE OUTFILE='SPSS分析数据.sav' /COMPRESSED.
*** ===================== 语法结束 =====================.
