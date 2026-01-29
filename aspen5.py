import numpy as np
import geatpy as ea
import os
import win32com.client as win32
import time
import traceback
import matplotlib.pyplot as plt
import pandas as pd
from matplotlib import font_manager as fm
import matplotlib
import datetime
import matplotlib.cm as cm
from matplotlib.colors import Normalize



# ==================== 科研级绘图设置 =====================
# 添加全局PDF设置（放在代码开头）
plt.rcParams.update({
    'font.family': 'sans-serif',
    'font.sans-serif': ['SimSun', 'Microsoft YaHei', 'KaiTi', 'Arial Unicode MS'],  # 使用宋体作为首选
    'mathtext.fontset': 'stix',
    'axes.unicode_minus': False,
    'savefig.dpi': 300,
    'figure.autolayout': True,
    'pdf.fonttype': 42,   # 使用Type 42字体（嵌入字体轮廓）
    'ps.fonttype': 42,
    'pdf.use14corefonts': False,  # 避免子集问题
})





# ==================== 超体积计算函数 ====================
def calculate_hypervolume(pareto_front, ref_point=None):
    """计算帕累托前沿的超体积指标"""
    if pareto_front.size == 0:
        return 0  # 如果帕累托前沿为空，返回0

    if ref_point is None:
        ref_point = np.max(pareto_front, axis=0) * 1.1

    # 确保参考点是二维数组
    if ref_point.ndim == 1:
        ref_point = ref_point.reshape(1, -1)

    hv = ea.indicator.HV(pareto_front, ref_point)
    return hv


# ==================== 优化问题定义 ====================
class BTXOptimizationProblem(ea.Problem):
    def __init__(self):
        name = 'BTX_Columns_Optimization'
        M = 2  # 双目标：总收率最大化 & 能耗最小化
        maxormins = [-1, 1]  # 第一目标最大化，第二目标最小化
        Dim = 6  # 3塔×2参数
        varTypes = [0] * Dim

        lb = [1, 0.1, 1, 0.1, 1, 0.1]
        ub = [5, 0.5, 5, 0.5, 5, 0.9]
        lbin = [1] * Dim
        ubin = [1] * Dim

        ea.Problem.__init__(self, name, M, maxormins, Dim, varTypes, lb, ub, lbin, ubin)

        self.all_results = []
        self.generation = 0
        self.successful_evals = 0
        self.total_evals = 0
        self.pareto_history = {}  # 存储各代帕累托前沿
        self.hypervolume_history = []  # 存储各代超体积值
        self.last_hv = 0  # 记录上一代的超体积值
        self.max_yield_history = []  # 记录每代最大收率
        self.min_energy_history = []  # 记录每代最小能耗
        self.feasible_ratio_history = []  # 记录每代可行解比例
        # 纯度约束
        self.purity_constraints = {
            'benzene_low': 27, 'benzene_high': 33,'top_toluene': 1,
            'toluene': 70, 'xylene': 99
        }

        # 归一化参数（文献式处理）
        self.yield_norm = 100  # 最大收率100%
        self.energy_norm = 50000  # 预估最大能耗50,000 kW

    def calReferObjV(self):
        return ea.crtup(self.M, 10000)[0]  # 生成参考点




    def aimFunc(self, pop):
        start_time = time.time()
        self.generation += 1
        x = pop.Phen
        pop_size = pop.sizes
        pop.ObjV = np.zeros((pop_size, 2))
        pop.CV = np.zeros((pop_size, 4))

        current_gen_results = []

        # 动态惩罚系数 - 随代数增加而增加
        penalty_factor = 1 + (self.generation * 0.05)

        print(f"\n{'=' * 50}")
        print(f"开始第 {self.generation} 代进化评估 (种群大小: {pop_size})")
        print(f"当前惩罚因子: {penalty_factor:.2f}")
        print(f"{'=' * 50}")

        RR_benzene = x[:, 0]
        DF_benzene = x[:, 1]
        RR_toluene = x[:, 2]
        DF_toluene = x[:, 3]
        RR_xylene = x[:, 4]
        DF_xylene = x[:, 5]

        Application = None

        try:
            # Aspen初始化
            max_init_retries = 5
            for attempt in range(max_init_retries):
                try:
                    Application = win32.Dispatch('Apwn.Document.40.0')
                    Application.InitFromArchive2(os.path.abspath(r".\aspen.bkp"))
                    Application.Visible = False
                    Application.SuppressDialogs = True
                    print(f"Aspen初始化成功 (尝试 {attempt + 1}/{max_init_retries})")
                    break
                except Exception as e:
                    if attempt < max_init_retries - 1:
                        print(f"Aspen初始化失败: {str(e)}，5秒后重试...")
                        time.sleep(5)
                    else:
                        raise RuntimeError(f"Aspen初始化最终失败: {str(e)}")

            # 获取进料流量
            feed_flow = Application.Tree.FindNode(r"\Data\Streams\FEED1\Input\TOTFLOW\MIXED").Value

            for i in range(pop_size):
                self.total_evals += 1
                eval_start = time.time()
                eval_result = {
                    'generation': self.generation,
                    'individual': i,
                    'params': {
                        'RR_benzene': RR_benzene[i],
                        'DF_benzene': DF_benzene[i],
                        'RR_toluene': RR_toluene[i],
                        'DF_toluene': DF_toluene[i],
                        'RR_xylene': RR_xylene[i],
                        'DF_xylene': DF_xylene[i]
                    },
                    'success': False,
                    'yield_total': 0,
                    'energy_total': 0,
                    'purities': {'benzene': 0, 'toluene': 0, 'xylene': 0},
                    'error': None,
                    'execution_time': 0,
                    'feasible': False
                }

                try:
                    # 设置苯塔参数
                    Application.Tree.FindNode(r"\Data\Blocks\T-601\Input\BASIS_RR").Value = RR_benzene[i]
                    Application.Tree.FindNode(r"\Data\Blocks\T-601\Input\D:F").Value = DF_benzene[i]

                    # 设置甲苯塔参数
                    Application.Tree.FindNode(r"\Data\Blocks\T-602\Input\BASIS_RR").Value = RR_toluene[i]
                    Application.Tree.FindNode(r"\Data\Blocks\T-602\Input\D:F").Value = DF_toluene[i]

                    # 设置二甲苯塔参数
                    Application.Tree.FindNode(r"\Data\Blocks\T-603\Input\BASIS_RR").Value = RR_xylene[i]
                    Application.Tree.FindNode(r"\Data\Blocks\T-603\Input\D:F").Value = DF_xylene[i]

                    # 运行模拟
                    max_retries = 5
                    for attempt in range(max_retries):
                        try:
                            Application.Engine.Run2(1)
                            run_count = 0
                            while Application.Engine.IsRunning and run_count < 30:
                                time.sleep(1)
                                run_count += 1

                            if Application.Engine.IsRunning:
                                raise RuntimeError("Aspen模拟超时未完成")

                            # 检查收敛性
                            status_benzene = Application.Tree.FindNode(r"\Data\Blocks\T-601\Output\PER_ERROR").Value
                            status_toluene = Application.Tree.FindNode(r"\Data\Blocks\T-602\Output\PER_ERROR").Value
                            status_xylene = Application.Tree.FindNode(r"\Data\Blocks\T-603\Output\PER_ERROR").Value

                            if status_benzene != 0 or status_toluene != 0 or status_xylene != 0:
                                raise RuntimeError(
                                    f"塔未收敛 (错误代码: 苯塔={status_benzene}, 甲苯塔={status_toluene}, 二甲苯塔={status_xylene})")

                            break
                        except Exception as e:
                            if attempt < max_retries - 1:
                                print(f"模拟失败: {str(e)}，重新初始化后重试 ({attempt + 1}/{max_retries})")
                                Application.Reinit()
                                time.sleep(5)
                            else:
                                raise RuntimeError(f"模拟最终失败: {str(e)}")

                    # 获取三种产品流量
                    benzene_flow = Application.Tree.FindNode(r"\Data\Streams\C6\Output\MASSFLOW\MIXED\BENZENE").Value
                    toluene_flow = Application.Tree.FindNode(r"\Data\Streams\C7\Output\MASSFLOW\MIXED\TOLUENE").Value
                    xylene_flow1 = Application.Tree.FindNode(r"\Data\Streams\C8\Output\MASSFLOW\MIXED\C2C6H6").Value
                    xylene_flow2 = Application.Tree.FindNode(r"\Data\Streams\C8\Output\MASSFLOW\MIXED\O-XYLENE").Value
                    xylene_flow3 = Application.Tree.FindNode(r"\Data\Streams\C8\Output\MASSFLOW\MIXED\M-XYLENE").Value
                    xylene_flow4 = Application.Tree.FindNode(r"\Data\Streams\C8\Output\MASSFLOW\MIXED\P-XYLENE").Value
                    xylene_flow = xylene_flow1 + xylene_flow2 + xylene_flow3 + xylene_flow4

                    # 获取各塔能耗
                    energy_benzene1 = abs(Application.Tree.FindNode(r"\Data\Blocks\T-601\Output\COND_DUTY").Value)
                    energy_benzene2 = abs(Application.Tree.FindNode(r"\Data\Blocks\T-601\Output\REB_DUTY").Value)
                    energy_benzene = energy_benzene1 + energy_benzene2 / 2
                    energy_toluene = abs(Application.Tree.FindNode(r"\Data\Blocks\T-602\Output\COND_DUTY").Value)
                    energy_xylene = abs(Application.Tree.FindNode(r"\Data\Blocks\T-603\Output\REB_DUTY").Value)

                    # 计算目标值
                    yield_total = (benzene_flow + toluene_flow + xylene_flow) / feed_flow * 100
                    energy_total = energy_benzene + energy_toluene + energy_xylene

                    # 防止数值问题
                    if not np.isfinite(yield_total) or yield_total < 0:
                        yield_total = 0
                    if not np.isfinite(energy_total) or energy_total < 0:
                        energy_total = 1e10

                    # 归一化目标值（文献式处理）
                    norm_yield = yield_total / self.yield_norm
                    norm_energy = energy_total / self.energy_norm

                    # 获取产品纯度
                    benzene_purity = Application.Tree.FindNode(
                        r"\Data\Streams\C6\Output\MASSFRAC\MIXED\BENZENE").Value * 100
                    top_toluene_purity = Application.Tree.FindNode(
                        r"\Data\Streams\C6\Output\MASSFRAC\MIXED\TOLUENE").Value * 100
                    toluene_purity = Application.Tree.FindNode(
                        r"\Data\Streams\C7\Output\MASSFRAC\MIXED\TOLUENE").Value * 100
                    xylene_purity1 = Application.Tree.FindNode(
                        r"\Data\Streams\C8\Output\MASSFRAC\MIXED\C2C6H6").Value * 100
                    xylene_purity2 = Application.Tree.FindNode(
                        r"\Data\Streams\C8\Output\MASSFRAC\MIXED\O-XYLENE").Value * 100
                    xylene_purity3 = Application.Tree.FindNode(
                        r"\Data\Streams\C8\Output\MASSFRAC\MIXED\M-XYLENE").Value * 100
                    xylene_purity4 = Application.Tree.FindNode(
                        r"\Data\Streams\C8\Output\MASSFRAC\MIXED\P-XYLENE").Value * 100
                    xylene_purity = xylene_purity1 + xylene_purity2 + xylene_purity3 + xylene_purity4

                    # 设置目标值（归一化后）
                    pop.ObjV[i] = [norm_yield, norm_energy]  #

                    # 检查纯度约束
                    purity_passed = (
                            27 <= benzene_purity <= 33 and
                            top_toluene_purity <= self.purity_constraints['top_toluene'] and
                            toluene_purity >= 70 and
                            xylene_purity >= 99
                    )

                    # 设置约束违反度 - 使用动态惩罚因子
                    benzene_violation = 0
                    if benzene_purity < self.purity_constraints['benzene_low']:
                        benzene_violation = (self.purity_constraints['benzene_low'] - benzene_purity) * penalty_factor
                    elif benzene_purity > self.purity_constraints['benzene_high']:
                        benzene_violation = (benzene_purity - self.purity_constraints['benzene_high']) * penalty_factor
                    else:  # 明确包含边界值 [27, 33]
                        benzene_violation = 0

                    pop.CV[i] = [
                        benzene_violation,
                        max(0, self.purity_constraints['toluene'] - toluene_purity) * penalty_factor,
                        max(0, self.purity_constraints['xylene'] - xylene_purity) * penalty_factor,
                        max(0, top_toluene_purity - self.purity_constraints['top_toluene']) * penalty_factor
                    ]

                    self.successful_evals += 1
                    eval_time = time.time() - eval_start

                    # 更新评估结果
                    eval_result.update({
                        'success': True,
                        'yield_total': yield_total,
                        'energy_total': energy_total,
                        'purities': {
                            'benzene': benzene_purity,
                            'top_toluene': top_toluene_purity,
                            'toluene': toluene_purity,
                            'xylene': xylene_purity
                        },
                        'execution_time': eval_time,
                        'feasible': purity_passed
                    })

                    print(
                        f"个体 {i + 1}/{pop_size} 评估成功 | "
                        f"收率: {yield_total:.2f}% | "
                        f"能耗: {energy_total:.2f} kW | "
                        f"耗时: {eval_time:.2f}s")
                    print(f" 纯度: 苯={benzene_purity:.2f}% (目标:27%-33%), "
                          f"塔顶甲苯={top_toluene_purity:.2f}% (目标≤1%),"
                          f"甲苯={toluene_purity:.2f}% (目标≥70%), "
                          f"二甲苯={xylene_purity:.2f}% (目标≥99%)")
                    print(f" 可行性: {'是' if purity_passed else '否'}")

                except Exception as e:
                    # 设置安全的目标值
                    pop.ObjV[i] = [0, 0]
                    pop.CV[i] = [1, 1, 1]
                    eval_time = time.time() - eval_start
                    error_msg = f"个体 {i + 1}/{pop_size} 评估失败! 原因: {str(e)}"
                    print(f"{error_msg} | 耗时: {eval_time:.2f}s")

                    # 更新评估结果
                    eval_result.update({
                        'error': str(e),
                        'execution_time': eval_time
                    })

                    try:
                        Application.Reinit()
                    except:
                        pass

                # 保存当前个体结果
                current_gen_results.append(eval_result)

        except Exception as e:
            print(f"全局错误: {str(e)}")
            traceback.print_exc()
            pop.ObjV = np.array([[0, 0]] * pop_size)
            pop.CV = np.ones((pop_size, 3))
        finally:
            # 确保关闭Aspen
            if Application is not None:
                try:
                    Application.Quit()
                    print("Aspen进程已关闭")
                except:
                    pass
                Application = None

        # 保存当前代结果
        self.all_results.append(current_gen_results)

        # 计算并记录当前代的超体积
        if len(pop.ObjV) > 0:
            # 仅考虑可行解
            feasible_idx = [i for i in range(pop.sizes) if np.all(pop.CV[i] <= 0)]
            if len(feasible_idx) > 0:
                pareto_front = pop.ObjV[feasible_idx]
                # 确保帕累托前沿非空
                if pareto_front.size > 0:
                    hv = calculate_hypervolume(pareto_front)
                    self.hypervolume_history.append(hv)
                    print(f"第 {self.generation} 代超体积: {hv:.4f}")
                    self.last_hv = hv
                else:
                    print(f"第 {self.generation} 代可行解为空，使用上一代超体积: {self.last_hv:.4f}")
                    self.hypervolume_history.append(self.last_hv)
            else:
                print(f"第 {self.generation} 代无可行解，使用上一代超体积: {self.last_hv:.4f}")
                self.hypervolume_history.append(self.last_hv)
        else:
            self.hypervolume_history.append(self.last_hv)
            print(f"第 {self.generation} 代无可行解，使用上一代超体积: {self.last_hv:.4f}")

            # 修复：将目标函数历史记录移出else块
            # 记录目标函数历史
        feasible_count = sum(1 for r in current_gen_results if r.get('feasible', False))
        if feasible_count > 0:
            feasible_yields = [r['yield_total'] for r in current_gen_results
                               if r.get('feasible', False)]
            feasible_energies = [r['energy_total'] for r in current_gen_results
                                 if r.get('feasible', False)]
            self.max_yield_history.append(max(feasible_yields))
            self.min_energy_history.append(min(feasible_energies))
        else:
            self.max_yield_history.append(0)
            self.min_energy_history.append(0)

        # 记录可行解比例
        ratio = feasible_count / pop_size
        self.feasible_ratio_history.append(ratio)

        gen_time = time.time() - start_time
        success_rate = self.successful_evals / self.total_evals * 100 if self.total_evals > 0 else 0
        feasible_count = sum(1 for r in current_gen_results if r.get('feasible', False))

        print(f"\n{'=' * 50}")
        print(f"第 {self.generation} 代完成 | 总耗时: {gen_time:.2f}s")
        print(f"评估成功率: {success_rate:.2f}% (成功: {self.successful_evals}/总: {self.total_evals})")
        print(f"可行解数量: {feasible_count}/{pop_size}")
        print(f"{'=' * 50}\n")

        return pop


# ==================== 科研级帕累托前沿绘图 =====================
def plot_pareto_front(pareto_front, best_yield_sol, best_energy_sol, filename='Pareto_Front'):
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f'{filename}_{timestamp}'

    # 使用全局字体设置
    plt.rcParams['font.sans-serif'] = ['SimSun', 'Microsoft YaHei']  # 确保使用宋体

    fig = plt.figure(figsize=(8, 6), dpi=300)
    ax = fig.add_subplot(111)

    # 创建字体属性对象 - 使用宋体
    font_name = 'SimSun'
    font_prop = fm.FontProperties(family=font_name, size=10)
    title_font = fm.FontProperties(family=font_name, size=14, weight='bold')
    label_font = fm.FontProperties(family=font_name, size=12, weight='bold')

    if len(pareto_front) > 0:
        norm = Normalize(vmin=min(pareto_front[:, 0]), vmax=max(pareto_front[:, 0]))
        colors = plt.cm.viridis(norm(pareto_front[:, 0]))

        # 绘制帕累托点
        sc = ax.scatter(
           pareto_front[:, 1],  # X轴: 能耗
           pareto_front[:, 0],  # Y轴: 收率
            c='blue',  # 统一使用单一颜色
            s=40,
            alpha=0.8,
            edgecolor='w',
            linewidth=0.5,
            zorder=5
        )

        # 标记最优解
        if best_yield_sol:
            ax.scatter(
                best_yield_sol['energy_total'],
                best_yield_sol['yield_total'],
                c='red',
                s=120,
                marker='*',
                edgecolor='k',
                linewidth=0.8,
                label='最高收率解',
                zorder=10
            )

        if best_energy_sol:
            ax.scatter(
                best_energy_sol['energy_total'],
                best_energy_sol['yield_total'],
                c='lime',
                s=120,
                marker='s',
                edgecolor='k',
                linewidth=0.8,
                label='最低能耗解',
                zorder=10
            )

        # 添加帕累托前沿趋势线
        sorted_front = pareto_front[pareto_front[:, 1].argsort()]
        ax.plot(
            sorted_front[:, 1],
            sorted_front[:, 0],
            'r--',
            linewidth=1.5,
            alpha=0.7,
            label='帕累托前沿',
            zorder=1
        )

    # 标签设置 - 使用宋体
    ax.set_xlabel('总能耗 (kW)', fontproperties=label_font)
    ax.set_ylabel('三产品总收率 (%)', fontproperties=label_font)
    ax.set_title('苯/甲苯/二甲苯分离系统多目标优化帕累托前沿', fontproperties=title_font, pad=12)

    # 网格和边框
    ax.grid(True, linestyle='--', alpha=0.6, zorder=0)
    for spine in ax.spines.values():
        spine.set_linewidth(1.2)

    # 图例
    handles, labels = ax.get_legend_handles_labels()
    if handles:
        ax.legend(
            handles,
            labels,
            loc='best',
            frameon=True,
            framealpha=0.8,
            prop=font_prop
        )

    # 保存图像 - 修复PDF导出问题
    plt.tight_layout(pad=1.5)

    # 先保存为PNG
    plt.savefig(f'{filename}.png', dpi=600, bbox_inches='tight')

    # PDF保存 - 使用简化参数
    plt.savefig(f'{filename}.pdf', bbox_inches='tight',
                metadata={'Creator': '', 'Producer': ''})

    plt.close()
    print(f"帕累托前沿图已保存为 {filename}.png 和 {filename}.pdf")


# ==================== 变量分布分析 =====================
def analyze_variable_distribution(pareto_front, variables, filename='Variable_Distribution'):
    """绘制决策变量在帕累托前沿上的分布（文献图5-7）"""
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")  # 添加时间戳
    filename = f'{filename}_{timestamp}'  # 避免文件覆盖

    plt.figure(figsize=(15, 12))

    # 变量名称
    var_names = [
        '苯塔回流比', '苯塔馏出比',
        '甲苯塔回流比', '甲苯塔馏出比',
        '二甲苯塔回流比', '二甲苯塔馏出比'
    ]

    # 绘制6个变量的分布
    for i in range(6):
        plt.subplot(2, 3, i + 1)
        norm = Normalize(vmin=min(pareto_front[:, 0]), vmax=max(pareto_front[:, 0]))
        colors = plt.cm.viridis(norm(pareto_front[:, 0]))
        plt.scatter(variables[:, i], pareto_front[:, 0],
                c = 'blue', alpha = 0.7)

        plt.xlabel(var_names[i], fontsize=12)
        plt.ylabel('总收率 (%)', fontsize=12)
        plt.grid(True, alpha=0.3)
        plt.title(f'{var_names[i]}的优化区间', fontsize=14)

    plt.tight_layout()
    plt.savefig(f'{filename}.png', dpi=300, bbox_inches='tight')
    plt.savefig(f'{filename}.pdf', bbox_inches='tight', metadata={'Creator': '', 'Producer': ''})
    plt.close()
    print(f"变量分布分析图已保存为 {filename}.png 和 {filename}.pdf")


# ==================== 新增函数：超体积收敛图 =====================
def plot_hypervolume_convergence(hypervolume_history, filename='Hypervolume_Convergence'):
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f'{filename}_{timestamp}'

    # 修复：添加正确的figsize参数格式
    plt.figure(figsize=(8, 6), dpi=300)
    plt.plot(np.arange(1, len(hypervolume_history) + 1), hypervolume_history,
             'b-o', linewidth=2, markersize=6, markerfacecolor='none')

    font_name = 'SimSun'
    title_font = fm.FontProperties(family=font_name, size=14, weight='bold')
    label_font = fm.FontProperties(family=font_name, size=12)

    plt.title('超体积收敛过程', fontproperties=title_font)
    plt.xlabel('进化代数', fontproperties=label_font)
    plt.ylabel('超体积指标', fontproperties=label_font)
    plt.grid(True, linestyle='--', alpha=0.6)
    plt.tight_layout()

    plt.savefig(f'{filename}.png', dpi=300, bbox_inches='tight')
    plt.savefig(f'{filename}.pdf', bbox_inches='tight', metadata={'Creator': '', 'Producer': ''})
    plt.close()
    print(f"超体积收敛图已保存为 {filename}.png 和 {filename}.pdf")


# ==================== 新增函数：目标函数变化趋势 =====================
def plot_objective_trends(max_yield_history, min_energy_history, filename='Objective_Trends'):
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f'{filename}_{timestamp}'

    # 修复：检查数据是否为空
    if len(max_yield_history) == 0 or len(min_energy_history) == 0:
        print("警告: 目标函数历史数据为空，跳过绘图")
        return

    plt.figure(figsize=(10, 6), dpi=300)

    font_name = 'SimSun'
    title_font = fm.FontProperties(family=font_name, size=14, weight='bold')
    label_font = fm.FontProperties(family=font_name, size=12)
    legend_font = fm.FontProperties(family=font_name, size=10)

    # 使用正确的X轴范围
    generations = np.arange(1, len(max_yield_history) + 1)

    ax1 = plt.subplot(211)
    ax1.plot(generations, max_yield_history,
             'g-o', linewidth=1.5, markersize=5, label='最大收率')
    ax1.set_ylabel('总收率 (%)', fontproperties=label_font)
    ax1.grid(True, linestyle='--', alpha=0.6)
    ax1.legend(prop=legend_font)



    ax2 = plt.subplot(212, sharex=ax1)
    ax2.plot(generations, min_energy_history,
             'r-s', linewidth=1.5, markersize=5, label='最小能耗')
    ax2.set_xlabel('进化代数', fontproperties=label_font)
    ax2.set_ylabel('总能耗 (kW)', fontproperties=label_font)
    ax2.grid(True, linestyle='--', alpha=0.6)
    ax2.legend(prop=legend_font)



    plt.suptitle('目标函数进化趋势', fontproperties=title_font)
    plt.tight_layout(rect=[0, 0, 1, 0.96])

    plt.savefig(f'{filename}.png', dpi=300, bbox_inches='tight')
    plt.savefig(f'{filename}.pdf', bbox_inches='tight', metadata={'Creator': '', 'Producer': ''})
    plt.close()
    print(f"目标函数变化趋势图已保存为 {filename}.png 和 {filename}.pdf")


# ==================== 新增函数：可行解比例图 =====================
def plot_feasible_ratio(feasible_ratio_history, filename='Feasible_Ratio'):
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f'{filename}_{timestamp}'

    # 修复：检查数据是否为空
    if len(feasible_ratio_history) == 0:
        print("警告: 可行解比例历史数据为空，跳过绘图")
        return

    plt.figure(figsize=(8, 5), dpi=300)

    font_name = 'SimSun'
    title_font = fm.FontProperties(family=font_name, size=14, weight='bold')
    label_font = fm.FontProperties(family=font_name, size=12)

    # 使用正确的X轴范围
    generations = np.arange(1, len(feasible_ratio_history) + 1)
    ratios_percent = np.array(feasible_ratio_history) * 100

    plt.plot(generations, ratios_percent, 'm-D', linewidth=1.5, markersize=6)



    # 设置合理的Y轴范围
    max_ratio = max(ratios_percent) if len(ratios_percent) > 0 else 100
    plt.ylim(0, max(105, max_ratio * 1.1))

    plt.title('可行解比例进化趋势', fontproperties=title_font)
    plt.xlabel('进化代数', fontproperties=label_font)
    plt.ylabel('可行解比例 (%)', fontproperties=label_font)
    plt.grid(True, linestyle='--', alpha=0.6)
    plt.tight_layout()

    plt.savefig(f'{filename}.png', dpi=300, bbox_inches='tight')
    plt.savefig(f'{filename}.pdf', bbox_inches='tight', metadata={'Creator': '', 'Producer': ''})
    plt.close()
    print(f"可行解比例图已保存为 {filename}.png 和 {filename}.pdf")
# ==================== 主优化流程 ====================
if __name__ == "__main__":
    try:
        # 实例化问题对象
        problem = BTXOptimizationProblem()

        # 设置种群参数（文献标准）
        Encoding = 'RI'
        NIND = 50  # 种群规模
        Field = ea.crtfld(Encoding, problem.varTypes, problem.ranges, problem.borders)
        population = ea.Population(Encoding, Field, NIND)

        # 设置算法参数（NSGA-II + 文献参数）
        algorithm = ea.moea_NSGA2_templet(  # 使用NSGA-II算法
            problem,
            population,
            MAXGEN=100,  # 进化代数
            logTras=1,
            drawing=0,
            NIND=NIND
        )

        # 设置NSGA-II算子（文献参数）
        algorithm.recOper = ea.Xovdp(XOVR=0.9)  # 模拟二进制交叉
        algorithm.mutOper = ea.Mutpolyn(Pm=0.2, DisI=15)  # 多项式变异（变异概率增大）

        # 运行优化
        print(f"\n{'=' * 50}")
        print(f"开始多目标优化 (最大代数: {algorithm.MAXGEN}, 种群大小: {NIND})")
        print(f"{'=' * 50}\n")

        res = ea.optimize(
            algorithm,
            verbose=True,
            outputMsg=True,
            drawLog=False,
            saveFlag=True,
            dirName='./BTX_Optimization_Result'
        )

        # 结果分析与展示
        print("\n优化过程结果汇总:")
        for gen_idx, gen_results in enumerate(problem.all_results):
            print(f"\n=== 第 {gen_idx + 1} 代 ===")
            for i, result in enumerate(gen_results):
                status = "成功" if result.get('success', False) else f"失败: {result.get('error', '未知错误')}"
                feasible = "可行" if result.get('feasible', False) else "不可行"
                print(f"个体 {i + 1}: {status} | {feasible}")
                if result.get('success', False):
                    print(f" 参数: "
                          f"苯塔RR={result['params']['RR_benzene']:.4f}, DF={result['params']['DF_benzene']:.4f} | "
                          f"甲苯塔RR={result['params']['RR_toluene']:.4f}, DF={result['params']['DF_toluene']:.4f} | "
                          f"二甲苯塔RR={result['params']['RR_xylene']:.4f}, DF={result['params']['DF_xylene']:.4f}")
                    print(f" 结果: "
                          f"收率={result['yield_total']:.2f}%, "
                          f"能耗={result['energy_total']:.2f}kW | "
                          f"纯度: 苯={result['purities']['benzene']:.2f}%, "
                          f"纯度: 塔顶甲苯={result['purities']['top_toluene']:.2f}%, "
                          f"甲苯={result['purities']['toluene']:.2f}%, "
                          f"二甲苯={result['purities']['xylene']:.2f}%")
                print(f" 耗时: {result.get('execution_time', 0):.2f}s")

        # 找到所有可行解
        feasible_solutions = []
        for gen_results in problem.all_results:
            for result in gen_results:
                if result.get('success', False) and result.get('feasible', False):
                    feasible_solutions.append(result)

        if not feasible_solutions:
            print("\n警告: 未找到满足纯度约束的可行解!")
            best_yield_solution = None
            best_energy_solution = None
        else:
            # 最高收率解
            best_yield_solution = max(feasible_solutions, key=lambda x: x['yield_total'])
            # 最低能耗解
            best_energy_solution = min(feasible_solutions, key=lambda x: x['energy_total'])

            print("\n最佳可行解 - 最高收率:")
            print(f"来自第 {best_yield_solution['generation']} 代, 个体 {best_yield_solution['individual'] + 1}")
            print(
                f"苯塔: RR={best_yield_solution['params']['RR_benzene']:.4f}, DF={best_yield_solution['params']['DF_benzene']:.4f}")
            print(
                f"甲苯塔: RR={best_yield_solution['params']['RR_toluene']:.4f}, DF={best_yield_solution['params']['DF_toluene']:.4f}")
            print(
                f"二甲苯塔: RR={best_yield_solution['params']['RR_xylene']:.4f}, DF={best_yield_solution['params']['DF_xylene']:.4f}")
            print(f"收率={best_yield_solution['yield_total']:.2f}%, 能耗={best_yield_solution['energy_total']:.2f}kW")
            print(f"纯度: 苯={best_yield_solution['purities']['benzene']:.2f}%, "
                  f"塔顶甲苯={best_yield_solution['purities']['top_toluene']:.2f}%"
                  f"甲苯={best_yield_solution['purities']['toluene']:.2f}%, "
                  f"二甲苯={best_yield_solution['purities']['xylene']:.2f}%")

            print("\n最佳可行解 - 最低能耗:")
            print(f"来自第 {best_energy_solution['generation']} 代, 个体 {best_energy_solution['individual'] + 1}")
            print(
                f"苯塔: RR={best_energy_solution['params']['RR_benzene']:.4f}, DF={best_energy_solution['params']['DF_benzene']:.4f}")
            print(
                f"甲苯塔: RR={best_energy_solution['params']['RR_toluene']:.4f}, DF={best_energy_solution['params']['DF_toluene']:.4f}")
            print(
                f"二甲苯塔: RR={best_energy_solution['params']['RR_xylene']:.4f}, DF={best_energy_solution['params']['DF_xylene']:.4f}")
            print(f"收率={best_energy_solution['yield_total']:.2f}%, 能耗={best_energy_solution['energy_total']:.2f}kW")
            print(f"纯度: 苯={best_energy_solution['purities']['benzene']:.2f}%, "
                  f"塔顶甲苯={best_energy_solution['purities']['top_toluene']:.2f}%"
                  f"甲苯={best_energy_solution['purities']['toluene']:.2f}%, "
                  f"二甲苯={best_energy_solution['purities']['xylene']:.2f}%")

            # 保存最佳参数到文件
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            with open(f'best_parameters_{timestamp}.txt', 'w') as f:
                f.write("最佳可行解 - 最高收率:\n")
                f.write(f"苯塔回流比: {best_yield_solution['params']['RR_benzene']:.6f}\n")
                f.write(f"苯塔馏出比: {best_yield_solution['params']['DF_benzene']:.6f}\n")
                f.write(f"甲苯塔回流比: {best_yield_solution['params']['RR_toluene']:.6f}\n")
                f.write(f"甲苯塔馏出比: {best_yield_solution['params']['DF_toluene']:.6f}\n")
                f.write(f"二甲苯塔回流比: {best_yield_solution['params']['RR_xylene']:.6f}\n")
                f.write(f"二甲苯塔馏出比: {best_yield_solution['params']['DF_xylene']:.6f}\n")
                f.write(f"总收率: {best_yield_solution['yield_total']:.2f}%\n")
                f.write(f"总能耗: {best_yield_solution['energy_total']:.2f} kW\n\n")

                f.write("最佳可行解 - 最低能耗:\n")
                f.write(f"苯塔回流比: {best_energy_solution['params']['RR_benzene']:.6f}\n")
                f.write(f"苯塔馏出比: {best_energy_solution['params']['DF_benzene']:.6f}\n")
                f.write(f"甲苯塔回流比: {best_energy_solution['params']['RR_toluene']:.6f}\n")
                f.write(f"甲苯塔馏出比: {best_energy_solution['params']['DF_toluene']:.6f}\n")
                f.write(f"二甲苯塔回流比: {best_energy_solution['params']['RR_xylene']:.6f}\n")
                f.write(f"二甲苯塔馏出比: {best_energy_solution['params']['DF_xylene']:.6f}\n")
                f.write(f"总收率: {best_energy_solution['yield_total']:.2f}%\n")
                f.write(f"总能耗: {best_energy_solution['energy_total']:.2f} kW\n")

            print(f"最佳参数已保存到 best_parameters_{timestamp}.txt")

        # 帕累托前沿分析
        if res['success'] and 'optPop' in res and res['optPop'].sizes > 0:
            print("\n优化成功! 帕累托前沿分析:")
            pareto_front = res['optPop'].ObjV

            # 反归一化目标值
            pareto_front[:, 0] *= problem.yield_norm  # 收率
            pareto_front[:, 1] = pareto_front[:, 1] * problem.energy_norm  # 能耗

            # 绘制高质量帕累托前沿
            plot_pareto_front(pareto_front, best_yield_solution, best_energy_solution)

            # 绘制变量分布分析
            analyze_variable_distribution(
                pareto_front,
                res['optPop'].Phen
            )
            print("\n生成分析图表...")
            plot_hypervolume_convergence(problem.hypervolume_history)
            plot_objective_trends(problem.max_yield_history, problem.min_energy_history)
            plot_feasible_ratio(problem.feasible_ratio_history)

            # 性能统计
        total_time = algorithm.passTime if hasattr(algorithm, 'passTime') else 0
        print(f"\n{'=' * 50}")
        print(f"优化完成! 总耗时: {total_time:.2f}秒")
        print(f"总评估次数: {problem.total_evals}")
        print(f"成功评估率: {problem.successful_evals / problem.total_evals * 100:.2f}%")
        if feasible_solutions:
            print(f"可行解数量: {len(feasible_solutions)}")
        print(f"超体积历史记录: {problem.hypervolume_history}")

        # 安全访问pareto_front变量
        if 'pareto_front' in locals():
            print(f"最终代帕累托前沿大小: {len(pareto_front)}")
        else:
            print("最终代帕累托前沿大小: 0")
        if best_yield_solution:
            print(f"最高收率: {best_yield_solution['yield_total']:.2f}%")
        if best_energy_solution:
            print(f"最低能耗: {best_energy_solution['energy_total']:.2f}kW")
        print(f"{'=' * 50}")

        # 保存完整的优化历史
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        history_filename = f'optimization_history_{timestamp}.csv'
        try:
            # 创建DataFrame保存所有评估结果
            all_results = []
            for gen_idx, gen_results in enumerate(problem.all_results):
                for result in gen_results:
                    result_data = {
                        'generation': gen_idx + 1,
                        'individual': result['individual'],
                        'success': result['success'],
                        'feasible': result.get('feasible', False),
                        'execution_time': result['execution_time'],
                        'yield_total': result.get('yield_total', 0),
                        'energy_total': result.get('energy_total', 0),
                        'benzene_purity': result.get('purities', {}).get('benzene', 0),
                        'toluene_purity': result.get('purities', {}).get('toluene', 0),
                        'xylene_purity': result.get('purities', {}).get('xylene', 0),
                        'RR_benzene': result['params']['RR_benzene'],
                        'DF_benzene': result['params']['DF_benzene'],
                        'RR_toluene': result['params']['RR_toluene'],
                        'DF_toluene': result['params']['DF_toluene'],
                        'RR_xylene': result['params']['RR_xylene'],
                        'DF_xylene': result['params']['DF_xylene'],
                        'error': result.get('error', '')
                    }
                    all_results.append(result_data)

            df = pd.DataFrame(all_results)
            df.to_csv(history_filename, index=False)
            print(f"完整优化历史已保存到 {history_filename}")
        except Exception as e:
            print(f"保存优化历史失败: {str(e)}")

        # 添加程序结束提示
        print("=" * 50)
        print("程序执行结束")
        print("=" * 50)

    except Exception as e:  # 添加异常处理
        print(f"程序运行中出现错误: {e}")
        traceback.print_exc()

