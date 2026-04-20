#---------------开始任务一模块即对CO2的储量建立模型并预估-------------
# 导入必备库（数据处理+基础计算+Excel读写）
import pandas as pd
import warnings

warnings.filterwarnings('ignore')  # 忽略无关警告，避免干扰结果


def create_excel_template(template_path="CO2区域参数模板.xlsx"):
    """
    第一步：生成Excel参数录入模板（给成员B填写区域参数用）
    :param template_path: 模板保存路径，默认保存在当前文件夹
    """
    # 定义模板列：包含“必填参数”和“说明”，确保成员B明确填写要求
    template_columns = [
        "区域名称（必填）",  # 如“华北平原”“塔里木盆地”
        "含水层类型（必填）",  # 仅支持“大”（压力无明显升高）或“小”（需压力修正）
        "面积_km2（必填）",  # 含水层水平投影面积，单位：平方公里
        "平均厚度_m（必填）",  # 含水层垂直平均厚度，单位：米
        "平均孔隙度（必填）",  # 岩石孔隙占比，小数形式（如0.2代表20%）
        "CO2孔隙占比（必填）",  # 孔隙中可存储CO2的比例，小数形式（如0.2代表20%）
        "CO2密度_kg/m3（必填）",  # 对应深度的CO2密度，单位：千克/立方米（参考NIST数据）
        "孔隙压缩系数_Pa-1（选填）",  # 仅小含水层需填，默认1e-9 Pa⁻¹（文献推荐值）
        "压力增量_MPa（选填）"  # 仅小含水层需填，默认2MPa（注入CO2后的安全压力增量）
    ]

    # 创建空模板DataFrame，添加示例行（帮助成员B理解填写格式）
    template_data = [
        ["华北平原", "大", 200000, 80, 0.2, 0.22, 750, "", ""],  # 大含水层示例（选填参数留空）
        ["塔里木盆地", "小", 300000, 100, 0.15, 0.15, 780, 1e-9, 2]  # 小含水层示例
    ]
    template_df = pd.DataFrame(template_data, columns=template_columns)

    # 保存模板到Excel
    template_df.to_excel(template_path, index=False, engine="openpyxl")
    print(f"✅ Excel参数模板已生成：{template_path}")
    print("📌 模板说明：")
    print("   1. 带“（必填）”的列必须填写，“（选填）”列仅小含水层需填")
    print("   2. 含水层类型仅支持输入“大”或“小”，其他值会报错")
    print("   3. 孔隙度、CO2孔隙占比需用小数（如20%填0.2，不可填20）\n")


def validate_input_data(input_df):
    """
    第二步：校验Excel导入的参数合法性（避免因填写错误导致计算偏差）
    :param input_df: 导入的区域参数DataFrame
    :return: 校验通过的DataFrame / 若失败则提示错误
    """
    print("🔍 开始参数合法性校验...")
    valid_data = []  # 存储校验通过的数据
    error_rows = []  # 存储校验失败的行号和原因

    # 遍历每一行数据进行校验
    for idx, row in input_df.iterrows():
        row_num = idx + 2  # Excel行号（第一行是表头，数据从第2行开始）
        errors = []  # 该行的错误列表

        # 1. 校验必填列是否为空
        required_cols = [
            "区域名称（必填）", "含水层类型（必填）", "面积_km2（必填）",
            "平均厚度_m（必填）", "平均孔隙度（必填）", "CO2孔隙占比（必填）", "CO2密度_kg/m3（必填）"
        ]
        for col in required_cols:
            if pd.isna(row[col]) or str(row[col]).strip() == "":
                errors.append(f"{col}为空")

        # 2. 校验含水层类型是否合法
        aquifer_type = str(row["含水层类型（必填）"]).strip()
        if aquifer_type not in ["大", "小"]:
            errors.append(f"含水层类型错误（仅支持“大”或“小”，当前填“{aquifer_type}”）")



        # 面积：必须为正数（平方公里）
        area = row["面积_km2（必填）"]
        # 把面积转成数值，无法转换的变成 NaN
        area = pd.to_numeric(area, errors='coerce')
        if not pd.isna(area) and (area <= 0 or area > 1e6):  # 超过100万平方公里视为异常
            errors.append(f"面积异常（需为0-1e6 km²，当前{area} km²）")

        # 厚度：必须为正数（米，深部盐⽔层厚度通常50-200米）
        thickness = row["平均厚度_m（必填）"]
        if not pd.isna(thickness) and (thickness <= 0 or thickness > 500):
            errors.append(f"平均厚度异常（需为0-500 m，当前{thickness} m）")

        # 孔隙度：0-1之间（小数）
        porosity = row["平均孔隙度（必填）"]
        if not pd.isna(porosity) and (porosity <= 0 or porosity >= 1):
            errors.append(f"孔隙度异常（需为0-1小数，当前{porosity}）")

        # CO2孔隙占比：0-1之间（小数）
        co2_ratio = row["CO2孔隙占比（必填）"]
        if not pd.isna(co2_ratio) and (co2_ratio <= 0 or co2_ratio >= 1):
            errors.append(f"CO2孔隙占比异常（需为0-1小数，当前{co2_ratio}）")

        # CO2密度：合理范围（深部盐⽔层通常600-900 kg/m³）
        co2_density = row["CO2密度_kg/m3（必填）"]
        if not pd.isna(co2_density) and (co2_density < 600 or co2_density > 900):
            errors.append(f"CO2密度异常（需为600-900 kg/m³，当前{co2_density} kg/m³）")

        # 4. 小含水层需校验选填参数（若为空则用默认值，若填则需合法）
        if aquifer_type == "小":
            # 孔隙压缩系数：默认1e-9 Pa⁻¹，若填写则需为正数
            cp = row["孔隙压缩系数_Pa-1（选填）"]
            if pd.isna(cp):
                row["孔隙压缩系数_Pa-1（选填）"] = 1e-9  # 填充默认值
            elif cp <= 0 or cp > 1e-8:
                errors.append(f"孔隙压缩系数异常（需为0-1e-8 Pa⁻¹，当前{cp} Pa⁻¹）")

            # 压力增量：默认2MPa，若填写则需为正数且≤5MPa（安全上限）
            delta_p = row["压力增量_MPa（选填）"]
            if pd.isna(delta_p):
                row["压力增量_MPa（选填）"] = 2  # 填充默认值
            elif delta_p <= 0 or delta_p > 5:
                errors.append(f"压力增量异常（需为0-5 MPa，当前{delta_p} MPa）")

        # 汇总校验结果
        if len(errors) == 0:
            valid_data.append(row)  # 校验通过，加入有效数据
        else:
            error_rows.append(f"第{row_num}行（{row['区域名称（必填）']}）：{'; '.join(errors)}")

    # 输出校验报告
    if len(error_rows) > 0:
        print("❌ 以下行校验失败，需修正后重新导入：")
        for err in error_rows:
            print(f"   - {err}")
        return None  # 校验失败，返回空
    else:
        print(f"✅ 所有{len(valid_data)}行数据校验通过，可进行储量计算\n")
        return pd.DataFrame(valid_data)  # 校验通过，返回有效DataFrame


def calculate_single_area_reserve(valid_df, output_path="单区域储量计算结果.xlsx"):
    """
    第三步：自动计算单区域CO2储量（区分大/小含水层公式）
    :param valid_df: 校验通过的参数DataFrame
    :param output_path: 计算结果保存路径
    :return: 含计算结果的DataFrame
    """
    print("📊 开始单区域储量计算...")
    # 复制有效数据，避免修改原数据
    result_df = valid_df.copy()

    # 定义核心计算公式（单位统一：最终储量单位为“亿吨”，1亿吨=1e8吨）
    def calculate_reserve(row):
        # 1. 基础参数转换（统一单位）
        area_m2 = row["面积_km2（必填）"] * 1e6  # 平方公里 → 平方米（1km²=1e6m²）
        thickness_m = row["平均厚度_m（必填）"]  # 厚度：米（无需转换）
        porosity = row["平均孔隙度（必填）"]  # 孔隙度：小数（无需转换）
        co2_ratio = row["CO2孔隙占比（必填）"]  # CO2孔隙占比：小数（无需转换）
        co2_density = row["CO2密度_kg/m3（必填）"]  # CO2密度：kg/m³（无需转换）

        # 2. 计算总孔隙体积（m³）
        total_pore_volume = area_m2 * thickness_m * porosity

        # 3. 区分大/小含水层计算储量
        aquifer_type = row["含水层类型（必填）"]
        if aquifer_type == "大":
            # 大含水层公式：Q = 总孔隙体积 × CO2占比 × 密度 → 转换为亿吨
            co2_mass_ton = (total_pore_volume * co2_ratio * co2_density) / 1000  # kg → 吨（1吨=1000kg）
            co2_mass_100mt = co2_mass_ton / 1e8  # 吨 → 亿吨（1亿吨=1e8吨）
            return co2_mass_100mt, "大含水层公式（无压力修正）"

        elif aquifer_type == "小":
            # 小含水层公式：Q = 修正后孔隙体积 × CO2占比 × 密度
            cp = row["孔隙压缩系数_Pa-1（选填）"]  # 孔隙压缩系数：Pa⁻¹
            delta_p = row["压力增量_MPa（选填）"] * 1e6  # MPa → Pa（1MPa=1e6Pa）
            # 压力修正后的孔隙体积
            corrected_pore_volume = total_pore_volume * (1 - cp * delta_p)
            # 计算储量（转换为亿吨）
            co2_mass_ton = (corrected_pore_volume * co2_ratio * co2_density) / 1000
            co2_mass_100mt = co2_mass_ton / 1e8
            return co2_mass_100mt, "小含水层公式（含压力修正）"

    # 批量计算每个区域的储量和所用公式
    calculate_results = result_df.apply(calculate_reserve, axis=1, result_type="expand")
    result_df["CO2储量_亿吨"] = calculate_results[0].round(2)  # 保留2位小数，便于阅读
    result_df["所用计算公式"] = calculate_results[1]

    # 计算全国总储量（可选，若导入多区域数据则自动汇总）
    total_reserve = result_df["CO2储量_亿吨"].sum()
    print(f"📈 计算完成！")
    print(
        f"   - 单区域最大储量：{result_df['CO2储量_亿吨'].max():.2f} 亿吨（{result_df.loc[result_df['CO2储量_亿吨'].idxmax(), '区域名称（必填）']}）")
    print(
        f"   - 单区域最小储量：{result_df['CO2储量_亿吨'].min():.2f} 亿吨（{result_df.loc[result_df['CO2储量_亿吨'].idxmin(), '区域名称（必填）']}）")
    print(f"   - 所有区域总储量：{total_reserve:.2f} 亿吨\n")

    # 保存结果到Excel（包含原始参数+计算结果，方便成员C写入论文）
    result_df.to_excel(output_path, index=False, engine="openpyxl")
    print(f"💾 计算结果已保存：{output_path}")
    return result_df
#任务一模块结束
# ------------------- 任务二：CO₂密度敏感性分析（独立模块） -------------------

def co2_density_sensitivity(valid_df, base_rho=750, rho_range=[600, 675, 750, 825, 850],
                            save_fig_path="密度敏感性分析图.png"):
    """
    功能：分析CO₂密度对储量的敏感性，生成敏感性系数表和折线图
    :param valid_df: 校验通过的参数DataFrame（任务一的输出）
    :param base_rho: 基准密度（默认750kg/m³，参考NIST数据）
    :param rho_range: 密度变化范围（覆盖中国盐⽔层埋深对应的密度区间）
    :param save_fig_path: 敏感性分析图保存路径
    :return: 敏感性分析结果表（DataFrame）
    """
    import matplotlib.pyplot as plt
    plt.rcParams['font.sans-serif'] = ['SimHei', 'Arial Unicode MS']
    plt.rcParams['axes.unicode_minus'] = False

    print("\n📊 开始CO₂密度敏感性分析...")
    # 选择第一个区域作为分析示例（可修改index=0为其他区域）
    sample_area = valid_df.iloc[0]
    area_name = sample_area["区域名称（必填）"]
    print(f"   - 分析示例区域：{area_name}")

    # 存储不同密度下的储量结果
    sensitivity_data = []
    base_reserve = None  # 基准密度对应的储量

    # 计算每个密度对应的储量
    for rho in rho_range:
        # 复制示例区域数据，仅修改CO₂密度
        temp_data = sample_area.copy()
        temp_data["CO2密度_kg/m3（必填）"] = rho

        # 调用任务一的计算逻辑，获取该密度下的储量
        if temp_data["含水层类型（必填）"] == "大":
            area_m2 = temp_data["面积_km2（必填）"] * 1e6
            total_pore = area_m2 * temp_data["平均厚度_m（必填）"] * temp_data["平均孔隙度（必填）"]
            reserve = (total_pore * temp_data["CO2孔隙占比（必填）"] * rho) / (1000 * 1e8)  # 转换为亿吨
        else:
            area_m2 = temp_data["面积_km2（必填）"] * 1e6
            total_pore = area_m2 * temp_data["平均厚度_m（必填）"] * temp_data["平均孔隙度（必填）"]
            cp = temp_data["孔隙压缩系数_Pa-1（选填）"] if not pd.isna(temp_data["孔隙压缩系数_Pa-1（选填）"]) else 1e-9
            delta_p = temp_data["压力增量_MPa（选填）"] * 1e6 if not pd.isna(temp_data["压力增量_MPa（选填）"]) else 2e6
            corrected_pore = total_pore * (1 - cp * delta_p)
            reserve = (corrected_pore * temp_data["CO2孔隙占比（必填）"] * rho) / (1000 * 1e8)

        # 强制检查基准密度，确保base_reserve被赋值
        if abs(rho - base_rho) < 1e-9:  # 用浮点数精度检查替代直接相等判断
            base_reserve = reserve
            relative_rho = 0.0
            relative_reserve = 0.0
            sensitivity_coef = "-"
        else:
            # 新的检查逻辑（宽松匹配）
            if base_reserve is None:
                # 手动检查基准密度是否在rho_range中（允许浮点数误差）
                found = any(abs(r - base_rho) < 1e-9 for r in rho_range)
                if not found:
                    raise ValueError(f"基准密度{base_rho}未在rho_range中找到，请检查参数")
                else:
                    # 如果实际存在但未被正确识别，强制计算基准储量
                    base_reserve = (total_pore * temp_data["CO2孔隙占比（必填）"] * base_rho) / (1000 * 1e8)

            relative_rho = (rho - base_rho) / base_rho * 100
            relative_reserve = (reserve - base_reserve) / base_reserve * 100
            sensitivity_coef = round(relative_reserve / relative_rho, 2) if relative_rho != 0 else 0

        # 存入结果列表 - 这个append应该在for循环内部，每个密度都保存一次
        sensitivity_data.append([
            rho, reserve, round(relative_rho, 2),
            round(relative_reserve, 2), sensitivity_coef
        ])

    # 生成敏感性分析结果表
    sensitivity_df = pd.DataFrame(
        sensitivity_data,
        columns=["CO2密度(kg/m³)", "储量(亿吨)", "密度相对变化率(%)", "储量相对变化率(%)", "敏感性系数"]
    )

    # 绘制敏感性分析折线图
    plt.figure(figsize=(10, 6))
    # 绘制折线（带圆点标记）
    plt.plot(sensitivity_df["CO2密度(kg/m³)"], sensitivity_df["储量(亿吨)"],
             marker='o', linewidth=2.5, color='#ff7f0e', markersize=8)

    # 标记基准点（红色突出）
    base_idx = sensitivity_df[
        abs(sensitivity_df["CO2密度(kg/m³)"] - base_rho) < 1e-9
        ].index.tolist()

    # 增加安全检查，避免索引不存在
    if not base_idx:
        # 如果没找到，直接使用rho_range中基准密度的位置
        base_pos = rho_range.index(base_rho)
        base_idx = [base_pos]

    base_idx = base_idx[0]  # 取第一个匹配的索引
    plt.scatter(base_rho, base_reserve, color='red', s=150, zorder=5)
    plt.annotate(f'基准点\n({base_rho}kg/m³, {base_reserve:.2f}亿吨)',
                 xy=(base_rho, base_reserve), xytext=(base_rho + 20, base_reserve - 0.5),
                 arrowprops=dict(arrowstyle='->', color='red', linewidth=2),
                 fontsize=11, fontweight='bold')

    # 设置图表格式（适配论文要求）
    plt.title(f'{area_name} CO₂密度敏感性分析', fontsize=14, fontweight='bold', pad=20)
    plt.xlabel('CO₂密度 (kg/m³)', fontsize=12)
    plt.ylabel('CO₂储量 (亿吨)', fontsize=12)
    plt.grid(True, alpha=0.3, linestyle='--')
    plt.xticks(rho_range, fontsize=10)

    # 在每个点上方标注敏感性系数
    for i, row in sensitivity_df.iterrows():
        if row["敏感性系数"] != "-":
            plt.text(row["CO2密度(kg/m³)"], row["储量(亿吨)"] + 0.2,
                     f'S={row["敏感性系数"]}', ha='center', va='bottom', fontsize=10)

    plt.tight_layout()
    plt.savefig(save_fig_path, dpi=300, bbox_inches='tight')  # 高清保存，避免标签截断
    plt.close()

    # 输出分析结果
    print(f"✅ 敏感性分析完成！")
    print(f"   - 敏感性系数表：")
    print(sensitivity_df.to_string(index=False))
    print(f"   - 分析图已保存：{save_fig_path}")
    print(f"   - 关键结论：CO₂密度与储量呈完全正相关（敏感性系数≈1.0），密度每变化1%，储量同步变化1%")

    # 保存敏感性分析表到Excel
    sensitivity_df.to_excel("CO2密度敏感性分析结果.xlsx", index=False, engine="openpyxl")
    print(f"   - 敏感性分析表已保存：CO2密度敏感性分析结果.xlsx\n")
    return sensitivity_df


# ------------------- 主程序：按流程执行（点击运行即可） -------------------
if __name__ == "__main__":
    # 1. 生成Excel参数模板（第一次运行时执行，后续可注释）
    #create_excel_template()

    # 2. 导入已填写的Excel参数（需将“your_input_file.xlsx”替换为实际文件路径）
    input_file = "ｓｈｕｊｖ.xlsx"  # 这里用生成的模板举例，实际需替换为成员B填写后的文件
    try:
        input_df = pd.read_excel(input_file, engine="openpyxl")
        # 新增：把面积列转成数值，无法转换的变成 NaN
        input_df["面积_km2（必填）"] = pd.to_numeric(input_df["面积_km2（必填）"], errors='coerce')
        print(f"📥 成功导入参数文件：{input_file}")
    except FileNotFoundError:
        print(f"❌ 未找到文件：{input_file}，请检查文件路径是否正确！")
        exit()  # 文件不存在，退出程序

    # 3. 校验参数合法性
    valid_df = validate_input_data(input_df)
    if valid_df is None:
        exit()  # 校验失败，退出程序

    # 4. 计算单区域储量并输出结果
    result_df = calculate_single_area_reserve(valid_df)

    # 5. 打印前3行结果预览（方便快速查看）
    print("\n📋 结果预览（前3行）：")
    preview_cols = ["区域名称（必填）", "含水层类型（必填）", "CO2储量_亿吨", "所用计算公式"]
    print(result_df[preview_cols].head(3).to_string(index=False))
    # ------------------- 主程序：调用任务二代码（追加到任务一主程序后） -------------------
    if __name__ == "__main__":
        # （任务一代码保持不变，在末尾追加以下代码）


        # 调用函数时，确保 rho_range 包含 base_rho（默认750）
        sensitivity_result = co2_density_sensitivity(
            valid_df,
            rho_range=[600, 675, 750, 825, 850]  # 必须包含 750
        )

        # 6. 输出最终完成报告
        print("🎉 任务二执行完成！生成文件清单：")
        final_files = [
            "密度敏感性分析图.png（任务二图表）",
            "CO2密度敏感性分析结果.xlsx（任务二结果）"
        ]
        for i, file in enumerate(final_files, 1):
            print(f"   {i}. {file}")
        print("\n💡 下一步：将任务二结果文件与任务一结果合并，提交完整支撑材料。")