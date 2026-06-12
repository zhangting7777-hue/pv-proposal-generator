# -*- coding: utf-8 -*-
"""
光伏项目收益测算核心计算模块
公式经原始测算表数据验证：
  总投资(万元) = 装机容量(kW) × 单价(元/瓦) × 0.1
  年发电量(万度) = 装机容量(kW) × 年可利用小时数(h) / 10000
  年收益(万元) = 年发电量 × 国网电价 × (0.55 + 0.45 × 消纳比例)
  首年衰减2%，第2-25年每年衰减0.3%
"""


def calc_proposal(capacity_kw, unit_price, grid_price=0.73,
                 annual_hours=1200, utilization=0.95,
                 scheme="阵列式"):
    """
    capacity_kw : 装机容量（kW）
    unit_price  : 投资单价（元/瓦）
    grid_price : 国网平均电价（元/度）
    annual_hours: 年可利用小时数（h）
    utilization : 业主实际消纳比例（0~1）
    scheme     : "阵列式" 或 "阳光棚"
    """
    total_invest = capacity_kw * unit_price * 0.1          # 万元
    annual_gen = capacity_kw * annual_hours / 10000.0       # 万度

    annual_rev = annual_gen * grid_price * (0.55 + 0.45 * utilization)
    payback = total_invest / annual_rev if annual_rev > 0 else 0

    years = []
    eff = 1.0
    cum = 0.0
    for y in range(1, 26):
        if y == 1:
            eff = 0.98
        else:
            eff *= 0.997
        gen = annual_gen * eff
        rev = gen * grid_price * (0.55 + 0.45 * utilization)
        self_use = gen * utilization
        cum += rev
        years.append({
            "year": y,
            "gen": gen,
            "self_use": self_use,
            "rev": rev,
            "cum_rev": cum,
        })

    cum25 = years[-1]["cum_rev"]

    # 减排估算（标准煤/CO2，按总发电量）
    total_gen_25 = sum(y["gen"] for y in years)
    coal_saved = total_gen_25 * 10000 * 0.328 / 1000   # 吨标准煤
    co2_saved = total_gen_25 * 10000 * 0.997 / 1000    # 吨CO2

    return {
        "capacity_kw": capacity_kw,
        "unit_price": unit_price,
        "grid_price": grid_price,
        "annual_hours": annual_hours,
        "utilization": utilization,
        "scheme": scheme,
        "total_invest": total_invest,
        "annual_gen": annual_gen,
        "annual_rev": annual_rev,
        "payback": payback,
        "cum25": cum25,
        "years": years,
        "coal_saved": coal_saved,
        "co2_saved": co2_saved,
    }


if __name__ == "__main__":
    # 自检：162.54kW / 2.4元瓦 应得 总价39.0万 发电19.5万度
    d = calc_proposal(162.54, 2.4, 0.73, 1200, 0.95, "阵列式")
    print(f"总投资: {d['total_invest']:.1f} 万元 (期望 ~39.0)")
    print(f"年发电量: {d['annual_gen']:.1f} 万度 (期望 ~19.5)")
    print(f"年收益(消纳95%): {d['annual_rev']:.1f} 万元 (期望 ~13.9)")
    print(f"回本周期: {d['payback']:.2f} 年 (期望 ~2.80)")

    d2 = calc_proposal(162.54, 2.4, 0.73, 1200, 0.50, "阵列式")
    print(f"\n年收益(消纳50%): {d2['annual_rev']:.1f} 万元 (期望 ~11.0)")
    print(f"回本周期: {d2['payback']:.2f} 年 (期望 ~3.54)")
