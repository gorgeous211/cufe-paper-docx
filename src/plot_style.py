"""《统计研究》规范 Matplotlib 绘图样式封装模块。

严格落实《统计研究》基本版式（2022）全部 13 条图形规范：
1. 封闭矩形内框，去除外边框；
2. 刻度朝内，上框线与右框线无刻度；
3. 图例置于框内空白处且无边框；
4. 纵坐标单位置于封闭图内左上角，横坐标单位置于封闭图内右下角；
5. 曲线仅以纯黑不同线型区分，线宽 <= 1 磅，严禁 marker 与彩色；
6. 横坐标网格虚线不超过 6 条（可关闭）；
7. 横纵坐标刻度均分；
8. 所有线条（边框、曲线、网格线）采用细线；
9. 中文标签平排；
10. 图中文字和数字平排，使用 6 号（7.5 pt）宋体（西文 Times New Roman）；
11. 坐标底色纯白；
12. 去掉外边框、加内边框；
13. 内置标准图幅预设（single / two / three / six / nine），300 DPI 导出。
"""

from __future__ import annotations

from pathlib import Path
from typing import Tuple

import matplotlib as mpl
import matplotlib.pyplot as plt
import numpy as np
from cycler import cycler
from matplotlib.axes import Axes
from matplotlib.figure import Figure
from matplotlib.ticker import MaxNLocator

CM_TO_INCH = 1.0 / 2.54

SIZE_PRESETS_CM: dict[str, Tuple[float, float]] = {
    "single": (12.0, 4.0),
    "two": (5.5, 4.0),
    "three": (4.0, 3.5),
    "six": (4.0, 3.0),
    "nine": (4.0, 3.0),
}

# 6 号字 = 7.5 pt
FONT_SIZE_6 = 7.5

# 纯黑多线型循环（严禁彩色与 marker）
LINE_CYCLE = cycler(color=["#000000"]) * cycler(
    linestyle=[
        "-",
        "--",
        ":",
        "-.",
        (0, (5, 2)),
        (0, (3, 1, 1, 1)),
    ]
)


def apply_tj_style() -> None:
    """应用《统计研究》全局 Matplotlib rcParams 样式。"""
    mpl.rcParams.update(
        {
            "font.family": ["SimSun", "Times New Roman", "NSimSun"],
            "font.sans-serif": ["SimSun", "Times New Roman", "NSimSun"],
            "font.serif": ["SimSun", "Times New Roman"],
            "axes.unicode_minus": False,
            "font.size": FONT_SIZE_6,
            "axes.titlesize": FONT_SIZE_6,
            "axes.labelsize": FONT_SIZE_6,
            "xtick.labelsize": FONT_SIZE_6,
            "ytick.labelsize": FONT_SIZE_6,
            "legend.fontsize": FONT_SIZE_6,
            "figure.facecolor": "white",
            "axes.facecolor": "white",
            "savefig.facecolor": "white",
            "savefig.edgecolor": "none",
            "axes.edgecolor": "#000000",
            "axes.linewidth": 0.5,
            "axes.prop_cycle": LINE_CYCLE,
            "lines.linewidth": 0.8,
            "lines.marker": "None",
            "lines.markersize": 0,
            "xtick.direction": "in",
            "ytick.direction": "in",
            "xtick.top": False,
            "ytick.right": False,
            "xtick.bottom": True,
            "ytick.left": True,
            "xtick.major.width": 0.5,
            "ytick.major.width": 0.5,
            "xtick.major.size": 2.5,
            "ytick.major.size": 2.5,
            "legend.frameon": False,
            "legend.borderpad": 0.2,
            "legend.handlelength": 2.0,
            "legend.handletextpad": 0.4,
            "axes.grid": False,
            "grid.linestyle": "--",
            "grid.linewidth": 0.4,
            "grid.color": "#555555",
            "grid.alpha": 0.8,
            "figure.dpi": 300,
            "savefig.dpi": 300,
        }
    )


def create_figure(
    preset: str = "single",
    size_cm: Tuple[float, float] | None = None,
) -> Tuple[Figure, Axes]:
    """创建符合《统计研究》尺寸与框线规范的画布与坐标轴。"""
    apply_tj_style()
    if size_cm is None:
        if preset not in SIZE_PRESETS_CM:
            raise ValueError(
                f"未知图幅预设 '{preset}'，可选: {list(SIZE_PRESETS_CM.keys())}"
            )
        w_cm, h_cm = SIZE_PRESETS_CM[preset]
    else:
        w_cm, h_cm = size_cm

    fig, ax = plt.subplots(
        figsize=(w_cm * CM_TO_INCH, h_cm * CM_TO_INCH),
        dpi=300,
    )
    fig.patch.set_facecolor("white")
    fig.patch.set_edgecolor("none")
    ax.set_facecolor("white")

    for spine in ("top", "bottom", "left", "right"):
        ax.spines[spine].set_visible(True)
        ax.spines[spine].set_color("#000000")
        ax.spines[spine].set_linewidth(0.5)

    ax.tick_params(
        axis="both",
        which="both",
        direction="in",
        top=False,
        right=False,
        left=True,
        bottom=True,
        width=0.5,
        length=2.5,
        labelsize=FONT_SIZE_6,
    )
    return fig, ax


def configure_axes(
    ax: Axes,
    *,
    ylabel_unit: str = "",
    xlabel_unit: str = "",
    nx_ticks: int = 5,
    ny_ticks: int = 5,
    show_x_grid: bool = True,
    pad_top_ratio: float = 0.14,
) -> None:
    """配置均分刻度、框内单位标注及不超过 6 条的横坐标网格虚线。"""
    ax.xaxis.set_major_locator(MaxNLocator(nbins=min(nx_ticks, 5), steps=[1, 2, 5, 10]))
    ax.yaxis.set_major_locator(MaxNLocator(nbins=ny_ticks, steps=[1, 2, 5, 10]))

    for label in ax.get_xticklabels() + ax.get_yticklabels():
        label.set_rotation(0)
        label.set_fontsize(FONT_SIZE_6)

    if show_x_grid:
        ax.xaxis.grid(True, linestyle="--", linewidth=0.4, color="#666666")
        ax.yaxis.grid(False)
    else:
        ax.grid(False)

    if pad_top_ratio > 0:
        ymin, ymax = ax.get_ylim()
        span = ymax - ymin
        if span > 0:
            ax.set_ylim(ymin, ymax + span * pad_top_ratio)

    if ylabel_unit:
        ax.text(
            0.02,
            0.95,
            ylabel_unit,
            transform=ax.transAxes,
            ha="left",
            va="top",
            fontsize=FONT_SIZE_6,
            color="#000000",
        )
    if xlabel_unit:
        ax.text(
            0.98,
            0.04,
            xlabel_unit,
            transform=ax.transAxes,
            ha="right",
            va="bottom",
            fontsize=FONT_SIZE_6,
            color="#000000",
        )


def add_legend(ax: Axes, loc: str = "upper right", **kwargs) -> None:
    """在封闭图框内添加无边框纯黑图例。"""
    kwargs.setdefault("frameon", False)
    kwargs.setdefault("fontsize", FONT_SIZE_6)
    kwargs.setdefault("loc", loc)
    ax.legend(**kwargs)


def save_figure(fig: Figure, output_path: str | Path, dpi: int = 300) -> Path:
    """以 300 DPI 纯白底色、无外框保存高清图像。"""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(
        path,
        dpi=dpi,
        facecolor="white",
        edgecolor="none",
        bbox_inches="tight",
        pad_inches=0.03,
    )
    plt.close(fig)
    return path


def run_smoke_test(output_path: str | Path = "outputs/figures/_smoke_test.png") -> Path:
    """生成最小冒烟测试折线图，验证中文字体与 13 条规范渲染。"""
    x = np.array([2019, 2020, 2021, 2022, 2023, 2024])
    y1 = np.array([4.2, 4.8, 5.1, 4.9, 5.6, 6.1])
    y2 = np.array([3.6, 3.9, 4.3, 4.4, 4.7, 5.0])

    fig, ax = create_figure(preset="single")
    ax.plot(x, y1, linestyle="-", linewidth=0.8, color="#000000", label="综合评价指数")
    ax.plot(x, y2, linestyle="--", linewidth=0.8, color="#000000", label="基准对照序列")
    ax.set_xticks(x)
    ax.set_ylim(3.0, 6.5)
    configure_axes(
        ax,
        ylabel_unit="（%）",
        xlabel_unit="（年份）",
        nx_ticks=5,
        ny_ticks=5,
        show_x_grid=True,
        pad_top_ratio=0.15,
    )
    add_legend(ax, loc="upper right", ncol=2)
    return save_figure(fig, output_path)


if __name__ == "__main__":
    saved = run_smoke_test()
    print(f"Smoke test figure saved to: {saved}")
