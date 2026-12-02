from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd


ROOT = Path(__file__).resolve().parent
RESULTS = ROOT / ".tmp" / "multiple-test" / "student-results" / "session-01"
OUT = ROOT / ".tmp" / "journal-figures"
OUT.mkdir(parents=True, exist_ok=True)

TEAL = "#287F8E"
BLUE = "#2E5F8A"
ORANGE = "#B96937"
GREY = "#AEB8C2"
DARK = "#111827"
GRID = "#D9DDE2"


def style_axis(ax):
    ax.set_facecolor("white")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(DARK)
    ax.spines["bottom"].set_color(DARK)
    ax.tick_params(colors=DARK, labelsize=9)
    ax.grid(axis="both", color=GRID, linewidth=0.7, zorder=0)


def panel_label(ax, label):
    ax.text(
        -0.15, 1.06, label, transform=ax.transAxes, fontsize=11, fontweight="bold",
        color="white", va="center", ha="center",
        bbox={"boxstyle": "square,pad=0.25", "facecolor": "black", "edgecolor": "black"},
        clip_on=False,
    )


def negative_log10(values):
    return -np.log10(np.clip(values.to_numpy(float), np.finfo(float).tiny, 1.0))


def figure_2_discovery_landscape(discovery, locked):
    y = negative_log10(discovery["raw"])
    x = discovery["delta_AML_minus_ALL"].to_numpy(float)
    bh = discovery["bh"].to_numpy(float) <= 0.05
    bonf = discovery["bonferroni"].to_numpy(float) <= 0.05
    locked_mask = discovery["probe"].isin(locked["probe"]).to_numpy()

    fig, axes = plt.subplots(1, 2, figsize=(10.8, 4.45), gridspec_kw={"width_ratios": [1.2, 1]})
    fig.patch.set_facecolor("white")

    ax = axes[0]
    style_axis(ax)
    ax.scatter(x[~bh], y[~bh], s=7, color=GREY, alpha=0.48, edgecolors="none", zorder=2, label="BH > 0.05")
    ax.scatter(x[bh & ~bonf], y[bh & ~bonf], s=8, color=TEAL, alpha=0.72, edgecolors="none", zorder=3, label="BH <= 0.05")
    ax.scatter(x[bonf], y[bonf], s=12, color=BLUE, alpha=0.9, edgecolors="none", zorder=4, label="Bonferroni <= 0.05")
    ax.scatter(x[locked_mask], y[locked_mask], s=28, color=ORANGE, edgecolors=DARK, linewidths=0.4, zorder=5, label="10 locked candidates")
    ax.axhline(-np.log10(0.05), color=DARK, linewidth=1, linestyle=(0, (4, 3)), zorder=1)
    ax.set_xlabel("AML - ALL mean difference")
    ax.set_ylabel("-log10 raw p value")
    ax.set_title("Discovery family: effect and significance", fontsize=12, fontweight="bold", color=DARK, pad=12)
    ax.legend(loc="upper right", fontsize=7.6, frameon=False, handletextpad=0.4, labelspacing=0.35)
    panel_label(ax, "A")

    ax = axes[1]
    style_axis(ax)
    names = ["Raw p", "BH", "Bonferroni"]
    counts = [int((discovery["raw"] <= 0.05).sum()), int((discovery["bh"] <= 0.05).sum()), int((discovery["bonferroni"] <= 0.05).sum())]
    bars = ax.bar(names, counts, color=[GREY, TEAL, BLUE], width=0.56, zorder=3)
    ax.set_ylabel("Discoveries among 7,129 probes")
    ax.set_title("Discovery counts by decision rule", fontsize=12, fontweight="bold", color=DARK, pad=12)
    ax.set_ylim(0, max(counts) * 1.18)
    for bar, value in zip(bars, counts):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + max(counts) * 0.025, f"{value:,}", ha="center", va="bottom", fontsize=10, color=DARK)
    panel_label(ax, "B")

    fig.tight_layout(w_pad=2.6)
    fig.savefig(OUT / "figure-2-discovery-landscape.png", dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def figure_3_selection_bias(selection):
    selection = selection.sort_values("raw", kind="stable").reset_index(drop=True)
    labels = [f"{i + 1}" for i in range(len(selection))]
    x = np.arange(len(selection))
    pairs = [
        ("Bonferroni adjusted p", "bonferroni", "WRONG_bonf_after_selecting_top20", BLUE),
        ("BH adjusted p", "bh", "WRONG_bh_after_selecting_top20", TEAL),
    ]
    fig, axes = plt.subplots(2, 1, figsize=(10.7, 6.35), sharex=True)
    fig.patch.set_facecolor("white")

    for index, (title, full_col, post_col, color) in enumerate(pairs):
        ax = axes[index]
        style_axis(ax)
        full = negative_log10(selection[full_col])
        post = negative_log10(selection[post_col])
        for xpos, y_full, y_post in zip(x, full, post):
            ax.plot([xpos, xpos], [y_full, y_post], color=GRID, linewidth=1.25, zorder=1)
        ax.scatter(x, full, color=color, s=31, zorder=3, label="Full 7,129-probe family")
        ax.scatter(x, post, facecolors="white", edgecolors=ORANGE, linewidths=1.2, s=34, zorder=4, label="Post hoc 20-probe family")
        ax.set_ylabel("-log10 adjusted p")
        ax.set_title(title, fontsize=12, fontweight="bold", color=DARK, pad=10)
        ax.legend(loc="upper right", fontsize=8, frameon=False, handletextpad=0.4)
        panel_label(ax, "A" if index == 0 else "B")

    axes[-1].set_xlabel("Rank by raw p value among selected top 20 probes")
    axes[-1].set_xticks(x)
    axes[-1].set_xticklabels(labels)
    fig.tight_layout(h_pad=2.3)
    fig.savefig(OUT / "figure-3-selection-bias.png", dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def figure_4_holdout_effects(replication):
    df = replication.copy()
    df["rank"] = np.arange(len(df))
    df = df.sort_values("delta_AML_minus_ALL", ascending=True).reset_index(drop=True)
    y = np.arange(len(df))
    colors = np.where(df["replicated"].to_numpy(bool), BLUE, GREY)
    fig, axes = plt.subplots(1, 2, figsize=(10.9, 5.8), sharey=True)
    fig.patch.set_facecolor("white")

    specs = [
        ("Discovery set", "discovery_delta", None, None),
        ("Holdout set", "delta_AML_minus_ALL", "ci95_low", "ci95_high"),
    ]
    for i, (title, estimate_col, lower_col, upper_col) in enumerate(specs):
        ax = axes[i]
        style_axis(ax)
        estimates = df[estimate_col].to_numpy(float)
        if lower_col:
            lower = df[lower_col].to_numpy(float)
            upper = df[upper_col].to_numpy(float)
            ax.hlines(y, lower, upper, color=colors, linewidth=1.9, zorder=2)
        ax.scatter(estimates, y, s=48, color=colors, edgecolors="white", linewidths=0.5, zorder=3)
        ax.axvline(0, color=DARK, linewidth=1, linestyle=(0, (4, 3)), zorder=1)
        ax.set_xlabel("AML - ALL mean difference")
        ax.set_title(title, fontsize=12, fontweight="bold", color=DARK, pad=12)
        panel_label(ax, "A" if i == 0 else "B")
        ax.set_ylim(len(df) - 0.5, -0.5)

    axes[0].set_yticks(y)
    axes[0].set_yticklabels(df["probe"], fontsize=8.7)
    axes[0].set_ylabel("Pre-locked candidate")
    axes[1].scatter([], [], s=48, color=BLUE, label="Passes holdout criterion")
    axes[1].scatter([], [], s=48, color=GREY, label="Does not pass criterion")
    axes[1].legend(loc="lower right", fontsize=7.8, frameon=False, handletextpad=0.4)
    fig.tight_layout(w_pad=2.4)
    fig.savefig(OUT / "figure-4-holdout-effects.png", dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def main():
    discovery = pd.read_csv(RESULTS / "discovery.csv")
    selection = pd.read_csv(RESULTS / "selection-bias.csv")
    locked = pd.read_csv(RESULTS / "locked-candidates.csv")
    replication = pd.read_csv(RESULTS / "replication.csv")
    figure_2_discovery_landscape(discovery, locked)
    figure_3_selection_bias(selection)
    figure_4_holdout_effects(replication)
    print(OUT)


if __name__ == "__main__":
    main()
