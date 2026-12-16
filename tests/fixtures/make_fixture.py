#!/usr/bin/env python3
"""Create a small synthetic paper PDF and PowerPoint template for local tests.

The paper is deliberately synthetic; numbers and claims are illustrative only.
"""
from __future__ import annotations

import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt


def make_template(path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    # Two sample slides that the skill must remove before generating the deck.
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "Sample Cover Slide To Be Removed"
    s1.placeholders[1].text = "Template example content"
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Sample Content Slide To Be Removed"
    s2.placeholders[1].text = "Example bullet"
    prs.save(str(path))
    return str(path)


def make_paper(path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_pdf import PdfPages

    def page(pdf, blocks, chart=False, table=False):
        fig = plt.figure(figsize=(8.27, 11.69))
        fig.patch.set_facecolor("white")
        y = 0.96
        if chart:
            ax = fig.add_axes([0.16, 0.52, 0.68, 0.26])
            ax.bar(["Baseline", "Our method"], [82.0, 91.3], color=["#9aa7b4", "#2f6fb3"])
            ax.set_ylabel("Accuracy (%)")
            ax.set_title("Accuracy on Benchmark X")
            ax.set_ylim(0, 100)
        if table:
            ax_t = fig.add_axes([0.15, 0.50, 0.7, 0.14])
            ax_t.axis("off")
            ax_t.table(cellText=[["Baseline", "82.0", "83.5"], ["Domain Adaptation", "87.5", "85.2"],
                                 ["Our method (ACA)", "91.3", "88.1"]],
                       colLabels=["Method", "Benchmark X", "Benchmark Y"], loc="center", cellLoc="center")
        for kind, text in blocks:
            if kind == "chart":
                y = 0.46  # caption and following text continue below the figure
                continue
            if kind == "spacer_table":
                y = 0.67  # caption sits just above the table
                continue
            if kind == "table":
                y = 0.32  # following paragraph continues below the table
                continue
            if kind == "title":
                fig.text(0.10, y, text, fontsize=17, weight="bold", ha="left", va="top", wrap=True)
                y -= 0.055
            elif kind == "authors":
                fig.text(0.10, y, text, fontsize=10, ha="left", va="top")
                y -= 0.04
            elif kind == "h":
                fig.text(0.10, y, text, fontsize=12, weight="bold", ha="left", va="top")
                y -= 0.032
            elif kind == "p":
                import textwrap
                lines = []
                for para in text.split("\n"):
                    lines.extend(textwrap.wrap(para, width=98) or [""])
                for line in lines:
                    fig.text(0.10, y, line, fontsize=9.5, ha="left", va="top")
                    y -= 0.0205
                y -= 0.012
            elif kind == "caption":
                fig.text(0.10, y, text, fontsize=8.5, style="italic", ha="left", va="top")
                y -= 0.025
        pdf.savefig(fig)
        plt.close(fig)

    with PdfPages(str(path)) as pdf:
        page(pdf, [
            ("title", "Adaptive Contrastive Attention for Robust Medical Image Classification"),
            ("authors", "Alice Zhang, Bob Li, and Carol Wang — Synthetic University"),
            ("h", "Abstract"),
            ("p", "Medical image classification is an important task, but models often degrade under distribution shift. "
                  "This paper investigates robust classification under domain shift. We propose Adaptive Contrastive Attention (ACA), "
                  "a lightweight module that aligns feature representations across domains. We evaluate ACA on two public datasets. "
                  "Results show that ACA achieves 91.3% accuracy on Benchmark X, compared with 82.0% for the baseline, and improves "
                  "the worst-group accuracy by 7.4 percentage points. Our analysis suggests that contrastive alignment reduces "
                  "sensitivity to spurious shortcuts. The main limitation is that experiments focus on two image modalities."),
            ("h", "1 Introduction"),
            ("p", "Deep neural networks have achieved strong performance in medical imaging, however their reliability under "
                  "distribution shift remains a challenge. A model trained on one hospital may fail on data from another scanner, "
                  "which motivates methods that align representations without requiring target labels. "
                  "In this paper, we investigate how contrastive objectives can improve robustness without additional annotation."),
        ])
        page(pdf, [
            ("h", "2 Related Work"),
            ("p", "Prior work has studied domain adaptation and contrastive learning for image classification. "
                  "Most existing methods require careful augmentation design, and several approaches fail when the target domain "
                  "contains small subgroups."),
            ("h", "3 Methods"),
            ("p", "We propose Adaptive Contrastive Attention (ACA), a lightweight module that adds a channel attention block to a "
                  "shared encoder and applies a supervised contrastive loss across domains. The total objective combines a "
                  "cross-entropy loss with a contrastive term weighted by lambda = 0.3. The module adds 1.2 million parameters "
                  "and can be inserted into standard convolutional networks."),
            ("p", "During training, positive pairs are formed from samples of the same class, and negative pairs are sampled from "
                  "different classes. Gradients from the contrastive branch are detached for the first two epochs to stabilize training."),
        ])
        page(pdf, [
            ("h", "4 Experiments"),
            ("p", "We evaluate ACA on Benchmark X and Benchmark Y. We compare against a standard baseline, Domain Adaptation (DA), "
                  "and Contrastive Pretraining (CP). All models use the same ResNet-50 backbone and are trained for 100 epochs with "
                  "the Adam optimizer. Accuracy and worst-group accuracy are used as evaluation metrics."),
            ("chart", ""),
            ("caption", "Figure 1: Accuracy comparison of our method and the baseline on Benchmark X. Higher is better."),
            ("p", "The experimental setup uses a 70/15/15 training/validation/test split for each dataset. "
                  "All results are averaged over three random seeds."),
        ], chart=True)
        page(pdf, [
            ("h", "5 Results"),
            ("p", "Table 1 reports the main results. ACA achieves 91.3% accuracy on Benchmark X, outperforming the baseline at "
                  "82.0% and Domain Adaptation at 87.5%. On Benchmark Y, ACA reaches 88.1% accuracy, an improvement of 4.6 "
                  "percentage points over the baseline. The worst-group accuracy increases by 7.4 percentage points on Benchmark X."),
            ("spacer_table", ""),
            ("caption", "Table 1: Accuracy (%) on two benchmarks. Best results are in bold."),
            ("table", ""),
            ("p", "An ablation study shows that removing the contrastive loss lowers accuracy from 91.3% to 86.2%, "
                  "and removing attention lowers it to 84.7%. These results indicate that both components contribute to the final performance."),
            ("h", "6 Discussion"),
            ("p", "The results suggest that contrastive alignment is useful when target domains contain small subgroups. "
                  "Compared with prior methods, ACA achieves higher worst-group accuracy while adding only 1.2 million parameters."),
        ], table=True)
        page(pdf, [
            ("h", "7 Limitations"),
            ("p", "Our experiments are limited to two image modalities and two benchmarks. The method has not been evaluated on "
                  "text or multimodal data, and the training procedure assumes that domain labels are available. Future work will "
                  "study settings with unlabeled domains and larger clinical cohorts."),
            ("h", "8 Conclusion"),
            ("p", "We presented Adaptive Contrastive Attention, a lightweight method for robust medical image classification. "
                  "ACA improves accuracy and worst-group accuracy on two benchmarks while adding few parameters. "
                  "The results demonstrate the value of combining attention with contrastive alignment."),
            ("h", "References"),
            ("p", "[1] A. Author. Domain adaptation for medical imaging. 2021.\n[2] B. Author. Contrastive learning. 2022."),
        ])
    return str(path)


if __name__ == "__main__":
    out = Path(sys.argv[1] if len(sys.argv) > 1 else ".").resolve()
    out.mkdir(parents=True, exist_ok=True)
    print(make_template(out / "template.pptx"))
    print(make_paper(out / "paper.pdf"))
