"""Generate DOCX research report for DrugCellState (DCS) IC50 prediction project."""

from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PROJECT_ROOT = "/mnt/efs/debdip_workspace/Mini_Project_2"
PLOTS_DIR = f"{PROJECT_ROOT}/plots"
OUT_PATH = f"{PROJECT_ROOT}/output/DCS_Report.docx"


def set_cell_shading(cell, color_hex):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex)
    tc_pr.append(shd)


def add_title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(18)
    return p


def add_authors_block(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Debdip Mukherjeeᵃ, Bhargav Bidkarᵇ, Ayush Ajgaonkarᶜ, Aditi Aryaᵈ")
    run.font.size = Pt(11)
    run.bold = True

    aff_lines = [
        "ᵃ Department of Computer Science and Engineering, Indian Institute of Information Technology, Nagpur, 441108, India",
        "ᵇ Department of Computer Science and Engineering, Indian Institute of Information Technology, Nagpur, 441108, India",
        "ᶜ Department of Computer Science and Engineering, Indian Institute of Information Technology, Nagpur, 441108, India",
        "ᵈ Department of Computer Science and Engineering, Indian Institute of Information Technology, Nagpur, 441108, India",
    ]
    for line in aff_lines:
        ap = doc.add_paragraph()
        ap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = ap.add_run(line)
        r.font.size = Pt(10)
        r.italic = True

    g = doc.add_paragraph()
    g.alignment = WD_ALIGN_PARAGRAPH.CENTER
    gr = g.add_run("Under the guidance of Mrs. Puja Gudadhe, Department of CSE, IIITN")
    gr.font.size = Pt(10)
    gr.italic = True


def add_heading1(doc, text):
    h = doc.add_heading(text, level=1)
    for run in h.runs:
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(0, 0, 0)
    return h


def add_heading2(doc, text):
    h = doc.add_heading(text, level=2)
    for run in h.runs:
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
    return h


def add_heading3(doc, text):
    h = doc.add_heading(text, level=3)
    for run in h.runs:
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0, 0, 0)
    return h


def add_para(doc, text, justify=True, italic=False, bold=False):
    p = doc.add_paragraph()
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = p.add_run(text)
    run.font.size = Pt(11)
    run.italic = italic
    run.bold = bold
    return p


def add_figure(doc, path, caption, width_inches=5.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(path, width=Inches(width_inches))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap_run = cap.add_run(caption)
    cap_run.font.size = Pt(10)
    cap_run.italic = True
    cap_run.bold = True


def add_table_with_header(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Light Grid Accent 1"
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Header row
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = ""
        para = hdr_cells[i].paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run(h)
        run.bold = True
        run.font.size = Pt(10)
        set_cell_shading(hdr_cells[i], "F4B183")

    # Data rows
    for r_idx, row in enumerate(rows, start=1):
        cells = table.rows[r_idx].cells
        for c_idx, val in enumerate(row):
            cells[c_idx].text = ""
            para = cells[c_idx].paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = para.add_run(str(val))
            run.font.size = Pt(10)

    if col_widths:
        for row in table.rows:
            for i, w in enumerate(col_widths):
                row.cells[i].width = Inches(w)
    return table


def build_document():
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    # Title
    add_title(
        doc,
        "Drug-Cell-State (DCS): Modeling Cancer Cell States with Multi-Omics for Drug Response Prediction",
    )
    add_authors_block(doc)

    # Abstract
    add_para(doc, "ABSTRACT", justify=False, bold=True)
    abstract = (
        "Cancer therapeutic response varies dramatically across patient tumours and laboratory "
        "cell lines, driven by molecular heterogeneity that no single omics layer can fully describe. "
        "We present Drug-Cell-State (DCS), a multi-omics deep-learning framework that predicts the "
        "natural-log half-maximal inhibitory concentration, ln(IC50), of anti-cancer compounds by jointly "
        "encoding the internal molecular state of cancer cells with the chemical structure of drugs. "
        "Using six pharmacogenomic datasets from the Genomics of Drug Sensitivity in Cancer (GDSC) "
        "database, we curate 134,888 drug–cell-line interactions spanning 448 cell lines and 356 drugs, "
        "and represent each cell line through four omics modalities—gene expression, DNA methylation, "
        "somatic mutations restricted to 763 COSMIC driver genes, and copy number variation—while drugs "
        "are encoded as 1024-bit Morgan fingerprints obtained from SMILES strings retrieved through "
        "the ChEMBL API. Five modality-specific deep autoencoders compress the raw high-dimensional "
        "biological signals (up to 17,737 dimensions) into compact latent codes that, when concatenated "
        "with the drug embedding, yield a 1,856-dimensional feature vector per sample. Two transformer-based "
        "predictors are then trained on this integrated representation: a Self-Attention ensemble that "
        "treats every modality token equivalently, and a Cross-Attention ensemble in which the drug "
        "embedding queries the omics context to expose conditional drug–cell-line interactions. The "
        "Cross-Attention ensemble achieves R² = 0.6287 and RMSE = 1.6017 on the held-out test split, "
        "improving over the Self-Attention baseline (R² = 0.5036, RMSE = 1.8519) by approximately "
        "13.5 percentage points in explained variance. These results support the central hypothesis of "
        "DCS: drug response is fundamentally an interaction phenomenon, and explicitly conditioning the "
        "omics representation on the drug substantially improves the fidelity of in silico drug-sensitivity "
        "prediction."
    )
    add_para(doc, abstract)

    add_para(doc, "Keywords:", bold=True, justify=False)
    add_para(
        doc,
        "Drug Response Prediction, IC50, Multi-Omics Integration, Cancer Cell Lines, Autoencoder, "
        "Self-Attention, Cross-Attention, Transformer, Genomics of Drug Sensitivity in Cancer (GDSC).",
        italic=True,
    )

    # 1. Introduction
    add_heading1(doc, "1. Introduction")
    add_para(
        doc,
        "Despite decades of targeted-therapy research, cancer remains a leading cause of mortality worldwide, "
        "and choosing an effective drug for a given tumour is still largely empirical. A central reason is "
        "molecular heterogeneity: two tumours that look histologically identical may carry very different "
        "mutational, transcriptional and epigenetic landscapes, and these molecular states modulate drug "
        "sensitivity in non-trivial ways. Experimentally screening every possible drug–cell-line combination "
        "is prohibitively expensive and slow, which has motivated a large body of work on computational "
        "drug-response prediction.",
    )
    add_para(
        doc,
        "The half-maximal inhibitory concentration (IC50) is the standard quantitative readout used to "
        "describe how strongly a drug inhibits a cell line’s growth. Raw IC50 values span several orders "
        "of magnitude and are highly right-skewed, which makes them numerically awkward for machine-learning "
        "models. The natural logarithm transform, ln(IC50), maps the response onto an approximately Gaussian "
        "scale and is therefore the de facto target for regression-based drug-response models.",
    )
    add_para(
        doc,
        "Modern pharmacogenomic resources such as the Genomics of Drug Sensitivity in Cancer (GDSC) project "
        "now provide tens of thousands of drug–cell-line measurements annotated with rich multi-omics "
        "profiles for the cell lines. The challenge is no longer data scarcity but rather how to integrate "
        "very high-dimensional, heterogeneous biological signals—gene expression with roughly 17,000 "
        "transcripts, DNA methylation with tens of thousands of CpG-based features, somatic mutations across "
        "the cancer driver landscape, and copy-number variation—together with the chemical structure of "
        "candidate drugs.",
    )
    add_para(
        doc,
        "In this work we introduce Drug-Cell-State (DCS), a framework that models the internal molecular "
        "state of a cancer cell line through four omics modalities, fuses this state with a learned chemical "
        "fingerprint of the drug, and predicts ln(IC50) using attention-based regressors. Our contributions "
        "are three-fold: (i) we curate and align a large GDSC-derived dataset of 134,888 drug–cell-line "
        "interactions; (ii) we design five modality-specific autoencoders that compress raw high-dimensional "
        "omics and chemical features into compact, biologically meaningful embeddings; and (iii) we "
        "demonstrate that a Cross-Attention ensemble, in which the drug query attends over the omics context, "
        "substantially outperforms a modality-symmetric Self-Attention baseline.",
    )

    # 2. Related Work
    add_heading1(doc, "2. Related Work")
    add_para(
        doc,
        "Computational prediction of cancer drug response has evolved rapidly from classical machine-learning "
        "baselines to multimodal deep-learning systems. Early work demonstrated that combining gene-expression "
        "profiles with chemical descriptors using regularized regression, random forests or gradient-boosting "
        "trees could explain a non-trivial fraction of variance in IC50 values, establishing the value of "
        "molecular features for in silico screening. With the emergence of deep autoencoders, the field "
        "shifted toward learned latent representations of cell lines and drugs, which proved more robust to "
        "high feature-to-sample ratios than principal component analysis or hand-engineered features.",
    )
    add_para(
        doc,
        "More recent contributions have moved beyond single omics views. MOMLIN [4] proposed a multi-modal, "
        "multi-omics machine-learning framework that integrates several molecular layers to improve biomarker "
        "discovery and drug-response prediction. PASO [2] uses multi-scale convolutional encoders combined "
        "with transformer layers to fuse omics features with drug representations, while MTEGDRP [1] couples "
        "molecular self-attention transformers with equivariant graph neural networks to model drug "
        "structure jointly with omics signals. Heterogeneous graph neural networks have also been applied to "
        "this problem [3], using bipartite drug–cell-line graphs enriched with omics attributes to "
        "propagate sensitivity information through learned message passing.",
    )
    add_para(
        doc,
        "A consistent finding across this literature is that interaction modelling matters: simply "
        "concatenating omics features with a chemical fingerprint and feeding the result into a multilayer "
        "perceptron typically underperforms architectures that explicitly model how a drug interrogates the "
        "cellular state. This observation directly motivates the cross-attention design adopted in DCS, "
        "in which the drug embedding is used as the query and the omics tokens supply the keys and values, "
        "allowing the model to learn which biological features matter for which compound.",
    )

    add_para(doc, "Table 1. Summary of representative prior work compared in this study.", italic=True, bold=True, justify=False)
    add_table_with_header(
        doc,
        ["Paper", "Venue", "Year", "Summary"],
        [
            ["MTEGDRP", "J. Med. Chem.", "2026", "Interpretable molecular self-attention transformer combined with equivariant graph neural networks to model drug–multi-omics interactions for response prediction."],
            ["PASO", "PLoS Comput. Biol.", "2025", "Hybrid model integrating multi-scale convolution and transformer encoders for cancer drug-sensitivity prediction from omics and drug representations."],
            ["Heterogeneous GNN", "Neural Networks", "2026", "Heterogeneous graph neural network over drug–cell-line relations and multi-omics attributes for accurate IC50 estimation."],
            ["MOMLIN", "Brief. Bioinform.", "2024", "Multi-modal, multi-omics machine-learning framework integrating diverse molecular modalities for drug-response prediction and biomarker discovery."],
        ],
        col_widths=[1.4, 1.4, 0.8, 3.5],
    )

    # 3. Materials and Methods
    add_heading1(doc, "3. Materials and Methods")
    add_para(
        doc,
        "The DCS pipeline is organised in three stages: (i) curation and alignment of multi-omics and drug "
        "data from GDSC; (ii) modality-specific autoencoding to compress each raw representation into a "
        "compact embedding; and (iii) attention-based regression over the concatenated embeddings to predict "
        "ln(IC50). This section describes each stage in detail.",
    )

    # 3.1 Datasets
    add_heading2(doc, "3.1 Datasets")
    add_para(
        doc,
        "We assemble our training corpus from six pharmacogenomic resources released as part of the GDSC "
        "project. Each resource provides a complementary view of the cancer cell lines or of the drug response "
        "itself, and together they make it possible to align a unique COSMIC cell-line identifier with a rich "
        "multi-omics profile and a measured ln(IC50) for each drug it was tested against.",
    )
    add_para(doc, "Table 2. GDSC pharmacogenomic datasets used in the DCS pipeline.", italic=True, bold=True, justify=False)
    add_table_with_header(
        doc,
        ["Dataset", "Description"],
        [
            ["EXP", "RMA-normalised gene-expression profiles of cancer cell lines."],
            ["SEQ", "Sequence variants describing somatic gene mutations across cell lines."],
            ["CNV", "Genome-wide copy-number alteration data per cell line."],
            ["METH", "DNA methylation beta values at CpG-rich genomic regions."],
            ["ANN", "Annotated list of cell lines with cancer type and tissue metadata."],
            ["DR", "Drug-response measurements expressed as ln(IC50)."],
        ],
        col_widths=[1.2, 5.0],
    )
    add_para(
        doc,
        "After harmonising on the COSMIC_ID and DRUG_ID keys we obtain 134,888 drug–cell-line "
        "interaction records covering 448 unique cell lines and 356 unique drugs. The marginal distributions "
        "of drugs tested per cell line and of cell lines tested per drug are non-uniform but cover most of "
        "the joint space densely, as illustrated in Fig. 3.",
    )

    # 3.2 Cell line modalities
    add_heading2(doc, "3.2 Cell-Line Molecular Representation")
    add_para(
        doc,
        "Each cancer cell line is described through four molecular modalities. The raw dimensionality of "
        "these modalities ranges from a few hundred features to almost eighteen thousand, which makes direct "
        "downstream use both statistically and computationally infeasible. Table 3 summarises the modalities "
        "before any dimensionality reduction.",
    )
    add_para(doc, "Table 3. Cell-line omics modalities and raw feature counts.", italic=True, bold=True, justify=False)
    add_table_with_header(
        doc,
        ["Omics Layer", "Description", "Raw Features"],
        [
            ["Mutation", "Binary mutation presence across cancer-relevant genes.", "19,100 → 763"],
            ["Gene Expression", "Transcriptomic activity of protein-coding genes (RMA-normalised).", "≈17,700"],
            ["DNA Methylation", "Epigenetic methylation beta values at CpG-rich regions.", "≈16,000"],
            ["Copy Number Variation", "Gene-level copy-number changes.", "126"],
        ],
        col_widths=[1.8, 3.4, 1.4],
    )
    add_para(
        doc,
        "Because the raw GDSC mutation matrix contains roughly 19,000 genes, many of which are not directly "
        "implicated in tumourigenesis, we restrict the mutation channel to the 763 cancer driver genes "
        "catalogued in COSMIC Cancer Gene Census v103. This biologically motivated filter both reduces the "
        "input dimension and concentrates the signal on variants for which a causal cancer association has "
        "been experimentally validated.",
    )

    # 3.3 Drug representation
    add_heading2(doc, "3.3 Drug Molecular Representation")
    add_para(
        doc,
        "GDSC distributes drug identifiers and human-readable names but not chemical structures. We therefore "
        "query the ChEMBL REST API with each drug name to retrieve the corresponding canonical SMILES string. "
        "SMILES strings are then converted into 1024-bit Morgan circular fingerprints (radius 2) using "
        "RDKit. Morgan fingerprints capture local atomic neighbourhoods and have been shown to encode "
        "chemically meaningful similarity, providing a fixed-length, model-agnostic representation of every "
        "drug in the screen.",
    )

    # 3.4 ln(IC50) target
    add_heading2(doc, "3.4 Target Variable: ln(IC50)")
    add_para(
        doc,
        "The half-maximal inhibitory concentration IC50 represents the drug concentration at which 50% of "
        "cancer cell activity is inhibited. Because IC50 ranges across several orders of magnitude (10^-9 "
        "to 10^-3 M), its raw distribution is strongly right-skewed, which destabilises gradient-based "
        "training. We therefore use the natural log transform ln(IC50) as the regression target throughout "
        "DCS. Empirically this transform produces an approximately Gaussian distribution centred near zero "
        "(Fig. 2), which is both numerically stable and easier to interpret as a sensitivity score.",
    )

    add_figure(doc, f"{PLOTS_DIR}/01_ln_ic50_distribution.png", "Figure 1. Distribution of the regression target ln(IC50) across all 134,888 drug–cell-line interactions.")
    add_figure(doc, f"{PLOTS_DIR}/02_drug_cellline_coverage.png", "Figure 2. Coverage of the screen: number of drugs tested per cell line (left) and number of cell lines tested per drug (right).")

    # 3.5 Encoders
    add_heading2(doc, "3.5 Modality-Specific Autoencoders")
    add_para(
        doc,
        "To reduce dimensionality while preserving biologically relevant variance, we train one deep "
        "autoencoder per modality. Each autoencoder learns to reconstruct its input from a low-dimensional "
        "latent code, and the encoder half is then frozen and reused to embed every cell line or drug into a "
        "fixed-length vector. The architectures and training regimes are summarised in Table 4 and detailed "
        "below.",
    )

    add_heading3(doc, "3.5.1 CNV Encoder")
    add_para(
        doc,
        "Copy-number variation is the lowest-dimensional cell-line modality with only 126 input features. "
        "A single linear layer maps the 126-dimensional CNV vector into a 64-dimensional latent code, and a "
        "symmetric decoder maps it back. The model is trained for 25 epochs with mean squared error (MSE) "
        "loss and converges to a final reconstruction loss of 0.002469.",
    )

    add_heading3(doc, "3.5.2 Drug Encoder")
    add_para(
        doc,
        "The drug autoencoder operates on the 1024-bit Morgan fingerprint. A stacked encoder reduces the "
        "input through 1024 → 512 → 256 dimensions with ReLU activations, and a symmetric decoder reconstructs "
        "the binary fingerprint through a sigmoid output. Because the fingerprint is binary, we minimise "
        "binary cross-entropy (BCE) for 30 epochs, reaching a final loss of 0.71600.",
    )

    add_heading3(doc, "3.5.3 Gene Expression Encoder")
    add_para(
        doc,
        "Gene expression is the highest-dimensional modality with 17,737 features. A deep stacked encoder "
        "reduces this through 17,737 → 4,096 → 1,024 → 512 with ReLU activations, and a symmetric decoder "
        "reverses the transformation. Training proceeds for 12 epochs under MSE loss and converges to a "
        "final loss of 0.596212, reflecting both the very high input dimensionality and the continuous, "
        "noisy nature of expression measurements.",
    )

    add_heading3(doc, "3.5.4 DNA Methylation Encoder")
    add_para(
        doc,
        "The methylation autoencoder shares the architecture of the expression encoder (input → 4,096 → "
        "1,024 → 512) but operates on roughly 16,584 beta-value features. After 15 epochs of MSE training the "
        "model reaches a reconstruction loss of 0.009860, much lower than the expression encoder, which "
        "reflects the smoother and more locally correlated structure of methylation data.",
    )

    add_heading3(doc, "3.5.5 Mutation Encoder")
    add_para(
        doc,
        "The mutation autoencoder operates on the 763 cancer-driver-gene binary mutation vector. The encoder "
        "maps 763 → 512 → 256 → 512 with ReLU activations, and the decoder reconstructs the binary input "
        "through a sigmoid output. We minimise BCE for 20 epochs and reach a final loss of 0.109833.",
    )

    add_para(doc, "Table 4. Summary of the five modality-specific autoencoders.", italic=True, bold=True, justify=False)
    add_table_with_header(
        doc,
        ["Encoder", "Input Dim", "Encoded Dim", "Loss", "Epochs", "Final Loss"],
        [
            ["CNV", "126", "64", "MSE", "25", "0.002469"],
            ["Drug", "1,024", "256", "BCE", "30", "0.71600"],
            ["Gene Expression", "17,737", "512", "MSE", "12", "0.596212"],
            ["DNA Methylation", "16,584", "512", "MSE", "15", "0.009860"],
            ["Mutation", "763", "512", "BCE", "20", "0.109833"],
        ],
        col_widths=[1.4, 0.9, 1.0, 0.8, 0.8, 1.1],
    )

    add_figure(doc, f"{PLOTS_DIR}/04_cellline_embedding_pca.png", "Figure 3. PCA projection of the 1,600-dimensional concatenated cell-line embedding (mutation + expression + methylation + CNV).")
    add_figure(doc, f"{PLOTS_DIR}/05_drug_embedding_pca.png", "Figure 4. PCA projection of the 256-dimensional drug embedding learned by the drug autoencoder.")

    # 3.6 Final dataset
    add_heading2(doc, "3.6 Final Integrated Dataset")
    add_para(
        doc,
        "After all five encoders are trained, each cell line is represented by the concatenation of its four "
        "omics embeddings (512 + 512 + 512 + 64 = 1,600 dimensions) and each drug by its 256-dimensional "
        "embedding, giving an input feature vector of 1,856 dimensions per interaction. Joining the encoded "
        "embeddings with the original interaction table yields a final supervised dataset of 134,888 rows "
        "and 1,859 columns (1,856 features plus COSMIC_ID, DRUG_ID and the ln(IC50) target), with a memory "
        "footprint of approximately 958 MB.",
    )

    add_figure(doc, f"{PLOTS_DIR}/10_dataset_summary.png", "Figure 5. Composition of the final 1,856-dimensional feature vector across the five modalities.")

    # 3.7 Prediction architectures
    add_heading2(doc, "3.7 Attention-Based Prediction Models")
    add_para(
        doc,
        "On top of the integrated representation we train two attention-based regressors that differ in how "
        "they fuse the modalities. Both share the same preprocessing pipeline: COSMIC_ID and DRUG_ID "
        "columns are removed, each modality is independently standardised with a z-score (StandardScaler), "
        "and the dataset is partitioned 80/20 into training and test splits. Both models project each "
        "modality into a common 256-dimensional token space, apply feature-level dropout of 0.1 and a random "
        "modality-dropout that masks individual modality tokens during training, and prepend a learnable "
        "[CLS] token that aggregates the global state. The regression head consists of Linear(256 → 128) "
        "→ ReLU → Dropout(0.2) → Linear(128 → 1) and is trained with a Huber loss (δ = 1.0) to remain "
        "robust to the heavy tails of the ln(IC50) distribution. To reduce variance, three models are "
        "trained with different random seeds (42, 123, 999) and their predictions are averaged at test time.",
    )

    add_heading3(doc, "3.7.1 Self-Attention Model")
    add_para(
        doc,
        "In the Self-Attention model all five modality tokens, including the drug token, are treated "
        "equivalently and passed through a transformer encoder with model dimension 256, eight attention "
        "heads, a feed-forward dimension of 512 and two encoder layers. The model learns general pairwise "
        "relationships between modalities but does not single out the drug as a privileged query.",
    )

    add_heading3(doc, "3.7.2 Cross-Attention Model")
    add_para(
        doc,
        "In the Cross-Attention model the four omics tokens first pass through a self-attention encoder to "
        "produce a context-aware omics representation. The drug embedding is then used as the query in a "
        "multi-head cross-attention layer whose keys and values are derived from the encoded omics tokens. "
        "Intuitively this asks the network the question: “given this drug, which biological features of "
        "this cell line matter?” The cross-attended representation is finally pooled into the [CLS] token "
        "and decoded by the same regression head as the Self-Attention model.",
    )

    # 4. Results
    add_heading1(doc, "4. Results and Analysis")
    add_para(
        doc,
        "We evaluate both ensembles on the 20% held-out test split using two complementary metrics: the "
        "root mean squared error (RMSE) of the predicted ln(IC50), and the coefficient of determination "
        "R², which quantifies the fraction of variance in ln(IC50) explained by the model. The averaged "
        "predictions across the three random seeds give the final ensemble metrics reported in Table 5.",
    )
    add_para(doc, "Table 5. Held-out ensemble performance of the two DCS predictors.", italic=True, bold=True, justify=False)
    add_table_with_header(
        doc,
        ["Metric", "Self-Attention Ensemble", "Cross-Attention Ensemble"],
        [
            ["Ensemble R²", "0.5036", "0.6287"],
            ["Ensemble RMSE", "1.8519", "1.6017"],
        ],
        col_widths=[1.8, 2.2, 2.2],
    )
    add_para(
        doc,
        "The Cross-Attention ensemble improves the coefficient of determination from 0.5036 to 0.6287, an "
        "absolute gain of approximately 12.5 percentage points, and reduces the RMSE from 1.8519 to 1.6017 "
        "(a relative reduction of about 13.5%). Both improvements are obtained on the same train/test split "
        "with the same encoders and the same regression head, so they isolate the effect of explicit "
        "drug-conditioned attention on the omics representation.",
    )
    add_para(
        doc,
        "Qualitatively, the per-seed training trajectories confirm that the Cross-Attention model converges "
        "to a lower validation loss across all three seeds, with the best individual seed reaching R² ≈ 0.50 "
        "on validation before ensembling. The Self-Attention model plateaus earlier and shows higher "
        "variance across seeds, suggesting that without an explicit interaction mechanism the optimiser has "
        "more freedom to find sub-optimal modality combinations.",
    )

    # 5. Discussion
    add_heading1(doc, "5. Discussion")

    add_heading2(doc, "5.1 Why Cross-Attention Helps")
    add_para(
        doc,
        "Drug response is fundamentally a relational property: the same gene-expression signature can confer "
        "exquisite sensitivity to one drug and complete resistance to another. A modality-symmetric "
        "transformer can in principle learn this relation, but it must do so implicitly through pairwise "
        "self-attention. The Cross-Attention model, in contrast, hard-codes the inductive bias that the "
        "drug is the conditioning variable and the omics tokens supply the context, which seems to be a "
        "considerably easier optimisation problem given the available training signal.",
    )

    add_heading2(doc, "5.2 Limitations and Challenges")
    add_para(
        doc,
        "The DCS framework, while effective, has several limitations. First, GDSC drug coverage is "
        "non-uniform: a handful of drugs are tested on hundreds of cell lines while others are tested on a "
        "few dozen, which biases the model toward well-covered compounds. Second, the autoencoders are "
        "trained in a fully unsupervised manner and therefore optimise for reconstruction fidelity rather "
        "than predictive utility; a supervised or contrastive objective could in principle yield embeddings "
        "more aligned with drug-response prediction. Third, our drug representation is a fixed Morgan "
        "fingerprint, which captures local structure but ignores three-dimensional conformation, protein "
        "targets and known pathway annotations.",
    )

    # 6. Conclusion
    add_heading1(doc, "6. Conclusion and Future Work")
    add_para(
        doc,
        "We presented Drug-Cell-State (DCS), a multi-omics deep-learning framework for predicting ln(IC50) "
        "from integrated molecular and chemical representations of cancer cell lines and drugs. By compressing "
        "four heterogeneous omics layers and a 1024-bit chemical fingerprint into compact, modality-specific "
        "embeddings and feeding the result into a cross-attention regressor, DCS achieves R² = 0.6287 "
        "and RMSE = 1.6017 on 134,888 GDSC drug–cell-line interactions, clearly outperforming a modality-"
        "symmetric self-attention baseline (R² = 0.5036, RMSE = 1.8519).",
    )
    add_para(
        doc,
        "Future work will focus on three directions. First, we plan to evaluate gradient-boosted tree models "
        "(e.g. XGBoost) and deep neural networks as alternative regressors on top of the DCS embeddings, "
        "which will sharpen the comparison between attention-based and non-attention-based approaches. "
        "Second, we intend to explore attention and transformer variants that operate at finer biological "
        "granularity (e.g. gene-level or pathway-level tokens) to expose interpretable drug–pathway "
        "interactions. Third, we will perform systematic hyperparameter tuning, k-fold cross-validation and "
        "stronger regularisation, and we will report Pearson and Spearman correlations alongside RMSE and "
        "R² to facilitate comparison with the broader drug-response-prediction literature.",
    )

    # References
    add_heading1(doc, "References")
    refs = [
        "[1] MTEGDRP: Interpretable Molecular Self-Attention Transformer with Equivariant Graph Neural Networks for Drug Response Prediction. Journal of Medicinal Chemistry, February 2026.",
        "[2] PASO: A Deep Learning Model Integrating Multi-Scale Convolution and Transformer Encoders for Cancer Drug Sensitivity Prediction. PLoS Computational Biology, 2025.",
        "[3] Prediction of Cancer Drug Response Based on Heterogeneous Graph Neural Networks and Multi-Omics Data. Neural Networks, January 2026.",
        "[4] MOMLIN: Advancing Drug-Response Prediction Using Multi-Modal and Multi-Omics Machine Learning Integration. Briefings in Bioinformatics, June 2024.",
        "[5] Iorio, F., Knijnenburg, T. A., Vis, D. J., et al. A Landscape of Pharmacogenomic Interactions in Cancer. Cell, 166(3), 740–754, 2016. (GDSC reference)",
        "[6] Yang, W., Soares, J., Greninger, P., et al. Genomics of Drug Sensitivity in Cancer (GDSC): a resource for therapeutic biomarker discovery in cancer cells. Nucleic Acids Research, 41(D1), D955–D961, 2013.",
        "[7] Tate, J. G., Bamford, S., Jubb, H. C., et al. COSMIC: the Catalogue Of Somatic Mutations In Cancer. Nucleic Acids Research, 47(D1), D941–D947, 2019.",
        "[8] Mendez, D., Gaulton, A., Bento, A. P., et al. ChEMBL: towards direct deposition of bioassay data. Nucleic Acids Research, 47(D1), D930–D940, 2019.",
        "[9] Landrum, G. RDKit: Open-source Cheminformatics. http://www.rdkit.org",
        "[10] Vaswani, A., Shazeer, N., Parmar, N., et al. Attention Is All You Need. Advances in Neural Information Processing Systems, 30, 2017.",
        "[11] Rogers, D., & Hahn, M. Extended-Connectivity Fingerprints. Journal of Chemical Information and Modeling, 50(5), 742–754, 2010.",
        "[12] Kingma, D. P., & Ba, J. Adam: A Method for Stochastic Optimization. International Conference on Learning Representations, 2015.",
    ]
    for r in refs:
        add_para(doc, r, justify=False)

    # Save
    doc.save(OUT_PATH)
    print(f"Saved DOCX to {OUT_PATH}")


if __name__ == "__main__":
    build_document()
