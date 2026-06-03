from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


BASE = Path(r"D:\BSAI - SMIU\6th Semister\NLP\Project\Code")
OUT = BASE / "AI_Generated_Text_Detection_NLP_Project_Report.docx"
SCREEN = Path(r"C:\Users\ehsan\Pictures\Screenshots")

CHARTS = [
    (BASE / "static/images/class_distribution.png", "Figure 1. Class distribution of human-written and AI-generated samples."),
    (BASE / "static/images/classical_model_performance.png", "Figure 2. Classical model performance comparison across accuracy, precision, recall, and F1-score."),
    (BASE / "static/images/accuracy_comparison.png", "Figure 3. Accuracy comparison across classical NLP and Transformer models."),
    (BASE / "static/images/f1_comparison.png", "Figure 4. F1-score comparison across all evaluated models."),
    (BASE / "static/images/precision_recall_comparison.png", "Figure 5. Precision and recall comparison across all evaluated models."),
    (BASE / "static/images/final_model_comparison.png", "Figure 6. Final comparison of the best classical model against Transformer models."),
]

SCREENSHOTS = [
    (SCREEN / "Screenshot 2026-06-03 223717.png", "Figure 7. Flask GUI landing view and model availability panel."),
    (SCREEN / "Screenshot 2026-06-03 223733.png", "Figure 8. Initial result cards before user input is analyzed."),
    (SCREEN / "Screenshot 2026-06-03 223908.png", "Figure 9. Human-written sample entered into the text analysis area."),
    (SCREEN / "Screenshot 2026-06-03 223931.png", "Figure 10. Human-written prediction output with confidence scores."),
    (SCREEN / "Screenshot 2026-06-03 224123.png", "Figure 11. AI-generated sample entered into the text analysis area."),
    (SCREEN / "Screenshot 2026-06-03 224137.png", "Figure 12. AI-generated prediction output with confidence scores."),
]

REFERENCES = [
    'M. Murgia, D. Reforgiato Recupero, and G. Spathoulas, "A Comprehensive Evaluation of Fine-Tuned LLMs as AI-Generated Text Detectors Under Adversarial and Multi-Domain Conditions," IEEE Access, vol. 14, pp. 66819-66837, 2026, doi: 10.1109/ACCESS.2026.3689209.',
    'Z. Ahmad, M. Torres-Ruiz, A. Mahmood, R. Quintero, I. Ameer, and N. Bolucu, "Human or Machine? A Survey on Machine-Generated Text Detection," IEEE Access, vol. 14, pp. 34113-34136, 2026, doi: 10.1109/ACCESS.2026.3666781.',
    'J. Duan, W. Xue, Z. Kang, S. Liu, and J. Xia, "OW-CLIP: Data-Efficient Visual Supervision for Open-World Object Detection via Human-AI Collaboration," IEEE Transactions on Visualization and Computer Graphics, vol. 32, no. 1, pp. 68-78, 2026, doi: 10.1109/TVCG.2025.3633870.',
    'K. Xu, W. Wen, S. Qi, T. Wang, Y. Zhang, and Y. Fang, "Detecting Malicious Concepts without Image Generation in AI-Generated Content (AIGC)," IEEE Transactions on Dependable and Secure Computing, pp. 1-18, 2026, doi: 10.1109/TDSC.2026.3685926.',
    'Y. Ai, Q. Chen, D. Wen, and M. Bennis, "Cross-Modal Collaborative Diffusion Models for Distributed AI-Generated Content," IEEE Transactions on Cognitive Communications and Networking, vol. 12, pp. 5552-5565, 2026, doi: 10.1109/TCCN.2026.3656389.',
    'J. Blake, A. S. M. Miah, K. Kredens, and J. Shin, "Detection of AI-Generated Texts: A Bi-LSTM and Attention-Based Approach," IEEE Access, vol. 13, pp. 71563-71576, 2025, doi: 10.1109/ACCESS.2025.3562750.',
    'S. Kwon and B. Jang, "A Comprehensive Survey of Fake Text Detection on Misinformation and LM-Generated Texts," IEEE Access, vol. 13, pp. 25301-25324, 2025, doi: 10.1109/ACCESS.2025.3538805.',
    'A. Al Bataineh, R. Sickler, K. Kurcz, and K. Pedersen, "AI-Generated Versus Human Text: Introducing a New Dataset for Benchmarking and Analysis," IEEE Transactions on Artificial Intelligence, vol. 6, no. 8, pp. 2241-2252, 2025, doi: 10.1109/TAI.2025.3544183.',
    'Z. Su, J. Shen, Q. Zhou, and B. Yong, "Deep-Learning-Empowered Detection of Large-Language-Model-Based Generative Content in Educational Tasks," IEEE Transactions on Learning Technologies, vol. 18, pp. 1036-1047, 2025, doi: 10.1109/TLT.2025.3626545.',
    'Y. Zhou, J. Wen, J. Jia, L. Gao, and Z. Zhang, "C-Net: A Compression-Based Lightweight Network for Machine-Generated Text Detection," IEEE Signal Processing Letters, vol. 31, pp. 1269-1273, 2024, doi: 10.1109/LSP.2024.3394264.',
    'M. A. Wani, A. A. Abd El-Latif, M. ELAffendi, and A. Hussain, "AI-based Framework for Discriminating Human-authored and AI-generated Text," IEEE Transactions on Artificial Intelligence, pp. 1-15, 2024, doi: 10.1109/TAI.2024.3516713.',
    'A. Vaswani et al., "Attention Is All You Need," arXiv, 2017, doi: 10.48550/arXiv.1706.03762.',
    'J. Devlin, M.-W. Chang, K. Lee, and K. Toutanova, "BERT: Pre-training of Deep Bidirectional Transformers for Language Understanding," arXiv, 2018, doi: 10.48550/arXiv.1810.04805.',
    'Y. Liu et al., "RoBERTa: A Robustly Optimized BERT Pretraining Approach," arXiv, 2019, doi: 10.48550/arXiv.1907.11692.',
    'T. Wolf et al., "Transformers: State-of-the-Art Natural Language Processing," Proceedings of EMNLP: System Demonstrations, pp. 38-45, 2020, doi: 10.18653/v1/2020.emnlp-demos.6.',
    'F. Pedregosa et al., "Scikit-learn: Machine Learning in Python," Journal of Machine Learning Research, vol. 12, pp. 2825-2830, 2011, doi: 10.5555/1953048.2078195.',
    'J. D. Hunter, "Matplotlib: A 2D Graphics Environment," Computing in Science and Engineering, vol. 9, no. 3, pp. 90-95, 2007, doi: 10.1109/MCSE.2007.55.',
    'W. McKinney, "Data Structures for Statistical Computing in Python," Proceedings of the 9th Python in Science Conference, pp. 56-61, 2010, doi: 10.25080/Majora-92bf1922-00a.',
    'A. Paszke et al., "PyTorch: An Imperative Style, High-Performance Deep Learning Library," arXiv, 2019, doi: 10.48550/arXiv.1912.01703.',
    'C. Cortes and V. Vapnik, "Support-Vector Networks," Machine Learning, vol. 20, pp. 273-297, 1995, doi: 10.1007/BF00994018.',
    'G. Salton and C. Buckley, "Term-weighting Approaches in Automatic Text Retrieval," Information Processing and Management, vol. 24, no. 5, pp. 513-523, 1988, doi: 10.1016/0306-4573(88)90021-0.',
    'E. Loper and S. Bird, "NLTK: The Natural Language Toolkit," Proceedings of the ACL Interactive Poster and Demonstration Sessions, pp. 214-217, 2004, doi: 10.3115/1118108.1118117.',
]


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def add_run(paragraph, text, size=11, bold=False, italic=False):
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.bold = bold
    run.italic = italic
    return run


def para(doc, text="", style=None, align=None):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_after = Pt(6)
    if align:
        p.alignment = align
    add_run(p, text)
    return p


def heading(doc, text, level=1):
    p = doc.add_heading("", level=level)
    add_run(p, text, size=16 if level == 1 else 13, bold=True)
    return p


def bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(3)
        add_run(p, item)


def table(doc, headers, rows, caption=None):
    tbl = doc.add_table(rows=1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    for i, header in enumerate(headers):
        cell = tbl.rows[0].cells[i]
        cell.text = ""
        set_cell_shading(cell, "D9EAF7")
        add_run(cell.paragraphs[0], header, size=10.5, bold=True)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for row in rows:
        cells = tbl.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = ""
            add_run(cells[i].paragraphs[0], str(value), size=10.5)
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    if caption:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(p, caption, size=10, italic=True)
    return tbl


def image(doc, path, caption, width=6.1):
    path = Path(path)
    if not path.exists():
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Inches(width))
    c = doc.add_paragraph()
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(c, caption, size=10, italic=True)


def code_block(doc, text):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.style = "Table Grid"
    cell = tbl.rows[0].cells[0]
    set_cell_shading(cell, "F2F2F2")
    cell.text = ""
    p = cell.paragraphs[0]
    for line in text.splitlines():
        run = p.add_run(line)
        run.font.name = "Courier New"
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0, 0, 0)
        p.add_run("\n")


def build_report():
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

    for style_name in ["Normal", "Heading 1", "Heading 2", "Heading 3"]:
        style = doc.styles[style_name]
        style.font.name = "Times New Roman"
        style.font.color.rgb = RGBColor(0, 0, 0)
    doc.styles["Normal"].font.size = Pt(11)

    for _ in range(2):
        para(doc)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p, "Comparative Analysis of Classical NLP and Transformers for AI-Generated Text Detection", size=18, bold=True)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p, "Natural Language Processing Project Report", size=14, bold=True)
    para(doc)
    table(doc, ["Field", "Details"], [
        ["Course Name", "Natural Language Processing"],
        ["Instructor Name", "Maam Mahnoor"],
        ["Submitted By", "Group of Four Students"],
        ["Submission Date", "03 June 2026"],
    ])
    para(doc)
    table(doc, ["Group Member", "Roll Number", "Role and Responsibilities"], [
        ["Member 1 Name", "Roll No.", "Project lead; supervised workflow, evaluation, and report alignment."],
        ["Member 2 Name", "Roll No.", "Data preprocessing; handled dataset cleaning and NLP preprocessing."],
        ["Member 3 Name", "Roll No.", "Model development; trained and evaluated classical and Transformer models."],
        ["Member 4 Name", "Roll No.", "GUI development; integrated artifacts into the Flask web application."],
    ], "Table 1. Team members, roll numbers, and responsibilities.")
    doc.add_page_break()

    heading(doc, "Abstract")
    para(doc, "This project presents an end-to-end Natural Language Processing system for detecting whether a given text is human-written or AI-generated. The work was motivated by the fast growth of generative AI tools, which can produce essays and articles that are difficult to distinguish from ordinary human writing. The project uses the DAIGT-style dataset train_v2_drcat_02.csv and applies a complete pipeline that includes robust data loading, text normalization, tokenization, stopword removal, lemmatization, TF-IDF vectorization, classical machine learning, Transformer fine-tuning, evaluation, and GUI deployment. Three classical models were trained: Multinomial Naive Bayes, Logistic Regression, and Linear SVM. Two Transformer models, BERT and RoBERTa, were also fine-tuned using GPU support. The best classical model was Linear SVM, which achieved 0.9950 accuracy and 0.9936 F1-score. RoBERTa also performed strongly with 0.9931 accuracy and 0.9912 F1-score. Finally, a Flask web application was developed to perform real-time text detection using the saved trained artifacts. The system provides predictions, confidence scores, input statistics, and a clear final decision for the user.")
    doc.add_page_break()

    heading(doc, "Table of Contents")
    for item in [
        "1. Introduction", "2. Problem Statement", "3. Objectives", "4. Literature Review",
        "5. Dataset Description", "6. Methodology", "7. Implementation",
        "8. Results and Evaluation", "9. GUI Application and Live Demonstration",
        "10. Discussion", "11. Limitations", "12. Future Enhancements",
        "13. Conclusion", "14. References"
    ]:
        para(doc, item)
    doc.add_page_break()

    heading(doc, "1. Introduction")
    intro = [
        "Natural Language Processing is a field of artificial intelligence that focuses on enabling computers to understand, process, and generate human language. It is used in applications such as sentiment analysis, spam detection, machine translation, question answering, text summarization, language detection, and document classification. In recent years, NLP has changed rapidly because large language models can generate fluent text for many tasks. These systems are useful, but they also introduce new concerns related to authorship, academic integrity, misinformation, and responsible use of automated writing tools [1], [2].",
        "The selected project topic is AI-generated text detection. The goal is to classify text into two categories: Human-Written and AI-Generated. This problem is important because AI-generated essays and articles can be difficult to identify by manual reading alone. In an educational setting, this creates a direct concern for teachers and institutions because students may submit generated text without proper disclosure. In online platforms, synthetic text can also be used to produce fake reviews, misinformation, and low-quality automated content [7], [9].",
        "This project compares two families of approaches. The first family is classical NLP, where the text is cleaned, converted into numerical TF-IDF features, and classified using machine learning algorithms such as Naive Bayes, Logistic Regression, and Support Vector Machine. The second family is Transformer-based deep learning, where contextual models such as BERT and RoBERTa learn meaning from the original normalized text [12]-[15]. Comparing these approaches is useful because classical models are lighter and faster, while Transformers can capture deeper semantic and contextual patterns.",
        "A practical output of the project is a Flask-based web application titled AI-Generated Text Detection System. The application loads the saved trained models directly from the artifacts folder and performs real-time inference. The user can paste a paragraph or essay, click the Analyze Text button, and receive predictions from the classical model and the Transformer model, along with confidence percentages and a final decision. The project therefore covers the complete cycle from data preparation to machine learning evaluation and user-facing deployment.",
    ]
    for text in intro:
        para(doc, text)
    for text in [
        "The project also reflects a practical balance between academic requirements and real-world implementation. The assignment required a working NLP-based solution, use of basic preprocessing techniques, meaningful results, and a structured technical report. The final system satisfies these requirements while also adding a comparative experimental layer. Instead of presenting only one classifier, the project evaluates several models and explains why different approaches behave differently on the same dataset.",
        "A key reason for choosing this topic is that AI-generated text detection is no longer only a research problem. It is now a practical concern in classrooms, workplaces, publishing platforms, and online communities. A simple but reliable detection tool can help users review suspicious text, compare model confidence, and make more informed decisions. The system developed in this project should not be treated as an absolute judge of authorship, but it can act as a useful decision-support tool when used responsibly.",
        "The report is organized to show the complete development path. It begins with the project background and problem definition, then reviews related work, explains the dataset, describes the methodology, presents implementation details, reports the obtained results, and finally discusses the GUI demonstration, limitations, and future improvements. This structure follows the project instructions and keeps the report readable for both technical and non-technical reviewers.",
    ]:
        para(doc, text)

    heading(doc, "2. Problem Statement")
    for text in [
        "AI-generated text is becoming increasingly similar to human-written text. The main problem addressed in this project is the difficulty of automatically identifying whether a given text was written by a person or generated by an artificial intelligence system. Traditional plagiarism detection tools mainly compare text against existing sources, but AI-generated content may be original in wording even when the ideas and writing were generated by a model. This makes the detection task more challenging than ordinary text matching.",
        "The problem is also important because language models can generate content across many domains, topics, and writing styles. A detector that works only on one narrow style may fail when the topic changes. Recent research highlights that AI-generated text detection must consider domain generalization, adversarial manipulation, and multi-domain evaluation [1]. Survey studies also show that generated-text detection remains an active research area because new generators continue to improve [2], [7].",
        "In this project, the problem is formulated as a binary text classification task. The input is a text sample, and the output is one of two labels: Human-Written or AI-Generated. The system must preprocess the text, extract useful linguistic signals, apply trained models, and present the result in a meaningful way. The final solution should not only produce high scores on the dataset, but also offer a usable interface for live demonstration and practical testing.",
        "The challenge is not only to build a model that gives a label, but to build a small system that can be trusted during a live demonstration. The dataset contains noisy content, the CSV file contains corrupted rows, and the saved models must be loaded without retraining. The application also has to handle unusual user input, such as long paragraphs, URLs, HTML tags, extra spacing, and special characters. These practical issues are part of the problem because a classroom project must still produce stable and visible output.",
        "Another challenge is explaining the result clearly. A user may not understand raw probability vectors or model logits. For this reason, the system translates model outputs into readable labels and confidence percentages. It also reports a final decision only after comparing the available model predictions. This design makes the system easier to interpret and reduces the risk of presenting a raw machine learning output without context.",
    ]:
        para(doc, text)

    heading(doc, "3. Objectives")
    para(doc, "The project was developed with the following objectives:")
    bullets(doc, [
        "To design and implement a complete NLP pipeline for AI-generated text detection.",
        "To load and clean a noisy CSV dataset using robust error handling.",
        "To apply fundamental NLP preprocessing techniques such as normalization, tokenization, stopword removal, and lemmatization.",
        "To train and evaluate classical machine learning models using TF-IDF features.",
        "To fine-tune Transformer models, specifically BERT and RoBERTa, for contextual text classification.",
        "To compare models using Accuracy, Precision, Recall, and F1-score.",
        "To serialize the best trained models and vectorizer for later inference.",
        "To build a Flask GUI that performs real-time classification using the saved trained artifacts.",
        "To present clear charts, tables, screenshots, and discussion of the obtained results.",
    ])

    heading(doc, "4. Literature Review")
    for text in [
        "AI-generated text detection has become an important research area because generative models now produce text that can appear natural, coherent, and persuasive. Ahmad et al. [2] provide a survey of machine-generated text detection and highlight that detectors may rely on linguistic, statistical, and deep contextual features. Kwon and Jang [7] survey fake text detection across misinformation and language-model-generated text, showing that this field connects both social trust and NLP classification.",
        "Recent work also studies robustness. Murgia et al. [1] evaluate fine-tuned large language models as detectors under adversarial and multi-domain conditions. Their work is relevant to this project because a detector should not only perform well on one dataset, but should also remain reliable when writing style or domain changes. Su et al. [9] focus on educational tasks, which is directly related to this project because AI-generated essays create concerns for academic integrity.",
        "Several studies have proposed deep learning approaches for distinguishing generated and human-authored text. Blake et al. [6] use a Bi-LSTM and attention-based approach, demonstrating the value of sequence modeling and attention mechanisms. Wani et al. [11] propose an AI-based framework for discriminating human-authored and AI-generated text, while Al Bataineh et al. [8] introduce a benchmark dataset for comparative analysis. These studies support the idea that a meaningful project should include both model development and careful evaluation.",
        "Lightweight and classical methods remain important. Zhou et al. [10] propose a compression-based lightweight network for machine-generated text detection. In practical applications, lightweight models can be attractive because they are faster and easier to deploy. This is why the present project includes TF-IDF with Linear SVM, Logistic Regression, and Multinomial Naive Bayes. Classical models are still strong baselines when the dataset contains stable lexical and stylistic signals [20], [21].",
        "Transformer models are also central to this project. The Transformer architecture introduced by Vaswani et al. [12] changed modern NLP by using self-attention to model relationships between words. BERT introduced bidirectional contextual pretraining [13], while RoBERTa improved the BERT training recipe and showed strong performance across many NLP tasks [14]. The Hugging Face Transformers library made these models accessible for practical fine-tuning and deployment [15].",
        "The broader field of AI-generated content also includes image, video, and cross-modal data. Xu et al. [4] and Ai et al. [5] discuss AI-generated content beyond text, while Duan et al. [3] discuss human-AI collaboration in visual supervision. Although these works are not limited to text classification, they show that AIGC detection is part of a larger research direction involving trust, safety, and responsible AI.",
        "From a methodological point of view, this project combines older but still important NLP methods with modern Transformer models. TF-IDF is useful because it captures how important a term is in a document relative to a collection of documents [21]. Support Vector Machines are also well known for handling high-dimensional sparse features effectively [20]. These methods are computationally cheaper than large neural models and often create strong baselines in text classification.",
        "Modern Transformer models are different because they do not rely only on independent word counts. They process token sequences and learn contextual representations through self-attention [12]. BERT learns bidirectional representations, which helps it understand the role of a word based on both left and right context [13]. RoBERTa improves training choices such as data usage and optimization, which often improves downstream performance [14]. This is why BERT and RoBERTa were selected for the validation phase of the project.",
        "The implementation also depends on standard scientific Python tools. Scikit-learn provides reliable implementations of TF-IDF vectorization and classical machine learning algorithms [16]. NLTK supports basic linguistic preprocessing such as stopword removal and lemmatization [22]. PyTorch provides the deep learning backend for Transformer inference and fine-tuning [19], while Hugging Face Transformers provides the model and tokenizer interface used in this project [15]. These tools are widely used, which makes the work reproducible and easier to understand.",
    ]:
        para(doc, text)

    heading(doc, "5. Dataset Description")
    for text in [
        "The dataset used in this project is train_v2_drcat_02.csv. It is a DAIGT-style dataset designed for detecting AI-generated text. Each row contains a text sample and a target label. The label value 0 represents Human-Written text, and the label value 1 represents AI-Generated text. The dataset also includes metadata columns such as prompt_name, source, and RDizzl3_seven. The original loaded dataset contained 44,866 rows and 5 columns after skipping corrupted CSV lines.",
        "The dataset had a known parsing issue caused by malformed CSV content. A standard pandas read_csv call produced an EOF inside string error. To handle this issue, the data ingestion step used the Python parsing engine with bad-line skipping. This allowed the pipeline to continue without crashing while preserving the usable samples.",
    ]:
        para(doc, text)
    code_block(doc, 'df = pd.read_csv(DATA_PATH, engine="python", on_bad_lines="skip")')
    para(doc, "After selecting the required text and label columns, labels were converted to numeric values, invalid labels were removed, and duplicate samples were filtered. After preprocessing, the final usable dataset contained 44,860 rows and 4 columns. The class distribution was 27,369 Human-Written samples and 17,497 AI-Generated samples. This corresponds to approximately 61 percent Human-Written text and 39 percent AI-Generated text.")
    for text in [
        "The class distribution shows that the dataset is not perfectly balanced, but it is not extremely imbalanced either. A 61 percent and 39 percent split means both classes have enough examples for training and testing. Because the minority class still contains 17,497 examples, the project did not require aggressive resampling. Instead, stratified splitting was used so that both the training set and testing set preserved the same general class ratio.",
        "The text samples mainly consist of essays and paragraph-style responses. This is appropriate for the selected problem because AI-generated text detection is especially relevant in academic writing contexts. The dataset is large enough for classical models to learn lexical and stylistic patterns, and it is also large enough for fine-tuning Transformer models without depending on extremely small samples.",
        "The preprocessing step produced two important versions of the text. The normalized_text column preserved sentence structure for Transformer models, while the clean_text column applied stronger cleaning for the TF-IDF pipeline. This separation was intentional. Classical models benefit from reduced noise and normalized tokens, while Transformer models benefit from retaining more of the original sentence flow and contextual structure.",
    ]:
        para(doc, text)
    table(doc, ["Property", "Value"], [
        ["Dataset file", "train_v2_drcat_02.csv"],
        ["Task", "Binary text classification"],
        ["Class 0", "Human-Written"],
        ["Class 1", "AI-Generated"],
        ["Original shape", "44,866 rows and 5 columns"],
        ["Cleaned shape", "44,860 rows and 4 columns"],
        ["Training samples", "35,888"],
        ["Testing samples", "8,972"],
        ["TF-IDF features", "20,000"],
    ], "Table 2. Dataset summary used in the project.")
    table(doc, ["Class", "Samples", "Percentage"], [["Human-Written", "27,369", "61.00%"], ["AI-Generated", "17,497", "39.00%"]], "Table 3. Class distribution after robust data loading.")
    image(doc, CHARTS[0][0], CHARTS[0][1], width=5.8)

    heading(doc, "6. Methodology")
    for text in [
        "The methodology follows a structured machine learning pipeline. First, the dataset is loaded using robust error handling. Second, the text is normalized and cleaned. Third, the project branches into two modeling paths: classical NLP and Transformer validation. The classical path uses cleaned and lemmatized text with TF-IDF features, while the Transformer path uses normalized raw text so that contextual sentence structure is preserved.",
        "For the classical pipeline, text preprocessing includes HTML unescape, removal of invisible Unicode characters, removal of HTML tags, removal of URLs, lowercasing, regex-based cleaning, tokenization, stopword removal, and WordNet lemmatization. This creates a cleaner representation that is suitable for sparse vectorization. TF-IDF was then used to convert text into numerical features. TF-IDF is a well-known weighting method that balances term frequency with document frequency, allowing words that are distinctive in a document to receive more importance [21].",
        "The classical models were selected because they are standard algorithms for text classification and are suitable for an NLP course project. Multinomial Naive Bayes is fast and often works well with word frequency features. Logistic Regression is a strong linear classifier with probabilistic interpretation. Linear SVM is widely used for high-dimensional sparse text features and often performs strongly in classification tasks [20].",
        "For the Transformer pipeline, the normalized raw text was tokenized with Hugging Face tokenizers. BERT and RoBERTa were fine-tuned as sequence classification models. The maximum sequence length was 256 tokens, batch size was 8, and training was performed for 2 epochs using AdamW optimization, a linear learning rate scheduler, and CUDA GPU support. The final notebook confirms that training used a Tesla T4 GPU.",
        "The dataset was split into an 80 percent training set and a 20 percent testing set using stratification. Stratification was important because the dataset was moderately imbalanced. It preserved the proportion of Human-Written and AI-Generated examples in both training and testing sets. Finally, all models were evaluated on the same test set using Accuracy, Precision, Recall, and F1-score.",
    ]:
        para(doc, text)
    heading(doc, "6.1 Text Preprocessing Details", 2)
    for text in [
        "Text preprocessing was an important part of the project because raw text may contain many forms of noise. Some samples include URLs, irregular spacing, HTML-like content, punctuation, or invisible Unicode characters. If these issues are ignored, the vectorizer may treat irrelevant symbols as meaningful features. The preprocessing pipeline therefore begins by unescaping HTML entities and removing invisible characters. It then removes HTML tags and URLs before normalizing repeated whitespace.",
        "For the classical model path, the text is converted to lowercase because TF-IDF features are case-sensitive by default. Lowercasing reduces duplicate features such as Essay and essay. Regex cleaning is then used to remove non-alphabetic symbols. After that, tokenization is performed using whitespace splitting over the cleaned text. Stopwords are removed because common words such as the, is, and are usually carry less classification value in TF-IDF-based models. Lemmatization is applied to reduce words to a base form, which helps group related forms such as writes, writing, and written.",
        "For the Transformer path, the project uses normalized raw text instead of heavily lemmatized text. This is because Transformer tokenizers are designed to work with natural sentence structure. Removing too much punctuation or altering sentence flow may remove contextual clues that BERT and RoBERTa can use. The project therefore uses two text columns: clean_text for classical TF-IDF models and normalized_text for Transformer models.",
    ]:
        para(doc, text)
    heading(doc, "6.2 Model Training Strategy", 2)
    for text in [
        "The classical models were trained sequentially so that each model could be evaluated separately. Multinomial Naive Bayes provided a fast baseline. Logistic Regression provided a stronger linear model with balanced class weights. Linear SVM was calibrated so that confidence scores could be produced in the final application. Calibration was important because a normal LinearSVC model returns decision scores but not direct probabilities.",
        "The Transformer training strategy was designed to stay within Google Colab GPU limits. The maximum sequence length was set to 256 tokens and the batch size was set to 8. These choices reduce memory usage while still allowing the models to process essay-like text samples. The training loop used AdamW optimization, a linear learning rate scheduler, and mixed precision to improve training efficiency.",
        "Training loss and validation loss were tracked during the Transformer phase. This helped confirm whether the models were learning and whether validation behavior was stable. After training, both BERT and RoBERTa were evaluated on the test set using the same metrics as the classical models. The best Transformer model, RoBERTa, was exported using save_pretrained so that the Flask application could load it locally without downloading model weights from the internet.",
    ]:
        para(doc, text)
    table(doc, ["Stage", "Description"], [
        ["Data loading", "Robust CSV reading with bad-line skipping."],
        ["Cleaning", "Null removal, label validation, duplicate filtering, and short-text filtering."],
        ["Classical preprocessing", "Lowercasing, regex cleaning, stopword removal, and lemmatization."],
        ["Feature extraction", "TF-IDF with 20,000 maximum features and unigram-bigram range."],
        ["Classical training", "Multinomial Naive Bayes, Logistic Regression, and Linear SVM."],
        ["Transformer training", "BERT and RoBERTa fine-tuning with PyTorch and Hugging Face."],
        ["Evaluation", "Accuracy, Precision, Recall, and F1-score."],
        ["Deployment", "Flask GUI using saved model artifacts."],
    ], "Table 4. Summary of the complete methodology.")

    heading(doc, "7. Implementation")
    for text in [
        "The implementation was completed in Python using a Jupyter notebook for model development and a Flask application for deployment. Pandas and NumPy were used for data handling. NLTK was used for stopword removal and lemmatization [22]. Scikit-learn was used for TF-IDF vectorization and classical model training [16]. PyTorch and Hugging Face Transformers were used for Transformer fine-tuning and inference [15], [19]. Matplotlib and Seaborn were used to generate evaluation charts [17].",
        "The final notebook file is nlp_genai_text_detection.ipynb. It contains the data loading, preprocessing, feature extraction, training, evaluation, chart generation, and model export steps. The saved artifacts include the TF-IDF vectorizer, the best classical model, metadata files, and the exported RoBERTa Transformer model. The model artifacts were not retrained during application deployment. They were loaded directly for inference, which keeps the application consistent with the final trained notebook.",
        "The Flask application was designed with a clean light-theme interface. It includes a text input box, Analyze Text and Clear Text buttons, side-by-side result cards, confidence bars, a final decision card, dataset summary, model performance table, and performance charts. The backend exposes a POST /predict endpoint that accepts JSON input and returns a structured JSON response. It also exposes a /health endpoint to confirm whether the models are available.",
        "The inference logic is careful about artifact availability. If the classical model is missing, the app disables only the classical prediction. If the Transformer model is missing, the app disables only the Transformer prediction. This prevents the user interface from crashing and makes the system more reliable for local demonstration or deployment. The final decision logic uses both model outputs when both are available. If both models agree, the shared label is shown. If they disagree, the application reports model disagreement and asks the user to review confidence scores.",
    ]:
        para(doc, text)
    heading(doc, "7.1 Application Architecture", 2)
    for text in [
        "The deployed application follows a simple client-server structure. The frontend is written with HTML, CSS, and JavaScript. It displays the input area, buttons, result cards, confidence bars, dataset summary, metric tables, and charts. The backend is written in Flask. It loads the saved models once when the application starts and exposes routes for the homepage, health check, and prediction API.",
        "The /predict endpoint accepts JSON input with a text field. The backend validates that the input is not empty, computes input statistics, runs classical inference if the classical artifacts are available, and runs Transformer inference if the Transformer artifacts are available. The response is returned as JSON with a status field, input statistics, classical result, Transformer result, and final decision. This API design separates the interface from the model logic and makes the backend reusable for other frontends in the future.",
        "The app does not retrain any model during prediction. Retraining would be slow and unnecessary because the notebook already exported trained artifacts. Loading the models once at startup improves responsiveness. It also reduces the chance of inconsistent results between one request and another. Error handling is included so that missing artifacts or unusual user input do not expose raw Python errors to the user.",
    ]:
        para(doc, text)
    heading(doc, "7.2 User Interface Design", 2)
    for text in [
        "The GUI was designed to look clean, academic, and professional. The interface uses a light theme, readable spacing, rounded cards, soft shadows, and clear section headings. The design avoids icons, emojis, cartoon elements, and decorative symbols. This keeps the presentation formal and suitable for a university project demonstration.",
        "The result section is designed to support comparison. Classical NLP and Transformer predictions are shown side by side. Each card includes the model name, prediction label, confidence percentage, and confidence bar. The final decision card summarizes whether both models agree or whether model disagreement has been detected. This makes the output easier to explain during the live presentation.",
        "The lower part of the interface includes dataset summary, model performance table, and performance charts. This means the GUI is not only a prediction tool, but also a compact project dashboard. A viewer can understand the dataset, review the model metrics, and then test the system live from the same page.",
    ]:
        para(doc, text)
    table(doc, ["Component", "Technology Used"], [
        ["Programming language", "Python"],
        ["Notebook environment", "Google Colab and Jupyter Notebook"],
        ["Classical ML", "Scikit-learn"],
        ["NLP preprocessing", "NLTK"],
        ["Deep learning", "PyTorch"],
        ["Transformer models", "Hugging Face Transformers"],
        ["Visualization", "Matplotlib and Seaborn"],
        ["Web backend", "Flask"],
        ["Frontend", "HTML, CSS, and JavaScript"],
        ["Serialization", "Joblib and save_pretrained"],
    ], "Table 5. Tools and technologies used in the project.")
    table(doc, ["Artifact", "Purpose"], [
        ["tfidf_vectorizer.joblib", "Transforms cleaned text into TF-IDF vectors."],
        ["classical_model.joblib", "Stores the trained Linear SVM classifier."],
        ["classical_metadata.joblib", "Stores classical model name and label mapping."],
        ["transformer_model/model.safetensors", "Stores the trained RoBERTa model weights."],
        ["transformer_model/tokenizer.json", "Stores the local RoBERTa tokenizer."],
        ["transformer_metadata.joblib", "Stores Transformer model name and label mapping."],
    ], "Table 6. Saved artifacts used by the Flask application.")

    heading(doc, "8. Results and Evaluation")
    for text in [
        "The project evaluated three classical machine learning models and two Transformer models. The classical models were trained on TF-IDF features extracted from cleaned text. The Transformer models were trained on normalized raw text. The use of the same train-test split made the evaluation fair and easier to compare.",
        "Among the classical models, Linear SVM produced the best result with 0.9950 accuracy and 0.9936 F1-score. Logistic Regression also performed very strongly with 0.9938 accuracy and 0.9920 F1-score. Multinomial Naive Bayes was faster and simpler, but its scores were lower than the other two classical models. These results show that sparse TF-IDF features contain strong stylistic and lexical signals for this dataset.",
        "The Transformer results were also strong. RoBERTa achieved 0.9931 accuracy and 0.9912 F1-score, while BERT achieved 0.9924 accuracy and 0.9903 F1-score. RoBERTa slightly outperformed BERT in this experiment. Even though Transformers are more computationally expensive, they remain valuable because they model context more deeply than TF-IDF-based classical models [13], [14].",
        "The best overall result came from Linear SVM. This does not mean Transformers are weak; rather, it shows that for this dataset, the classical TF-IDF features were highly informative. The result also supports the practical value of comparing simple models with more complex models before deciding which model should be deployed.",
    ]:
        para(doc, text)
    for text in [
        "Accuracy measures the overall proportion of correct predictions. In this project, accuracy is useful because both classes have a good number of examples. However, accuracy alone can hide class-specific weaknesses. Precision measures how reliable the positive predictions are, while recall measures how many positive examples were correctly found. F1-score combines precision and recall, making it useful when comparing models across both types of errors.",
        "For this task, false positives and false negatives both matter. A false positive may label a human-written essay as AI-generated, which can be unfair to the writer. A false negative may allow generated text to pass as human-written, which weakens the purpose of the detector. Because of this, the report presents all four metrics rather than relying on only one score.",
        "The results show that the Linear SVM model has a very strong balance between precision and recall. Its precision of 0.9965 means that when it predicts AI-Generated text, it is usually correct. Its recall of 0.9906 means it also detects most AI-generated samples. RoBERTa has a slightly higher recall than Linear SVM, but lower precision. This indicates that RoBERTa was very sensitive to AI-generated examples, while Linear SVM had the best overall balance in the final comparison.",
    ]:
        para(doc, text)
    table(doc, ["Model", "Accuracy", "Precision", "Recall", "F1-score"], [
        ["Linear SVM", "0.9950", "0.9965", "0.9906", "0.9936"],
        ["Logistic Regression", "0.9938", "0.9977", "0.9863", "0.9920"],
        ["Multinomial Naive Bayes", "0.9766", "0.9801", "0.9594", "0.9697"],
    ], "Table 7. Classical model evaluation results.")
    table(doc, ["Model", "Accuracy", "Precision", "Recall", "F1-score"], [
        ["RoBERTa", "0.9931", "0.9856", "0.9969", "0.9912"],
        ["BERT", "0.9924", "0.9839", "0.9969", "0.9903"],
    ], "Table 8. Transformer model evaluation results.")
    table(doc, ["Best Model", "Accuracy", "Precision", "Recall", "F1-score"], [["Linear SVM", "0.9950", "0.9965", "0.9906", "0.9936"]], "Table 9. Best overall model based on the final notebook results.")
    for path, caption in CHARTS[1:]:
        image(doc, path, caption, width=5.9)

    heading(doc, "9. GUI Application and Live Demonstration")
    for text in [
        "The final project output is a Flask web application titled AI-Generated Text Detection System. The GUI is designed with a professional light theme and avoids decorative elements. It supports live testing by allowing a user to paste text and receive predictions from the saved Linear SVM model and saved RoBERTa model. This makes the system suitable for classroom demonstration because the results can be produced immediately without retraining the models.",
        "The interface begins with the project title and model availability panel. It shows whether the classical model and Transformer model have been loaded. The text analysis card contains the input area and the buttons used to analyze or clear the text. After prediction, the application displays a final decision, input statistics, separate model results, confidence percentages, and confidence bars.",
        "The live demonstration plan is simple. First, the Flask server is started locally using python app.py. Second, the browser is opened at http://127.0.0.1:5000. Third, a human-written paragraph is entered and analyzed. Fourth, an AI-generated paragraph is entered and analyzed. The screenshots below show both the initial interface and the resulting predictions.",
    ]:
        para(doc, text)
    for text in [
        "The GUI also helps communicate the project results to an audience that may not read the notebook code. A reviewer can see which models are available, how the input is submitted, how predictions are displayed, and how confidence values are represented. This is useful during a viva or project defense because it connects the backend machine learning work with a visible and testable output.",
        "The live test shown in the screenshots demonstrates two different cases. In the first case, the user enters a human-written sample and both models classify it as Human-Written with high confidence. In the second case, the user enters a more structured AI-generated style sample and both models classify it as AI-Generated with high confidence. These examples show that the application can process realistic paragraph-length input and return interpretable results quickly.",
    ]:
        para(doc, text)
    for path, caption in SCREENSHOTS:
        image(doc, path, caption, width=6.2)

    heading(doc, "10. Discussion")
    for text in [
        "The results show that the selected NLP pipeline achieved the main objectives of the project. The system successfully loads a noisy dataset, applies preprocessing, trains multiple models, evaluates them with standard metrics, exports the trained artifacts, and uses those artifacts in a working web application. The most important observation is that the classical Linear SVM model performed slightly better than the Transformer models on the test split. This outcome is reasonable because TF-IDF with a linear classifier can be very strong for datasets where word choice, repetition patterns, and stylistic markers separate the classes clearly.",
        "Another important observation is that high model scores should be interpreted carefully. AI-generated text detection can be sensitive to domain, generator type, prompt style, and adversarial rewriting [1]. A model that performs very well on one dataset may not always generalize equally well to new sources of AI-generated text. For this reason, the GUI shows both classical and Transformer predictions. When both models agree, the user can be more confident. When they disagree, the app reports model disagreement instead of hiding the uncertainty.",
        "The project is also useful from a learning perspective. It demonstrates fundamental NLP concepts required by the assignment, including tokenization, stopword removal, lemmatization, feature extraction, and text classification. It also extends the comparison by including Transformers, which are now a standard part of modern NLP. The final application connects the experimental notebook to a user-facing system, showing how trained models can be deployed for practical use.",
        "One reason the classical model performed so well may be the nature of the dataset. Many AI-generated samples contain repeated organizational patterns, smooth transitions, and consistent phrasing. TF-IDF can capture these lexical patterns effectively. Human-written samples may contain more irregular grammar, informal expressions, and topic-specific variation. Linear SVM can separate these signals well in a high-dimensional sparse feature space.",
        "The Transformer models, on the other hand, are valuable because they look beyond isolated word counts. They can represent context and sentence-level relationships. In a more diverse dataset, or in a setting where generated text has been heavily paraphrased, a Transformer model may become more important. This is why the final GUI includes both model families instead of relying only on the best classical score.",
        "From a deployment viewpoint, the classical model is faster and smaller. The saved TF-IDF vectorizer and Linear SVM model are lightweight compared with the RoBERTa model. RoBERTa provides a strong contextual benchmark but requires more disk space and computation. A practical production system could offer both: the classical model for fast screening and the Transformer model for deeper validation.",
    ]:
        para(doc, text)

    heading(doc, "11. Limitations")
    bullets(doc, [
        "The dataset is limited to the writing styles and sources included in train_v2_drcat_02.csv.",
        "The detector may be less reliable on text generated by future models or heavily paraphrased text.",
        "The Transformer model requires more memory and processing time than the classical model.",
        "The current GUI accepts pasted text only and does not yet support file uploads.",
        "The model gives a classification label and confidence score, but it does not fully explain which parts of the text influenced the decision.",
        "The application is designed for local and backend deployment; a standard Flask server cannot run directly as a static Netlify site.",
    ])

    heading(doc, "12. Future Enhancements")
    bullets(doc, [
        "Deploy the Flask backend on a cloud platform such as Render, Railway, Hugging Face Spaces, or PythonAnywhere.",
        "Add PDF and Word document upload support for longer document analysis.",
        "Add batch prediction for multiple texts at once.",
        "Train on newer datasets containing outputs from more recent language models.",
        "Add multilingual AI-generated text detection for languages such as Urdu and English.",
        "Add explainability methods to highlight influential words or phrases.",
        "Add an admin dashboard for storing previous analyses and model decisions.",
        "Improve robustness against paraphrasing and adversarial editing.",
        "Compare additional models such as DeBERTa, DistilBERT, and ensemble classifiers.",
        "Add authentication and usage logging for institutional deployment.",
    ])

    heading(doc, "13. Conclusion")
    for text in [
        "This project successfully developed a complete Natural Language Processing system for AI-generated text detection. The system follows the required academic structure and demonstrates both foundational NLP techniques and modern deep learning methods. The dataset was loaded with robust parsing, cleaned, normalized, and prepared for modeling. Classical models were trained using TF-IDF features, and Transformer models were fine-tuned using normalized raw text.",
        "The final results show that Linear SVM achieved the best overall score, with 0.9950 accuracy and 0.9936 F1-score. RoBERTa and BERT also performed very well, confirming the value of contextual Transformer models. The comparison shows that classical NLP models remain highly effective when strong text features are available, while Transformers provide a powerful alternative for deeper contextual modeling.",
        "The Flask GUI completes the project by turning the trained models into a usable application. Users can enter text, view predictions from both model families, examine confidence values, and review the final decision. Overall, the project meets the assignment goal of implementing a meaningful NLP-based system, applying text preprocessing and classification, generating interpretable results, and presenting the work in a professional technical report.",
    ]:
        para(doc, text)

    doc.add_page_break()
    heading(doc, "14. References")
    for idx, ref in enumerate(REFERENCES, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.25)
        p.paragraph_format.line_spacing = 1.0
        add_run(p, f"[{idx}] {ref}", size=10)

    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            run.font.color.rgb = RGBColor(0, 0, 0)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        run.font.name = "Times New Roman"

    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build_report()
