<div align="center">

# Shayan Amouzadeh

**Computer Engineering Graduate (B.Sc.) · Prospective M.Sc. Researcher (AI, ML & Reliable Systems)**  
*Semnan University (2022 – 2026) · Seeking Thesis-Based M.Sc. Opportunities in Canada*

<p>
  <a href="https://orcid.org/0009-0002-5518-1729">
    <img src="https://img.shields.io/badge/ORCID-A6CE39?style=for-the-badge&logo=orcid&logoColor=white" alt="ORCID" />
  </a>
  <a href="https://shayan-amz.github.io">
    <img src="https://img.shields.io/badge/Portfolio-111827?style=for-the-badge&logo=githubpages&logoColor=white" alt="Portfolio" />
  </a>
  <a href="https://doi.org/10.5281/zenodo.24906252">
    <img src="https://img.shields.io/badge/Zenodo_Preprint-024DAD?style=for-the-badge&logo=zenodo&logoColor=white" alt="Zenodo Preprint" />
  </a>
  <a href="https://www.linkedin.com/in/shayan-amouzadeh">
    <img src="https://img.shields.io/badge/LinkedIn-0A66C2?style=for-the-badge&logo=linkedin&logoColor=white" alt="LinkedIn" />
  </a>
  <a href="mailto:shayanamz.7687@gmail.com">
    <img src="https://img.shields.io/badge/Email-EA4335?style=for-the-badge&logo=gmail&logoColor=white" alt="Email" />
  </a>
</p>

</div>

---

## About Me

I hold a **B.Sc. in Computer Engineering (Software Engineering Specialization)** from **Semnan University** (Sep 2022 – Sep 2026; Core CS/CE GPA: **18.03/20**, Final Year: **17.03/20**, Last 2 Years: **16.93/20**). My work sits at the intersection of **applied machine learning** and **verifiable, deterministic systems**—spanning single-GPU multimodal clinical AI and audited RAG pipelines, human-in-the-loop LLM systems, bit-exact IEEE 754 arithmetic verification, and bare-metal ARM emulation.

I care deeply about **empirical rigor and reproducibility**: patient-disjoint evaluation with bootstrap confidence intervals, differential testing against hardware FPUs, and multi-compiler CI verification.

---

## Research Interests

| Track | Focus Areas |
| :--- | :--- |
| **Artificial Intelligence & Machine Learning** | Large Language Models (LLMs) & Agentic AI, Natural Language Processing (NLP), Multimodal & Trustworthy AI, Deep Learning, Reinforcement Learning, Intelligent Decision Systems |
| **Software Engineering & Computer Systems** | Automated Testing & Formal/Differential Verification, High-Performance & Deterministic Computing, Computer Graphics, Secure Web Architectures |

---

## Preprint & Undergraduate Thesis

- **Preprint (2026):** **Amouzadeh, S.** *MedVision v4.0: A Single-GPU Modular Multimodal Clinical AI Suite for Thoracic Radiology Triage, Explainable Localization, and Audited Medical RAG.* Zenodo Preprint (v4.0).  
  [[https://img.shields.io/badge/DOI-10.5281%2Fzenodo.24906252-007EC6?style=flat-square]](https://doi.org/10.5281/zenodo.24906252) [[https://img.shields.io/badge/GitHub-MedVision-181717?style=flat-square&logo=github]](https://github.com/Shayan-Amz/MedVision)

- **B.Sc. Thesis (Grade: 19.50 / 20.00):** *Design & Implementation of an Intelligent Real Estate Management System Using Artificial Intelligence & Modular Client-Server Architecture* — Advisor: Dr. Morteza Dorrigiv, Semnan University.  
  [[https://img.shields.io/badge/Live-amlak--e--man.ir-2EA043?style=flat-square]](https://amlak-e-man.ir) [[https://img.shields.io/badge/GitHub-Repository-181717?style=flat-square&logo=github]](https://github.com/Shayan-Amz/Real-Estate-File-Manager-Project)

---

## Flagship Research & Systems Projects

| Project | Domain & Stack | Key Engineering & Empirical Results |
| :--- | :--- | :--- |
| **[MedVision & Clinical LLM Studio](https://github.com/Shayan-Amz/MedVision)** | Multimodal Medical AI<br>`PyTorch` `QLoRA/PEFT` `Qwen2.5-7B` `DenseNet-121` `ConvNeXt` `FAISS` `FastAPI` `n8n` | Patient-disjoint NIH ChestX-ray14 ensemble (**0.8213 Mean AUROC**, 95% cluster bootstrap CI `[0.8151, 0.8267]`, best on 14/14 classes); Dual-LoRA 4-bit Qwen2.5-7B achieving **78.50%** Fair Logit accuracy on held-out PubMedQA (*p* = 1.29×10⁻¹⁴) and **64.80%** on MedMCQA with 175k-passage FAISS + Cross-Encoder RAG; runs 4 GPU models + Dual-LoRA concurrently in **6.52 GB VRAM** (**2.53 s** latency) with Grad-CAM++, OOD filtering, and Lexical Clinical Safety Filter (**0/238** lexical contradictions on external IU-Xray). |
| **[Intelligent Real-Estate CRM — Amlak-e-Man](https://github.com/Shayan-Amz/Real-Estate-File-Manager-Project)** | Applied AI & Secure Web<br>`PHP 8` `MySQL` `Vanilla JS PWA` `Whisper-large-v3` `OpenRouter LLM` `Neshan SDK` | Production multi-tenant platform (7-table schema, 17 REST handlers, 3-role RBAC); browser 16 kHz WAV → Whisper-large-v3 STT → LLM extraction governed by a 16-rule Persian JSON contract, prompt-injection guardrails, and 26-field server allow-list; hardened with 30h HMAC-SHA256 tenant tokens, 150 req/min rate limiting, **47 automated tests**, and an offline Persian WER/F1 evaluation console (HS256 JWT). |
| **[IEEE 754 Single-Precision FPU](https://github.com/Shayan-Amz/Floating-Point-ALU)** | Hardware Arithmetic Verification<br>`C++17 (constexpr)` `CMake` `4-Way CI` | Bit-exact, compile-time header-only software model of IEEE 754 `binary32` (`add/sub/mul/div`, all 4 rounding modes, subnormals, signed zeros, ±∞, NaN propagation); verified via **32,026,992 differential operand-pair checks** against the host FPU (`fesetround()`) with **0 mismatches** across GCC, Clang, AppleClang, and MSVC CI. |
| **[Bare-Metal ARMv7-A VGA Renderer](https://github.com/Shayan-Amz/ARM-Assembly-Flag-Renderer)** | Low-Level Systems & Emulation<br>`ARMv7-A Assembly` `Python Unicorn` `GNU/Zig CI` | AAPCS-compliant leaf routine writing packed RGB565 pixel pairs directly to the DE1-SoC VGA framebuffer (`0xC8000000`) with zero stack spills; instrumented in CI with a Python Unicorn emulator, reducing executed instructions by **67% (3.04×: 353,286 → 116,201)** and eliminating **9,216** out-of-bounds writes. |
| **[Box-Office Scraping & Recommender Pipeline](https://github.com/Shayan-Amz/Movie-ML-Pipeline)** | Data Engineering & RecSys<br>`Python 3.10+` `Pandas` `BS4` `Streamlit` `Pytest` `Ruff` | `src`-layout pipeline scraping 12 years (2013–2024) of Iranian box-office archives into a **686 × 52** dataset with 43 multi-label genre features and deterministic content-based Top-K ranking, backed by **14 pytest unit tests** and Ruff CI across Python 3.10/3.12. |

### Additional Open-Source & Verification Projects

- **[Deterministic Graphics Pipeline & CPU Software Rasterizer (`softgl`)](https://github.com/Shayan-Amz/OpenGL-Dream-Village)** · `C++17 / C99 / OpenGL` — Custom software rasterizer (49 GL/GLUT entry points, 28 unit tests) enforcing pixel-exact CI regression (`--max-diff-ppm 0` across 4 scenes).
- **[Exact-Optimal Fractional Knapsack & DP Benchmark Suite](https://github.com/Shayan-Amz/Fractional-Knapsack-Greedy)** · `C++17 / Python` — Verified `O(n log n)` greedy solver across **328,582 checks** (0 failures, 4-way CI; **1.86 ms** vs. 26.38 s DP at *n* = 20,000).
- **[Stochastic World Cup Simulator & Analyzer](https://github.com/Shayan-Amz/World-Cup-Simulator-And-Analyzer)** · `JS / PHP 8 / MySQL / Docker` — Containerized 16-team tournament engine over 178 national teams, evaluated via a **100,000-match Monte-Carlo study**.
- **[Unity 6 Reactive School Directory UI](https://github.com/Shayan-Amz/Unity-School-Directory-UI)** · `Unity 6 / C#` — Prefab-based list rendering with live reactive search and LINQ sorting on uGUI + TextMeshPro.

---

## Technical Skills

| Category | Technologies & Methods |
| :--- | :--- |
| **Languages** | C++ (`C++17`, STL, `constexpr`), Python 3, ARMv7-A Assembly, C#, PHP 8, JavaScript (ES2017+), SQL, C99, HTML5/CSS3 |
| **AI, ML & NLP** | PyTorch, Torchvision, Hugging Face Transformers, PEFT / QLoRA (4-bit NF4), DPO, FAISS & Cross-Encoder RAG, Grad-CAM++, Whisper STT, LLM Structured Extraction, Scikit-learn, Reinforcement Learning, Metaheuristics (GA, ACO, ANFIS), WER/F1 Evaluation |
| **Systems & Verification** | IEEE 754 Arithmetic Modeling, Differential FPU Testing (`fesetround`), Deterministic Software Rasterization, Unicorn CPU Emulation, Bare-Metal Memory-Mapped I/O |
| **Web, Data & Security** | FastAPI, RESTful APIs, n8n, MySQL / MariaDB / SQLite (PDO, Migrations), Stateless HMAC-SHA256 & HS256 JWT (RFC 7519), Zero-Dependency PWA, Pandas, NumPy, Streamlit |
| **Graphics, Engines & DevOps** | OpenGL / FreeGLUT, Unity 6 (uGUI, URP 2D, Entitas ECS, Addressables, Android Profiling), GitHub Actions (Multi-OS Matrix CI), CMake, GCC / Clang / MSVC, Docker, Pytest, Ruff, Puppeteer |

---

## Experience & Education

- **Computer Engineer & IT Specialist** · *Khakab Sazeh Ghomes Co., Semnan, Iran* *(Mar 2025 – Present; Full-Time since Sep 2026)*  
  Enterprise IT & network administration, relational database design, and automated financial/engineering billing workflows.
- **Game Developer & Software Engineering Intern** · *Sargarmi Sazan Aseman Omid (SinSin Studios)* *(Jul 2025 – Dec 2025)*  
  Architected a decoupled studio-wide League & Progression module in Unity (C#), Entitas ECS gameplay state machines, and data-driven content pipelines powering live Android titles (*Jadvalestan* 500K+ downloads, *Tile Match* 10,000+ levels).
- **B.Sc. in Computer Engineering** · *Semnan University, Iran* *(Sep 2022 – Sep 2026)*  
  Selected Core CS/CE Average: **18.03/20** · Selected coursework: Information Technology (20.00), Programming Languages Design (19.50), Computer Networks Lab (19.50), Software Engineering (19.25), OS Lab (19.25), Linear Algebra (18.00).

---

<p align="center">
  <sub>Open to M.Sc. thesis supervision, research collaborations, and open-source work in AI/ML and reliable systems — feel free to reach out via <a href="mailto:shayanamz.7687@gmail.com">email</a>.</sub>
</p>
