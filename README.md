<div align="center">

# 👋 Hi, I'm Shayan Amouzadeh

### 🎓 B.Sc. Computer Engineering · 🔬 Prospective M.Sc. Researcher (AI, ML & Reliable Systems)
**Semnan University (2022 – 2026) · Seeking Thesis-Based M.Sc. Opportunities in Canada 🇨🇦**

<p>
  I build systems from the bit level up — from bare-metal ARM assembly and bit-exact IEEE 754 arithmetic verification, to single-GPU multimodal clinical AI, audited RAG pipelines, and production LLM platforms.
</p>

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

## 👋 About Me

I hold a **B.Sc. in Computer Engineering (Software Engineering Specialization)** from **Semnan University** (Sep 2022 – Sep 2026) and I am currently applying for **thesis-based M.Sc. programs in Canada**. My research and engineering work spans the full computing stack — from verifying an IEEE 754 floating-point datapath against hardware FPUs across 32M+ test cases and writing bare-metal ARMv7-A framebuffer code, to engineering a single-GPU multimodal clinical AI suite with Dual-LoRA LLMs and FAISS RAG, and deploying a production multi-tenant AI platform for my undergraduate thesis.

- 🎯 **Currently:** Computer Engineer & IT Specialist at **Khakab Sazeh Ghomes Co.**; preparing M.Sc. applications and refining reproducible open-source research artifacts
- 🔬 **Research Philosophy:** Empirical rigor and reproducibility first — patient-disjoint evaluation with bootstrap CIs, differential hardware testing, and multi-compiler CI verification
- 🧩 **Enjoy:** Problems that bridge **applied AI/ML** and **deterministic, verifiable systems**, turning messy real-world data into fast, auditable tools
- 🤝 **Open to:** M.Sc. thesis supervision, academic research collaborations, and open-source contributions

---

## 🔬 Research & Technical Interests

| Research Track | Focus Areas | Representative Work |
| :--- | :--- | :--- |
| 🧠 **Artificial Intelligence & Machine Learning** | Large Language Models (LLMs) & Agentic AI, Natural Language Processing (NLP), Multimodal & Trustworthy AI, Deep Learning, Reinforcement Learning, Intelligent Decision Systems | [MedVision & Clinical LLM Studio](https://github.com/Shayan-Amz/MedVision), [Zenodo Preprint (v4.0)](https://doi.org/10.5281/zenodo.24906252), [Amlak-e-Man Voice & LLM Pipeline](https://github.com/Shayan-Amz/Real-Estate-File-Manager-Project), [Movie ML Pipeline](https://github.com/Shayan-Amz/Movie-ML-Pipeline) |
| ⚙️ **Software Engineering & Computer Systems** | Automated Testing & Formal/Differential Verification, High-Performance & Deterministic Computing, Computer Graphics, Secure Web Architectures | [IEEE 754 FPU Verification](https://github.com/Shayan-Amz/Floating-Point-ALU), [ARMv7-A VGA Renderer & Unicorn CI](https://github.com/Shayan-Amz/ARM-Assembly-Flag-Renderer), [CPU Software Rasterizer (`softgl`)](https://github.com/Shayan-Amz/OpenGL-Dream-Village), [Amlak-e-Man Security & RBAC](https://github.com/Shayan-Amz/Real-Estate-File-Manager-Project) |

---

## 📄 Preprint & Undergraduate Thesis

### 🩺 Preprint (2026)
> **Amouzadeh, S. (2026).** *MedVision v4.0: A Single-GPU Modular Multimodal Clinical AI Suite for Thoracic Radiology Triage, Explainable Localization, and Audited Medical RAG.* Zenodo Preprint (v4.0).

[[https://img.shields.io/badge/DOI-10.5281%2Fzenodo.24906252-007EC6?style=flat-square&logo=zenodo&logoColor=white]](https://doi.org/10.5281/zenodo.24906252)
[[https://img.shields.io/badge/Code-MedVision-181717?style=flat-square&logo=github&logoColor=white]](https://github.com/Shayan-Amz/MedVision)

### 🏛️ Undergraduate Thesis (Grade: 19.50 / 20.00)
> **Design & Implementation of an Intelligent Real Estate Management System Using Artificial Intelligence & Modular Client-Server Architecture**  
> *Advisor: Dr. Morteza Dorrigiv · Faculty of Electrical and Computer Engineering, Semnan University*

[[https://img.shields.io/badge/Live_Platform-amlak--e--man.ir-2EA043?style=flat-square&logo=googlechrome&logoColor=white]](https://amlak-e-man.ir)
[[https://img.shields.io/badge/Code-Real--Estate--File--Manager-181717?style=flat-square&logo=github&logoColor=white]](https://github.com/Shayan-Amz/Real-Estate-File-Manager-Project)

---

## 🚀 Flagship Research & Systems Projects

| Project | Stack | Highlights & Empirical Results |
| :--- | :--- | :--- |
| 🩺 **[MedVision & Clinical LLM Studio](https://github.com/Shayan-Amz/MedVision)** | `PyTorch` · `QLoRA/PEFT` · `Qwen2.5-7B` · `DenseNet-121` · `ConvNeXt-Small` · `PSPNet` · `FAISS` · `FastAPI` · `n8n` | **Thoracic Vision Ensemble:** Patient-disjoint NIH ChestX-ray14 split (69k train / 8.6k val / 25,596 test across 2,797 unique patients, 0 overlap) achieving **0.8213 Mean AUROC** (95% cluster bootstrap CI `[0.8151, 0.8267]`; best on 14/14 classes). **Clinical LLM & RAG:** Dual-LoRA 4-bit NF4 Qwen2.5-7B achieving **78.50%** Fair Logit accuracy on held-out PubMedQA (*p* = 1.29×10⁻¹⁴ vs. 39.50% base), **64.80%** on MedMCQA with 175k-passage FAISS + Cross-Encoder Train-Bank RAG, and **79.32%** Micro-F1 on IU-Xray. **Single-GPU System:** Runs 4 GPU-resident models + Dual-LoRA concurrently in **6.52 GB VRAM** (**2.53 s** latency) with lung-gated Grad-CAM++, OOD filtering, SQLite DPO vault, and a Lexical Clinical Safety Filter (**0/238** lexical contradictions on external IU-Xray). |
| 🏢 **[Intelligent Real-Estate CRM — Amlak-e-Man](https://github.com/Shayan-Amz/Real-Estate-File-Manager-Project)** | `PHP 8 (PDO)` · `MySQL` · `Vanilla JS PWA` · `Whisper-large-v3` · `OpenRouter LLM` · `Neshan Leaflet SDK` | Production multi-tenant CRM (7-table MySQL schema, 17 REST action handlers, 15 s sync protocol, 3-role RBAC across 3 commercial tiers). **Voice & LLM Pipeline:** Browser 16 kHz PCM-16 WAV → provider-switchable Whisper-large-v3 STT → OpenRouter LLM agent governed by a 16-rule Persian JSON contract, prompt-injection guardrails, and 26-field server allow-list. **Security & Evaluation:** 30h HMAC-SHA256 tenant tokens, 150 req/min rate limiter, dual-stage watermarking, **47 automated tests**, and an offline Persian WER & F1 evaluation console (HS256 JWT). |
| ⚙️ **[IEEE 754 Single-Precision FPU](https://github.com/Shayan-Amz/Floating-Point-ALU)** | `C++17 (constexpr)` · `CMake` · `4-Way Cross-Platform CI` | Bit-exact, compile-time (`constexpr`) header-only software model of an IEEE 754 `binary32` arithmetic datapath (`add`, `sub`, `mul`, `div`, all 4 rounding modes, subnormals, signed zeros, ±∞, qNaN/sNaN propagation, and bitwise trace inspection). Verified via **32,026,992 differential operand-pair checks** against the host FPU (`fesetround()`) with **0 mismatches** on a 4-way GCC / Clang / AppleClang / MSVC CI matrix (`-frounding-math`, `/fp:strict`). |
| 🖥️ **[Bare-Metal ARMv7-A VGA Renderer](https://github.com/Shayan-Amz/ARM-Assembly-Flag-Renderer)** | `ARMv7-A Assembly` · `Python Unicorn` · `GNU/Zig CI` | AAPCS-compliant leaf routine filling the DE1-SoC memory-mapped `320×240` RGB565 VGA framebuffer (`0xC8000000`) using caller-saved registers (`r0–r3`) with zero stack spills. Instrumented in CI via a **Python Unicorn CPU emulator**, reducing executed instructions from **353,286 to 116,201 (−67% / 3.04×)** and eliminating **9,216** out-of-bounds writes and **46,080** redundant padding writes. |
| 🎬 **[Box-Office Scraping & Recommender Pipeline](https://github.com/Shayan-Amz/Movie-ML-Pipeline)** | `Python 3.10+` · `Pandas` · `BeautifulSoup4` · `Streamlit` · `Pytest` · `Ruff CI` | Pip-installable `src`-layout pipeline scraping 12 years (2013–2024) of Iranian box-office archives into a clean **686-film × 52-column** dataset with Persian numeral normalization and **43 multi-label one-hot genre features** (102 unique signatures). Deterministic content-based Top-K recommender inside a cached Streamlit UI, backed by **14 pytest unit tests** and Ruff CI across Python 3.10 & 3.12. |

### 🧩 Additional Open-Source & Verification Projects

- 🏡 **[Deterministic Graphics Pipeline & CPU Software Rasterizer (`softgl`)](https://github.com/Shayan-Amz/OpenGL-Dream-Village)** · `C++17 / C99 / OpenGL` — Authored `softgl` (49 GL/GLUT entry points, 28 unit tests) with pixel-exact CI regression (`--max-diff-ppm 0` across 4 scenes); scene geometry attributed to [krishnodey/Dream-Village](https://github.com/krishnodey/Dream-Village).
- 🧮 **[Exact-Optimal Fractional Knapsack & DP Benchmark Suite](https://github.com/Shayan-Amz/Fractional-Knapsack-Greedy)** · `C++17 / Python` — Verified `O(n log n)` greedy solver across **328,582 checks** (0 failures, 4-way CI; **1.86 ms** vs. **26.38 s** DP at *n* = 20,000).
- 🏆 **[Full-Stack Stochastic World Cup Simulator & Analyzer](https://github.com/Shayan-Amz/World-Cup-Simulator-And-Analyzer)** · `JS / PHP 8 / MySQL / Docker` — Containerized 16-team tournament engine drawn from 178 rated national teams, evaluated via a **100,000-match Monte-Carlo study**.
- 🏫 **[Unity 6 Reactive School Directory UI](https://github.com/Shayan-Amz/Unity-School-Directory-UI)** · `Unity 6 / C#` — Tabbed student/teacher directory with prefab-based list rendering, live reactive search, and LINQ sorting on uGUI + TextMeshPro.

---

## 🛠️ Technical Skills

<p align="center">
  <img src="https://skillicons.dev/icons?i=py,cpp,c,cs,php,js,html,css,pytorch,sklearn,fastapi&perline=11" alt="Python, C++, C, C#, PHP, JavaScript, HTML, CSS, PyTorch, Scikit-learn, FastAPI" />
  <br />
  <img src="https://skillicons.dev/icons?i=mysql,sqlite,docker,cmake,unity,git,github,githubactions,vscode,visualstudio,selenium&perline=11" alt="MySQL, SQLite, Docker, CMake, Unity, Git, GitHub, GitHub Actions, VS Code, Visual Studio, Selenium" />
</p>

<p align="center">
  <img src="https://img.shields.io/badge/PyTorch-EE4C2C?style=flat-square&logo=pytorch&logoColor=white" alt="PyTorch" />
  <img src="https://img.shields.io/badge/Hugging_Face-FFD21E?style=flat-square&logo=huggingface&logoColor=black" alt="Hugging Face" />
  <img src="https://img.shields.io/badge/PEFT_%2F_QLoRA-4B32C3?style=flat-square" alt="PEFT / QLoRA" />
  <img src="https://img.shields.io/badge/FAISS_RAG-0467DF?style=flat-square" alt="FAISS RAG" />
  <img src="https://img.shields.io/badge/Whisper_STT-412991?style=flat-square&logo=openai&logoColor=white" alt="Whisper STT" />
  <img src="https://img.shields.io/badge/FastAPI-009688?style=flat-square&logo=fastapi&logoColor=white" alt="FastAPI" />
  <img src="https://img.shields.io/badge/n8n-EA4B71?style=flat-square&logo=n8n&logoColor=white" alt="n8n" />
  <img src="https://img.shields.io/badge/OpenGL-5586A4?style=flat-square&logo=opengl&logoColor=white" alt="OpenGL" />
  <img src="https://img.shields.io/badge/ARMv7--A-0091BD?style=flat-square&logo=arm&logoColor=white" alt="ARMv7-A" />
  <img src="https://img.shields.io/badge/IEEE_754-00629B?style=flat-square&logo=ieee&logoColor=white" alt="IEEE 754" />
  <img src="https://img.shields.io/badge/Pytest-0A9EDC?style=flat-square&logo=pytest&logoColor=white" alt="Pytest" />
  <img src="https://img.shields.io/badge/Ruff-D7FF64?style=flat-square&logo=ruff&logoColor=black" alt="Ruff" />
</p>

| Category | Skills & Tools |
| :--- | :--- |
| 💻 **Programming Languages** | C++ (`C++17`, STL, `constexpr`), Python 3, ARMv7-A Assembly, C#, PHP 8, JavaScript (ES2017+), SQL, C99, HTML5 / CSS3 |
| 🧠 **ML, Deep Learning & Classical AI** | PyTorch, Torchvision, Hugging Face Transformers, PEFT / QLoRA (4-bit NF4), DPO, Scikit-learn, Neural Networks (MLP, CNN, RNN), Reinforcement Learning, Soft Computing & Metaheuristics (Fuzzy Logic, ANFIS, GA, ACO), Heuristic & Graph Search (`A*`, BFS, DFS, Dijkstra, Minimax) |
| 🔍 **Applied AI, NLP & Data Analytics** | FAISS & Cross-Encoder RAG (Sentence-Transformers), Grad-CAM++, FastAPI, n8n Workflow Automation, LLM Structured Extraction (OpenRouter, Prompt-Injection Guardrails), Whisper STT, Persian NLP Normalization, NumPy, Pandas, BeautifulSoup4, Streamlit, WER/F1 Evaluation |
| ⚙️ **Systems & Verification** | IEEE 754 Arithmetic Modeling, Differential FPU Testing (`fesetround`), Deterministic Software Rasterization, Unicorn CPU Emulation, Bare-Metal Memory-Mapped I/O (DE1-SoC VGA) |
| 🌐 **Web, Databases & Security** | RESTful APIs, Zero-Dependency PWA/SPA, Map Leaflet SDK, MySQL / MariaDB / SQLite (PDO, Schema Design & Migrations), Stateless HMAC-SHA256 & HS256 JWT Auth (RFC 7519), Rate Limiting |
| 🎮 **Graphics, Game Engines & DevOps** | OpenGL / FreeGLUT, Unity 6 (uGUI, URP 2D, LINQ, ScriptableObjects, Addressables, Object Pooling, Android Profiling), Entitas ECS, FSM, GitHub Actions (Multi-OS Matrix CI), CMake, GCC / Clang / MSVC, Docker, Pytest, Ruff, Puppeteer |

---

## 🎓 Education

**B.Sc. in Computer Engineering (Software Engineering Specialization)**  
*Semnan University, Faculty of Electrical and Computer Engineering — Semnan, Iran* · **Sep 2022 – Sep 2026**

- 📊 **Academic Standing:** Selected Core CS/CE Average: **18.03 / 20.00** (21 Courses) · Final Year GPA: **17.03 / 20.00** · Last 2 Years GPA: **16.93 / 20.00**
- 📝 **B.Sc. Thesis:** *Design & Implementation of an Intelligent Real Estate Management System* (**19.50 / 20.00**, Advisor: Dr. Morteza Dorrigiv)
- 📚 **Selected Core Coursework:** Information Technology (`20.00`), Programming Languages Design (`19.50`), Computer Networks Lab (`19.50`), Software Engineering (`19.25`), Operating Systems Lab (`19.25`), Web Programming (`18.50`), Linear Algebra (`18.00`), Data Structures & Algorithms (`17.50`)

---

## 💼 Professional & Industry Experience

### 💻 Computer Engineer & IT Specialist — **Khakab Sazeh Ghomes Co.** *(Semnan, Iran)*
*Mar 2025 – Present (Part-Time during B.Sc.; Full-Time since Sep 2026)*
- Manage internal network infrastructure, hardware/software provisioning, and daily system administration across company operations.
- Design and maintain relational databases and automated financial/engineering billing and project-scheduling workflows.

### 🎮 Game Developer & Software Engineering Intern — **Sargarmi Sazan Aseman Omid (SinSin Studios)** *(Semnan, Iran)*
*Jul 2025 – Dec 2025 (Part-Time)*
- **Reusable League & Progression Module:** Architected a decoupled, cross-title League & Competitive Ranking module in Unity (C#) supporting tiered divisions, seasonal leaderboards, promotion/relegation rules, and automated reward distribution.
- **Data-Driven Content Pipelines:** Designed structured metadata schemas, level serialization pipelines, and weekly content-update configurations powering live commercial Android titles, including the **500K+ download *Jadvalestan*** crossword series and **10,000+ level *Tile Match***.
- **Gameplay Logic & ECS:** Engineered core gameplay state machines with **Entitas ECS** — deterministic movement/capture rules, real-time sync, and offline heuristic AI for *Ludo Club*, plus multi-layer tile-occlusion and 3-match tray logic for *Tile Match*.
- **UI & Performance Engineering:** Built responsive 2D UI layouts, custom Persian virtual keyboards, and zoom/pan grids in Unity uGUI/URP 2D with memory pooling for stable Android frame times.

---

## 📫 Contact & Academic Links

<p align="center">
  <a href="https://orcid.org/0009-0002-5518-1729"><img src="https://img.shields.io/badge/ORCID-0009--0002--5518--1729-A6CE39?style=flat-square&logo=orcid&logoColor=white" alt="ORCID" /></a>
  <a href="https://shayan-amz.github.io"><img src="https://img.shields.io/badge/Portfolio-shayan--amz.github.io-111827?style=flat-square&logo=githubpages&logoColor=white" alt="Portfolio" /></a>
  <a href="https://www.linkedin.com/in/shayan-amouzadeh"><img src="https://img.shields.io/badge/LinkedIn-shayan--amouzadeh-0A66C2?style=flat-square&logo=linkedin&logoColor=white" alt="LinkedIn" /></a>
  <a href="mailto:shayanamz.7687@gmail.com"><img src="https://img.shields.io/badge/Email-shayanamz.7687@gmail.com-EA4335?style=flat-square&logo=gmail&logoColor=white" alt="Email" /></a>
</p>

<p align="center">
  <sub>Thanks for visiting — feel free to reach out regarding M.Sc. thesis supervision, research collaborations, or anything at the intersection of AI and systems.</sub>
</p>
