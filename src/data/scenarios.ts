import type { StylePreset } from '../lib/ooxml';

export type RouteKey = 'chatgpt' | 'markdown' | 'latex';

export interface ProofCard {
  title: string;
  tag: string;
  body: string;
  caption: string;
  imageSrc: string;
  imageAlt: string;
  imageWidth: number;
  imageHeight: number;
}

export interface ProofSectionCopy {
  eyebrow: string;
  heading: string;
  intro: string;
  cards: [ProofCard, ProofCard];
  privacyBand: {
    heading: string;
    body: string;
    highlights: string[];
  };
}

export interface ComparisonRow {
  method: string;
  mathEquations: string;
  tablesAndLayout: string;
  privacy: string;
  cleanupNeeded: string;
  highlight?: boolean;
}

export interface ComparisonSectionCopy {
  eyebrow: string;
  heading: string;
  intro: string;
  columns: [string, string, string, string, string];
  rows: ComparisonRow[];
}

export interface FaqItem {
  question: string;
  answer: string;
}

export interface FaqSectionCopy {
  eyebrow: string;
  heading: string;
  items: FaqItem[];
}

export interface RouteScenario {
  key: RouteKey;
  path: string;
  navLabel: string;
  title: string;
  description: string;
  defaultInputMode: 'rich' | 'markdown';
  defaultPreset: StylePreset;
  paperEyebrow: string;
  sourcePlaceholder: string;
  uploadHighlight: boolean;
  sampleLabel: string;
  initialContent: string;
  complexSample: string;
  proofSection: ProofSectionCopy;
  comparisonSection: ComparisonSectionCopy;
  faqSection: FaqSectionCopy;
}

export const CHROME_COPY = {
  brandName: 'chatgpttoword',
  brandDisclaimer: 'Unofficial · Not affiliated with OpenAI or Microsoft',
  privacyBadge: 'Runs locally in your browser',
  navigation: {
    home: { label: 'ChatGPT to Word', href: '/' },
    markdown: { label: 'Markdown to Word', href: '/markdown-to-word/' },
    latex: { label: 'LaTeX & Math to Word', href: '/latex-to-word/' },
  },
  statusBadges: {
    equations: '{eq} Editable Equations',
    equationSingular: '{eq} Editable Equation',
    tables: '{tbl} Bordered Tables',
    tableSingular: '{tbl} Bordered Table',
    cleanFormatting: 'Clean Formatting',
    noUpload: 'No Upload',
  },
  toolbar: {
    richText: 'Rich Text',
    markdown: 'Markdown',
    loadSample: 'Load Complex Sample',
    clear: 'Clear',
    uploadMd: 'Open .md File',
    modernStyle: 'Modern',
    academicStyle: 'Academic',
    copyForWord: 'Copy for Word',
    downloadDocx: 'Download .docx',
    undoNotice: 'Editor cleared. Undo to restore your previous text.',
    emptyNotice: 'Paste a ChatGPT reply, Markdown note, or LaTeX draft to begin.',
  },
} as const;

export const HOME_DEFAULT_SAMPLE = `## Quarterly Cloud Capacity & Unit Cost Note

Based on last month's traffic logs, moving regional read replicas from the **$15/month** starter nodes to dedicated instances keeps 95th-percentile response latency under $P_{95} < 120\\text{ ms}$ while holding team seat licensing at **$49/seat**.

At steady state, cluster utilization follows $\\rho = \\lambda / (c \\mu)$, and expected monthly cost per thousand active accounts is approximated by:

$$C_{\\text{unit}} = \\frac{F_0 + c \\cdot p_{\\text{node}}}{N_{\\text{active}}} + \\sigma_d \\sqrt{\\frac{\\ln(1/\\alpha)}{2 N_{\\text{active}}}}$$

### Regional Tier Forecast

| Tier | Plan Rate | vCPU | Memory | Peak RPS | P95 Latency | Monthly Total |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| Starter Replica | $15/month | 2 | 4 GB | 380 | 142 ms | $180 |
| Standard Prod | $60/month | 4 | 16 GB | 1,450 | 84 ms | $720 |
| High-Memory | $110/month | 8 | 32 GB | 3,100 | 51 ms | $1,320 |
| Dedicated Analytics | $49/seat | 16 | 64 GB | 5,400 | 38 ms | $1,960 |

### Headroom Sizing Helper

\`\`\`python
import math

def required_nodes(peak_rps: float, node_capacity: float = 1200.0, target_load: float = 0.72) -> int:
    effective_capacity = node_capacity * target_load
    return max(2, math.ceil(peak_rps / effective_capacity))
\`\`\``;

export const CHATGPT_COMPLEX_SAMPLE = `# Cold-Chain Replenishment & Regional Depot Policy

## 1. Cost Structure and Service Target

Each regional distribution hub maintains chilled inventory under weekly demand mean $\\mu_D = 140$ pallets and standard deviation $\\sigma_D = 22.5$ pallets. Cold-storage holding costs run **$18/pallet** per week, scheduled line-haul retainers cost **$1,250/route**, and emergency same-day refrigerated dispatch adds **$65/pallet** whenever stock falls below contracted hospital orders.

For a weekly order-up-to target $S$ and realized demand $D$, single-period operating cost is modeled piecewise as:

$$L(S, D) = \\begin{cases} F_r + h (S - D), & D \\le S \\\\ F_r + p (D - S), & D > S \\end{cases}$$

## 2. Optimal Reorder Threshold

Minimizing expected weekly cost $E[L(S, D)]$ under a continuous Gaussian demand approximation with density $\\phi(\\cdot)$ and cumulative distribution $\\Phi(\\cdot)$ yields:

$$\\begin{aligned}
\\frac{d}{dS} E[L(S, D)] &= h \\int_{0}^{S} f_D(x)\\,dx - p \\int_{S}^{\\infty} f_D(x)\\,dx \\\\
&= (h + p)\\,\\Phi\\!\\left(\\frac{S - \\mu_D}{\\sigma_D}\\right) - p = 0 \\\\
S^* &= \\mu_D + \\sigma_D \\, \\Phi^{-1}\\!\\left(\\frac{p}{h + p}\\right)
\\end{aligned}$$

With $h = 18$ and $p = 65$, the critical fractile is $65 / 83 \\approx 0.7831$, giving safety factor $z^* = 0.783$ and target stock level $S^* = 158$ pallets.

## 3. Buffer State Transition Matrix

Across consecutive review weeks, depot inventory occupancy transitions among three operating bands (Normal, Watch, Expedite) according to:

$$\\mathbf{P} = \\begin{bmatrix} 0.82 & 0.15 & 0.03 \\\\ 0.46 & 0.44 & 0.10 \\\\ 0.61 & 0.29 & 0.10 \\end{bmatrix}$$

## 4. Regional Hub Comparison

| Hub | Mean Demand | Std Dev | Reorder Target | Holding Rate | Expedite Fee | Expected Weekly Cost |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| North Harbor | 140 | 22.5 | 158 pallets | $18 | $65 | $1,942 |
| Midwest Rail | 215 | 31.0 | 239 pallets | $16 | $65 | $2,118 |
| Coastal South | 96 | 14.8 | 108 pallets | $19 | $72 | $1,714 |
| Mountain West | 128 | 26.4 | 149 pallets | $18 | $78 | $2,065 |

## 5. Policy Evaluation Script

\`\`\`python
import math

def normal_pdf(z: float) -> float:
    return math.exp(-0.5 * z * z) / math.sqrt(2.0 * math.pi)

def expected_weekly_cost(mean_d: float, std_d: float, z_star: float, fixed_cost: float = 1250.0) -> float:
    holding, penalty = 18.0, 65.0
    unit_loss = (holding + penalty) * std_d * normal_pdf(z_star)
    return round(fixed_cost + unit_loss, 2)
\`\`\``;

const MARKDOWN_DEFAULT_SAMPLE = `# Q3 Checkout Funnel & Pricing Experiment Memo

## Executive Summary

Simplifying the billing step lifted trial-to-paid conversion across both the **$12/month** Solo tier and the **$39/month** Team tier without increasing support refunds.

Conversion rate is tracked as $p = N_{\\text{paid}} / N_{\\text{trial}}$ with binomial standard error $SE = \\sqrt{p(1-p)/n}$. At power $1 - \\beta = 0.80$ and two-sided significance $\\alpha = 0.05$, minimum detectable lift per arm is:

$$\\Delta_{\\min} = (z_{1-\\alpha/2} + z_{1-\\beta}) \\sqrt{\\frac{2 \\bar{p}(1 - \\bar{p})}{n}}$$

## Cohort Results

| Cohort | Visitors | Paid Signups | Conversion | Avg Plan Value | Net MRR Added |
| :--- | :--- | :--- | :--- | :--- | :--- |
| Control Checkout | 14,200 | 682 | 4.80% | $24.50 | $16,709 |
| Streamlined Form | 14,180 | 794 | 5.60% | $25.10 | $19,929 |
| Annual Toggle First | 14,210 | 767 | 5.40% | $27.80 | $21,323 |

## Weekly Significance Check

\`\`\`python
import math

def two_proportion_z(c1: int, n1: int, c2: int, n2: int) -> float:
    p1, p2 = c1 / n1, c2 / n2
    pooled = (c1 + c2) / (n1 + n2)
    se = math.sqrt(pooled * (1.0 - pooled) * (1.0 / n1 + 1.0 / n2))
    return round((p2 - p1) / se, 3)
\`\`\``;

const MARKDOWN_COMPLEX_SAMPLE = `# Session Cache Migration & Failover Architecture Review

> **Reviewer note:** Please add inline Word comments before Friday's budget sign-off. All cost figures reflect Q4 reserved regional pricing.

## 1. Background and Budget Impact

Replacing single-zone session storage with a two-zone replicated cluster reduces cross-zone database reads billed at **$0.08/GB**. Adding a hot standby replica costs **$320/month** per region while cutting projected annual database overage by **$4,800**.

## 2. Retry Backoff and Effective Latency

Client retry delay $d_k$ after attempt $k$ follows a bounded schedule:

$$d_k = \\begin{cases} d_0 \\cdot 2^{k-1}, & 1 \\le k \\le 4 \\\\ d_{\\max}, & k > 4 \\end{cases}$$

Given cache hit ratio $h \\in (0, 1)$, cache read time $t_c$, and backing-store read time $t_{db}$, effective mean read latency and variance satisfy:

$$\\begin{aligned}
E[T] &= h\\,t_c + (1 - h)\\,t_{db} \\\\
\\text{Var}(T) &= h\\,\\sigma_c^2 + (1 - h)\\,\\sigma_{db}^2 + h(1 - h)(t_{db} - t_c)^2
\\end{aligned}$$

## 3. Regional Traffic Failover Weights

During degraded primary-zone health, edge routers redistribute read traffic across zones $(Z_1, Z_2, Z_3)$ using weight matrix $\\mathbf{W}$:

$$\\mathbf{W} = \\begin{pmatrix} 0.70 & 0.25 & 0.05 \\\\ 0.20 & 0.75 & 0.05 \\\\ 0.15 & 0.15 & 0.70 \\end{pmatrix}$$

## 4. Topology Benchmark Summary

| Topology | Nodes | RAM Total | Hit Ratio | Median Read | P99 Read | Monthly Cost |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| Single Primary | 2 | 16 GB | 91.2% | 1.8 ms | 19.4 ms | $210 |
| Multi-Zone Pair | 4 | 32 GB | 96.8% | 1.4 ms | 7.2 ms | $530 |
| Read-Replica Ring | 6 | 48 GB | 98.4% | 1.1 ms | 4.6 ms | $790 |

## 5. Rollout Checklist

1. Enable dual-write shadow traffic in staging for 48 hours.
2. Verify P99 read latency stays below $8.0\\text{ ms}$ during primary node drain.
3. Shift production reads in 25% increments.

\`\`\`python
def backoff_ms(attempt: int, base_ms: int = 25, cap_ms: int = 400) -> int:
    if attempt <= 0:
        return 0
    raw = base_ms * (2 ** (attempt - 1))
    return raw if raw < cap_ms else cap_ms
\`\`\``;

const LATEX_DEFAULT_SAMPLE = `## Ridge Regression & Regularization Study Note

Given design matrix $\\mathbf{X} \\in \\mathbb{R}^{n \\times p}$ and response vector $\\mathbf{y} \\in \\mathbb{R}^n$, adding an $\\ell_2$ penalty $\\lambda > 0$ stabilizes parameter estimates when predictors are collinear. Training the full hyperparameter sweep on a rented cloud workstation costs **$8/hour** on a single GPU node or **$24/hour** on a four-GPU instance.

Minimizing penalized residual sum of squares $\\|\\mathbf{y} - \\mathbf{X}\\boldsymbol{\\beta}\\|_2^2 + \\lambda \\|\\boldsymbol{\\beta}\\|_2^2$ yields the closed-form estimator:

$$\\hat{\\boldsymbol{\\beta}}_{\\text{ridge}} = (\\mathbf{X}^\\top \\mathbf{X} + \\lambda \\mathbf{I}_p)^{-1} \\mathbf{X}^\\top \\mathbf{y}$$

### Cross-Validation Sweep

| Penalty λ | Effective Params | Train RMSE | Validation RMSE | Test MAE | Compute Cost |
| :--- | :--- | :--- | :--- | :--- | :--- |
| 0.00 | 42.0 | 0.312 | 0.498 | 0.389 | $8 |
| 0.10 | 35.4 | 0.329 | 0.421 | 0.334 | $8 |
| 1.00 | 24.8 | 0.358 | 0.379 | 0.298 | $8 |
| 10.0 | 11.2 | 0.441 | 0.452 | 0.361 | $24 |

### Cholesky Ridge Solver

\`\`\`python
import numpy as np

def fit_ridge(X: np.ndarray, y: np.ndarray, lam: float = 1.0) -> np.ndarray:
    p = X.shape[1]
    gram = X.T @ X + lam * np.eye(p)
    return np.linalg.solve(gram, X.T @ y)
\`\`\``;

const LATEX_COMPLEX_SAMPLE = `# Damped Harmonic Oscillator & Discrete State Estimation

## 1. Governing Equation and Damping Regimes

Consider a spring-mass-damper bench assembly built with a **$45** MEMS accelerometer and a **$190** data-acquisition board. Displacement $x(t)$ with natural frequency $\\omega_n > 0$ and damping ratio $\\zeta \\ge 0$ satisfies $\\ddot{x} + 2\\zeta\\omega_n\\dot{x} + \\omega_n^2 x = 0$.

Characteristic roots $r_{1,2} = -\\zeta\\omega_n \\pm \\omega_n\\sqrt{\\zeta^2 - 1}$ partition free response into three physical regimes:

$$x(t) = \\begin{cases} e^{-\\zeta\\omega_n t}\\left(A\\cos\\omega_d t + B\\sin\\omega_d t\\right), & 0 \\le \\zeta < 1 \\\\ (A + Bt)\\,e^{-\\omega_n t}, & \\zeta = 1 \\\\ A e^{r_1 t} + B e^{r_2 t}, & \\zeta > 1 \\end{cases}$$

where damped natural frequency is $\\omega_d = \\omega_n\\sqrt{1 - \\zeta^2}$.

## 2. Mechanical Energy Decay Derivation

Total instantaneous mechanical energy $E(t) = \\frac{1}{2}m\\dot{x}^2 + \\frac{1}{2}kx^2$ decreases monotonically whenever $\\zeta > 0$:

$$\\begin{aligned}
\\frac{dE}{dt} &= m\\dot{x}\\ddot{x} + kx\\dot{x} \\\\
&= \\dot{x}\\left(m\\ddot{x} + kx\\right) \\\\
&= \\dot{x}\\left(-2m\\zeta\\omega_n\\dot{x}\\right) = -c\\,\\dot{x}^2 \\le 0
\\end{aligned}$$

## 3. Linearized State-Space Matrix

For state vector $\\mathbf{z} = [x,\\; \\dot{x}]^\\top$, continuous-time dynamics $\\dot{\\mathbf{z}} = \\mathbf{A}\\mathbf{z}$ and discrete measurement noise covariance $\\mathbf{R}$ take the form:

$$\\mathbf{A} = \\begin{bmatrix} 0 & 1 \\\\ -\\omega_n^2 & -2\\zeta\\omega_n \\end{bmatrix}, \\qquad \\mathbf{R} = \\begin{bmatrix} \\sigma_x^2 & 0 \\\\ 0 & \\sigma_v^2 \\end{bmatrix}$$

## 4. Bench Calibration Summary

| Trial | Damping ζ | Natural Freq | Damped Freq | Peak Overshoot | 2% Settling Time | Sensor Kit Cost |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| Run A | 0.15 | 12.0 Hz | 11.86 Hz | 62.1% | 0.44 s | $235 |
| Run B | 0.35 | 12.0 Hz | 11.24 Hz | 30.9% | 0.19 s | $235 |
| Run C | 0.70 | 12.0 Hz | 8.57 Hz | 4.6% | 0.10 s | $235 |
| Run D | 1.00 | 12.0 Hz | 0.00 Hz | 0.0% | 0.08 s | $280 |

## 5. Euler-Heun Trajectory Step

\`\`\`python
import numpy as np

def step_oscillator(z: np.ndarray, wn: float, zeta: float, dt: float = 0.002) -> np.ndarray:
    A = np.array([[0.0, 1.0], [-(wn ** 2), -2.0 * zeta * wn]])
    k1 = A @ z
    k2 = A @ (z + dt * k1)
    return z + 0.5 * dt * (k1 + k2)
\`\`\``;

const PROOF_IMG_1 = {
  imageSrc: '/images/proof-equations-table.webp',
  imageAlt:
    'Exported .docx document opened in desktop office software showing Cold-Chain Replenishment piecewise cost function, aligned integral derivation, transition matrix, and bordered Regional Hub Comparison table',
  imageWidth: 1095,
  imageHeight: 1228,
};

const PROOF_IMG_2 = {
  imageSrc: '/images/proof-html-paste-clean.webp',
  imageAlt:
    'Exported .docx document opened in desktop office software showing Quarterly Cloud Capacity & Unit Cost Note with intact $15/month and $49/seat figures, clean equation, bordered forecast table, and Python sizing script',
  imageWidth: 1095,
  imageHeight: 858,
};

export const SCENARIOS: Record<RouteKey, RouteScenario> = {
  chatgpt: {
    key: 'chatgpt',
    path: '/',
    navLabel: 'ChatGPT to Word',
    title: 'ChatGPT to Word Converter — Clean .docx with Editable Equations | chatgpttoword',
    description:
      'Convert ChatGPT replies into clean Microsoft Word (.docx) files locally in your browser. Strip gray backgrounds, keep table borders, and edit math equations directly in Word.',
    defaultInputMode: 'rich',
    defaultPreset: 'clean-modern',
    paperEyebrow: 'DOCUMENT / 01',
    sourcePlaceholder: 'Paste a ChatGPT response here, or drop a .md / .txt file...',
    uploadHighlight: false,
    sampleLabel: 'Load Complex Sample',
    initialContent: HOME_DEFAULT_SAMPLE,
    complexSample: CHATGPT_COMPLEX_SAMPLE,
    proofSection: {
      eyebrow: 'EXPORTED WORD EXAMPLES',
      heading: 'How your ChatGPT reply looks once opened in desktop office software',
      intro:
        'Both pages below were exported directly from chatgpttoword and opened in desktop office software without manual cleanup.',
      cards: [
        {
          title: 'Native equations and full-border tables',
          tag: 'Editable Math · Bordered Table',
          body: "Double-click any fraction, integral, or matrix inside Word to edit it with Word's built-in equation editor. Wide multi-column tables keep crisp borders and stay inside page margins.",
          caption: 'Exported .docx preview — editable math and bordered data table',
          ...PROOF_IMG_1,
        },
        {
          title: 'No gray chat shading, no duplicated formulas',
          tag: 'Clean Pages · Intact Code',
          body: 'Pasting straight from a chat tab clears out dark or gray paragraph backgrounds, removes repeated raw formula strings, keeps $15 and $49 prices untouched, and preserves clean monospace code blocks.',
          caption: 'Clean typography, intact dollar figures, and readable code blocks ready for review',
          ...PROOF_IMG_2,
        },
      ],
      privacyBand: {
        heading: 'Private by design because nothing leaves your device',
        body: 'chatgpttoword builds your .docx file directly inside your browser tab. There is no server queue, no login wall, and no remote storage—making it fast on unstable Wi-Fi and safe for thesis drafts, internal memos, and client reports.',
        highlights: [
          'No account required',
          'Instant .docx download',
          'Editable Word equations',
          'Your text stays on your device',
        ],
      },
    },
    comparisonSection: {
      eyebrow: 'WORKFLOW COMPARISON',
      heading: 'Four ways people move ChatGPT drafts into Word',
      intro: 'Why plain copy-paste and server-side converters create extra cleanup before you can send a file.',
      columns: ['Method', 'Math Equations', 'Tables & Layout', 'Privacy', 'Cleanup Needed'],
      rows: [
        {
          method: 'chatgpttoword',
          mathEquations: 'Native Word equations you can click and edit',
          tablesAndLayout: 'Full cell borders, clean headings, and intact $ prices',
          privacy: '100% local in your browser; zero file uploads',
          cleanupNeeded: 'Ready to send or annotate right away',
          highlight: true,
        },
        {
          method: 'Direct Copy & Paste',
          mathEquations: 'Often pastes raw backslashes or duplicates each formula twice',
          tablesAndLayout: 'Carries gray chat shading and drops table borders',
          privacy: 'Stays on your clipboard',
          cleanupNeeded: '10–20 minutes clearing styles and retyping math',
        },
        {
          method: 'Image-Based Converters',
          mathEquations: 'Flattens formulas into static, blurry pictures',
          tablesAndLayout: 'Mismatched font sizes when line spacing changes',
          privacy: 'Varies by site; often fetches remote image assets',
          cleanupNeeded: 'Must retype any equation a reviewer asks to change',
        },
        {
          method: 'Cloud Upload Tools',
          mathEquations: 'Frequently confuses $5 or $25 prices with inline math',
          tablesAndLayout: 'Acceptable layout, sometimes adds watermarks on free tiers',
          privacy: 'Uploads your full prompt and draft to third-party servers',
          cleanupNeeded: 'Account sign-up, upload waits, and price-text fixes',
        },
      ],
    },
    faqSection: {
      eyebrow: 'FREQUENTLY ASKED QUESTIONS',
      heading: 'Common questions before you hand in a .docx',
      items: [
        {
          question: 'How do I remove the gray background when copying from ChatGPT to Word?',
          answer:
            'Copy your reply from ChatGPT, paste it into chatgpttoword, and click Download .docx (or Copy for Word). chatgpttoword strips web container shading and outputs standard Word paragraph styles on a clean white page.',
        },
        {
          question: 'Can I actually double-click and edit the math formulas in Microsoft Word?',
          answer:
            'Yes. Equations are saved as native Microsoft Word equation objects rather than pasted images. Anyone reviewing your file can click inside a fraction, subscript, matrix, or summation and edit symbols directly.',
        },
        {
          question: 'Are my ChatGPT conversations uploaded to a server?',
          answer:
            'No. Conversion runs entirely inside your own browser. Your text, tables, and local files are never sent to our servers or stored in any cloud database.',
        },
        {
          question: "Why don't prices like $5 or $25 and code blocks get scrambled?",
          answer:
            'Many converters treat every pair of dollar signs as a math formula, turning normal sentences with $5 and $25 into italicized gibberish. chatgpttoword distinguishes everyday currency amounts and fenced code blocks from real mathematical expressions.',
        },
        {
          question: 'What is the difference between Modern and Academic style?',
          answer:
            'Modern uses a crisp sans-serif typeface with balanced spacing suited for business memos, product specs, and client reports. Academic uses classic serif typography and traditional heading hierarchy expected for university coursework, lab reports, and journal drafts.',
        },
      ],
    },
  },
  markdown: {
    key: 'markdown',
    path: '/markdown-to-word/',
    navLabel: 'Markdown to Word',
    title: 'Markdown to Word Converter — Clean .docx from .md Locally | chatgpttoword',
    description:
      'Turn Markdown (.md) notes and technical memos into formatted Microsoft Word (.docx) documents in your browser. Keeps bordered tables, code blocks, and editable equations.',
    defaultInputMode: 'markdown',
    defaultPreset: 'clean-modern',
    paperEyebrow: 'MARKDOWN / 02',
    sourcePlaceholder: 'Paste Markdown text here, or open a local .md file...',
    uploadHighlight: true,
    sampleLabel: 'Load Complex Sample',
    initialContent: MARKDOWN_DEFAULT_SAMPLE,
    complexSample: MARKDOWN_COMPLEX_SAMPLE,
    proofSection: {
      eyebrow: 'EXPORTED WORD EXAMPLES',
      heading: 'Markdown notes formatted as proper Word documents',
      intro:
        'Below is how exported .docx files from chatgpttoword open directly in desktop office suites—ready for comments and Track Changes.',
      cards: [
        {
          title: 'Structured headings, tables, and editable math',
          tag: 'Heading Styles · Pipe Tables',
          body: 'Markdown headings map to real Word heading styles for navigation panes, wide pipe tables gain clean cell borders within page margins, and embedded math formulas stay double-click editable.',
          caption: 'Real Word heading hierarchy, bordered pipe tables, and native equations',
          ...PROOF_IMG_1,
        },
        {
          title: 'Clean code blocks, blockquotes, and currency text',
          tag: 'Monospace Code · Intact Prices',
          body: 'Fenced code snippets keep monospace alignment without weird line wraps, callout quotes retain clean left indents, and dollar figures like $12/month or $4,800 never trigger false math italics.',
          caption: 'Technical memos stay readable for non-technical stakeholders',
          ...PROOF_IMG_2,
        },
      ],
      privacyBand: {
        heading: 'Convert internal specs and memos without uploading files',
        body: 'Opening a .md file in chatgpttoword reads it straight from disk inside your browser memory. Nothing is sent over the network, so internal architecture reviews, financial notes, and unpublished drafts stay strictly on your machine.',
        highlights: [
          'No account required',
          'Instant .docx download',
          'Editable Word equations',
          'Your text stays on your device',
        ],
      },
    },
    comparisonSection: {
      eyebrow: 'WORKFLOW COMPARISON',
      heading: 'Comparing ways to turn Markdown into .docx',
      intro:
        'Most teams write in Markdown, while legal, finance, and academic reviewers still expect a clean Word attachment.',
      columns: ['Method', 'Math Equations', 'Tables & Layout', 'Privacy', 'Cleanup Needed'],
      rows: [
        {
          method: 'chatgpttoword',
          mathEquations: 'Converts inline and block math into editable Word equations',
          tablesAndLayout: 'Real Word headings, bordered pipe tables, and clean code blocks',
          privacy: '100% local in your browser; files never leave your computer',
          cleanupNeeded: 'None—ready for Word comments and Track Changes',
          highlight: true,
        },
        {
          method: 'Direct Copy & Paste',
          mathEquations: 'Leaves raw dollar signs and LaTeX commands as plain text',
          tablesAndLayout: 'Pipe tables paste as unaligned text characters or borderless cells',
          privacy: 'Local clipboard only',
          cleanupNeeded: 'Rebuilding every table, heading level, and formula manually',
        },
        {
          method: 'Image-Based Converters',
          mathEquations: 'Embeds static equation pictures that reviewers cannot edit',
          tablesAndLayout: 'Baseline alignment shifts whenever reviewers change body fonts',
          privacy: 'Often calls external formula-image servers',
          cleanupNeeded: 'Replacing blurred equation images by hand',
        },
        {
          method: 'Cloud Upload Tools',
          mathEquations: 'Basic formula support; often mangles $12 and $39 price ranges',
          tablesAndLayout: 'Decent formatting, often gated behind daily file caps',
          privacy: 'Uploads your internal .md document to remote servers',
          cleanupNeeded: 'Stripping watermarks and fixing corrupted currency numbers',
        },
      ],
    },
    faqSection: {
      eyebrow: 'FREQUENTLY ASKED QUESTIONS',
      heading: 'Questions about converting Markdown to Word',
      items: [
        {
          question: 'How do I convert a .md file to Word without installing command-line software?',
          answer:
            'Click Open .md File (or drag your Markdown file into the editor), choose Modern or Academic typography, and click Download .docx. Everything runs in your browser tab with nothing to install.',
        },
        {
          question: 'Do Markdown pipe tables keep their borders in Microsoft Word?',
          answer:
            'Yes. Pipe tables export as native Word tables with crisp cell borders, header emphasis, and balanced column widths so wide tables stay readable inside standard page margins.',
        },
        {
          question: 'Will math expressions inside my Markdown notes remain editable in Word?',
          answer:
            'Yes. Both inline math and display math blocks turn into native Word equations that you or your co-authors can click and modify directly inside Microsoft Word.',
        },
        {
          question: 'Does opening a local .md file upload my document anywhere?',
          answer:
            'Never. The file picker reads your .md or .txt file locally inside your browser tab, and the .docx file is assembled on your own computer.',
        },
        {
          question: 'Which style works better for team memos versus formal papers?',
          answer:
            'Choose Modern for product specs, engineering postmortems, and client deliverables where clean sans-serif type reads best. Switch to Academic when preparing university assignments, thesis chapters, or formal research submissions.',
        },
      ],
    },
  },
  latex: {
    key: 'latex',
    path: '/latex-to-word/',
    navLabel: 'LaTeX & Math to Word',
    title: 'LaTeX & Math to Word Converter — Editable Word Equations | chatgpttoword',
    description:
      'Convert LaTeX math notes, matrices, piecewise functions, and derivations into Microsoft Word (.docx) with genuinely editable native equations. 100% local in your browser.',
    defaultInputMode: 'markdown',
    defaultPreset: 'academic',
    paperEyebrow: 'MANUSCRIPT / 03',
    sourcePlaceholder: 'Paste notes containing LaTeX math ($...$, $$...$$, \\[...\\]) here...',
    uploadHighlight: false,
    sampleLabel: 'Load Complex Sample',
    initialContent: LATEX_DEFAULT_SAMPLE,
    complexSample: LATEX_COMPLEX_SAMPLE,
    proofSection: {
      eyebrow: 'EXPORTED WORD EXAMPLES',
      heading: 'LaTeX formulas you can actually click and edit inside Word',
      intro:
        'Every equation and data table below was exported directly from chatgpttoword and opened in desktop office software without plugins.',
      cards: [
        {
          title: 'Editable matrices, cases, and multi-line derivations',
          tag: 'Live Equations · Bordered Tables',
          body: 'Piecewise brackets, aligned step-by-step proofs, integrals, vectors, and matrices convert into live Word equation structures—so advisors and co-authors can edit any term with two clicks.',
          caption: 'Native Word math objects alongside full-border experimental tables',
          ...PROOF_IMG_1,
        },
        {
          title: 'Built for lab reports, problem sets, and journal drafts',
          tag: 'Academic & Modern Styles',
          body: 'Paste mixed prose, LaTeX math, hardware budgets like $45 or $190, and Python or MATLAB snippets in one pass. Everything lands on clean white pages with zero duplicated formula text.',
          caption: 'Academic serif or modern sans-serif formatting ready for submission',
          ...PROOF_IMG_2,
        },
      ],
      privacyBand: {
        heading: 'Safe for unpublished manuscripts and thesis chapters',
        body: 'Pre-publication proofs, grant drafts, and graded problem sets do not belong on an external server. chatgpttoword converts every equation locally inside your browser tab, with zero uploads and zero retention.',
        highlights: [
          'No account required',
          'Instant .docx download',
          'Editable Word equations',
          'Your text stays on your device',
        ],
      },
    },
    comparisonSection: {
      eyebrow: 'WORKFLOW COMPARISON',
      heading: 'How researchers move LaTeX math into Microsoft Word',
      intro:
        'When a co-author, advisor, or journal desk insists on an editable .docx manuscript, here is how common options compare.',
      columns: ['Method', 'Math Equations', 'Tables & Layout', 'Privacy', 'Cleanup Needed'],
      rows: [
        {
          method: 'chatgpttoword',
          mathEquations: 'Editable native Word equations for inline math, matrices, and cases',
          tablesAndLayout: 'Clean Academic or Modern styles with bordered multi-column tables',
          privacy: 'Runs 100% locally in your browser; manuscript never uploaded',
          cleanupNeeded: 'Ready for advisor markup and journal desk review',
          highlight: true,
        },
        {
          method: 'Direct Copy & Paste',
          mathEquations: 'Pastes raw LaTeX backslashes or duplicates plain-text symbols',
          tablesAndLayout: 'Loses table gridlines and carries over gray web shading',
          privacy: 'Stays on your local clipboard',
          cleanupNeeded: "Rebuilding every multi-line derivation in Word's equation bar",
        },
        {
          method: 'Image-Based Converters',
          mathEquations: 'Turns formulas into dead raster pictures that pixelate in print',
          tablesAndLayout: 'Images sit awkwardly above or below surrounding text lines',
          privacy: 'Often sends each formula string to an external image endpoint',
          cleanupNeeded: 'Cannot edit a single subscript without regenerating the image',
        },
        {
          method: 'Cloud Upload Tools',
          mathEquations: 'Partial support; often breaks when prose contains $8 or $45 costs',
          tablesAndLayout: 'Varies widely; free tiers often cap page count or add watermarks',
          privacy: 'Uploads unpublished research drafts to remote servers',
          cleanupNeeded: 'Fixing broken inline currency text and layout shifts',
        },
      ],
    },
    faqSection: {
      eyebrow: 'FREQUENTLY ASKED QUESTIONS',
      heading: 'Questions about LaTeX equations in Microsoft Word',
      items: [
        {
          question: 'Do exported formulas become editable Word equations or static images?',
          answer:
            "They become genuine, editable Microsoft Word equations. You can click into any numerator, subscript, integral bound, or matrix entry in Word and edit it just as if you had typed it using Word's equation editor.",
        },
        {
          question: 'Which LaTeX math structures are supported?',
          answer:
            'Standard inline math ($...$ and \\(...\\)) and display math ($$...$$ and \\[...\\]) work out of the box, including fractions, roots, Greek letters, bold vectors, summations, integrals, matrices, piecewise cases, and multi-line aligned derivations.',
        },
        {
          question: "Why don't dollar amounts like $45 or $190 break my equations?",
          answer:
            'Naive parsers treat every two dollar signs on a paragraph as start and end math markers. chatgpttoword recognizes normal currency amounts and code snippets so your prose stays intact alongside real inline equations.',
        },
        {
          question: 'Can my advisor or co-author use Word Track Changes on the exported file?',
          answer:
            'Yes. Because chatgpttoword outputs standard Word paragraphs, headings, bordered tables, and native equation objects, reviewers can highlight text, leave margin comments, and track edits normally.',
        },
        {
          question: 'Is my unpublished paper sent to any server during conversion?',
          answer:
            'No. All math parsing and .docx generation happen locally inside your web browser. Your draft never leaves your computer.',
        },
      ],
    },
  },
};
