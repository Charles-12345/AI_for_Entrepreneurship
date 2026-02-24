# ✦ Entrepreneur Intelligence
> AI-powered platform for business idea generation, market research & digital services.

Built with **Streamlit** · **Hugging Face** free models · deployable anywhere.

---

## 🚀 Quick Start

### 1. Clone the repo
```bash
git clone https://github.com/YOUR_USERNAME/entrepreneur-intelligence.git
cd entrepreneur-intelligence
```

### 2. Create virtual environment (in PyCharm or terminal)
```bash
python -m venv venv
source venv/bin/activate        # Mac/Linux
venv\Scripts\activate           # Windows
```

### 3. Install dependencies
```bash
pip install -r requirements.txt
```

### 4. Set up your HuggingFace token (optional but recommended)
```bash
cp .env.example .env
# Edit .env and paste your token from: huggingface.co/settings/tokens
```

### 5. Run the app
```bash
streamlit run app.py
```

App opens at: **http://localhost:8501**

---

## 🤖 Free Models Used

| Module | Model | Why |
|---|---|---|
| Idea Generator | `mistralai/Mixtral-8x7B-Instruct-v0.1` | Creative, diverse outputs |
| Market Research | `Qwen/Qwen2.5-72B-Instruct` | Strong analytical reasoning |
| Digital Services | `mistralai/Mistral-7B-Instruct-v0.3` | Fast, precise tech advice |

All models run on **HuggingFace Inference API** — free tier, no GPU needed.

---

## 🌐 Deploy to Streamlit Cloud (Free)

1. Push code to GitHub
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Connect your GitHub repo
4. Add `HF_TOKEN` in **Secrets** settings
5. Deploy ✓

---

## 📁 Project Structure
```
entrepreneur-intelligence/
├── app.py              # Main Streamlit application
├── requirements.txt    # Python dependencies
├── .env.example        # Environment variable template
├── .gitignore
└── README.md
```

---

## 🔑 HuggingFace Token

- Free account at [huggingface.co](https://huggingface.co)
- Go to Settings → Access Tokens → New Token (Read role)
- Paste in the app sidebar OR in `.env` file

Without a token, the free tier still works but has lower rate limits.

---

© 2025 · Your Brand · All rights reserved
