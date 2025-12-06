from tkinter.font import Font
import pdfplumber
import openpyxl
import requests
import json
import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from openpyxl.styles import Font

# --- 配置 ---
DEESEE_API_URL = ""
DEESEE_API_KEY = ""  # Replace to your API Key

mapping = {
    "候補者名": "C6",
    "性別": "C7",
    "年齢": "C8",
    "就業状況": "C9",
    "在留資格": "C10",
    "入社可能時期": "C11",
    "希望年収": "C12",
    "推薦理由": "C13",
    "転職理由": "C14",
    "資格など": "C15"
}

# --- 提取PDF文本 ---
def extract_text_from_pdf(pdf_path):
    if not os.path.exists(pdf_path):
        raise FileNotFoundError(f"找不到文件: {pdf_path}")
    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text.strip()

# --- 调用DeepSeek接口 ---
def call_deepseek_api(prompt, temperature=0.7, max_tokens=500):
    headers = {
        "Authorization": f"Bearer {DEESEE_API_KEY}",
        "Content-Type": "application/json"
    }
    data = {
        "model": "deepseek-chat",
        "messages": [{"role": "user", "content": prompt}],
        "temperature": temperature,
        "max_tokens": max_tokens
    }
    response = requests.post(DEESEE_API_URL, headers=headers, json=data)
    if response.status_code != 200:
        raise Exception(f"DeepSeek API请求失败，状态码：{response.status_code}，内容：{response.text}")
    result = response.json()
    return result["choices"][0]["message"]["content"].strip()

# --- 用AI清洗JSON格式 ---
def fix_ai_json_with_prompt(raw_text):
    fix_prompt = f"""
以下の文字列は、JSON形式であるべきAIの出力ですが、形式の誤りや文字化けがあります。
この文字列を正しいJSON形式に修正してください。出力はJSONオブジェクトのみとし、説明やコメントは不要です。

元の文字列：
{raw_text}
"""
    fixed_text = call_deepseek_api(fix_prompt, temperature=0.2, max_tokens=800)
    if fixed_text.strip().lower().startswith("json"):
        fixed_text = fixed_text.strip()[4:].strip()
    try:
        return json.loads(fixed_text)
    except json.JSONDecodeError as e:
        messagebox.showerror("AI清洗后的JSON解析失败", f"解析失败：{e}\nAI返回内容：\n{fixed_text[:500]}")
        raise

# --- 用AI解析自由输入的补充说明，提取所有字段 ---
def extract_info_from_freetext(freetext):
    prompt = f"""
以下は、候補者に関する詳細なコンサルティングメモです。
特に「就業状況」「在留資格」「入社可能時期」の情報を正確に抽出してください。
この文字列はJSON形式のデータですが、全角の引用符（“”）や不適切な記号が混入しています。  
JSONとして正しい形式に修正してください。  
すべての文字列の引用符は半角のダブルクォーテーション（"）に統一してください。  
他の記号も半角の標準的なものを使ってください。  
修正後のJSONのみを出力し、説明は不要です。

【候補者情報】
{freetext}

【出力フォーマット（JSON形式）】：
{{
  "候補者名": ""+" 様",
  "性別":"",
  "年齢": "",
  "就業状況":"",
  "在留資格": "",
  "入社可能時期": "",
  "希望年収": "",
  "推薦理由": "",
  "転職理由": "",
  "資格など": ""
}}

不足している項目は空欄（""）でよいです。
推薦理由と転職理由は簡潔かつ丁寧にお願いします。転職理由は日本語のビジネス表現で自然な一言にしてください。
"""
    raw_response = call_deepseek_api(prompt, temperature=0.4, max_tokens=800)
    return fix_ai_json_with_prompt(raw_response)

# --- 生成推荐理由 ---
def generate_recommendation_reason(job_desc, resume_text, experience_text):
    prompt = f"""
以下の求人票情報および候補者の履歴書と職務経歴書の内容を基に、3〜5文程度で専門的かつ簡潔な「推薦理由」を日本語で作成してください。
【出力形式の条件】
・タイトルや見出し（例：「推薦理由」など）は絶対に入れないでください。
・箇条書き記号や装飾文字も使わず、読みやすい純粋な文章でお願いします。
・ビジネス日本語で自然な表現にしてください。

【求人票情報】：
{job_desc}

【履歴書】：
{resume_text}

【職務経歴】：
{experience_text}
"""
    return call_deepseek_api(prompt, temperature=0.5, max_tokens=400)

# --- 主操作函数 ---
# --- 判断字符串是否含中文 ---
def contains_chinese(text):
    return any('\u4e00' <= char <= '\u9fff' for char in text)

# --- 中文转日语转职理由 ---
def convert_chinese_reason_to_japanese(chinese_reason):
    prompt = f"""
以下の中国語の「転職理由」を自然で丁寧な日本語の文章に翻訳してください。

【中国語の転職理由】
{chinese_reason}

【日本語訳】
"""
    return call_deepseek_api(prompt, temperature=0.4, max_tokens=400).strip()

# --- 主操作函数 --- 修改部分 ---
def process_files(job_pdf, resume_pdf, experience_pdf, template_xlsx, freetext, output_path):
    job_desc = extract_text_from_pdf(job_pdf)
    resume_text = extract_text_from_pdf(resume_pdf)
    experience_text = extract_text_from_pdf(experience_pdf)
    structured_data = extract_info_from_freetext(freetext)

    if not structured_data.get("推薦理由"):
        structured_data["推薦理由"] = generate_recommendation_reason(job_desc, resume_text, experience_text)

    # 中文转职理由转日语
    reason = structured_data.get("転職理由", "")
    if reason and contains_chinese(reason):
        structured_data["転職理由"] = convert_chinese_reason_to_japanese(reason)

    # 从补充说明文本中提取在留期限（例：2029-9まで）
    match = re.search(r"[（(]\d{4}-\d{1,2}まで[）)]", freetext)
    zairyuu = structured_data.get("在留資格", "")
    if match:
        date_str = match.group()
        if date_str not in zairyuu:
            zairyuu += date_str
            structured_data["在留資格"] = zairyuu

    # 从履历书中提取資格・免許信息（强化提取）
    cert_prompt = f"""
以下は、候補者の履歴書の全文です。
この中から「資格」または「免許」に関する情報を抽出してください。
出力は以下の条件を厳守してください：

・資格・免許のみを箇条書きで１行ずつ列挙してください。
・前置きの説明文や余計な装飾（例：「以下は～です」、「-」「**」「（）」などの記号）は一切不要です。
・資格名と取得年月があれば年月も記載してください。
・例：
TOEIC 855点（2023年1月）
普通AT免許（2023年4月）
日本語能力試験N2合格（2023年6月）。

【履歴書全文】
{resume_text}
"""
    try:
        certs = call_deepseek_api(cert_prompt, temperature=0.3, max_tokens=400)
        structured_data["資格など"] = certs.strip()
    except Exception as e:
        print(f"資格提取失败：{e}")

    # 写入 Excel 文件
    
    wb = openpyxl.load_workbook(template_xlsx)
    ws = wb.active
    
    font_ms_mincho_10 = Font(name="MS Mincho", size=10)

    for field, cell in mapping.items():
        value = structured_data.get(field, "")
        ws[cell].value = value
        ws[cell].font = font_ms_mincho_10

    wb.save(output_path)
    
# --- GUI界面 ---
class App:
    def __init__(self, root):
        self.root = root
        root.title("求人票推荐信生成器")

        self.job_pdf_path = tk.StringVar()
        self.resume_pdf_path = tk.StringVar()
        self.experience_pdf_path = tk.StringVar()
        self.template_xlsx_path = tk.StringVar()
        self.output_path = tk.StringVar(value="output_recommendation.xlsx")

        tk.Label(root, text="求人票PDF:").grid(row=0, column=0, sticky="e")
        tk.Entry(root, textvariable=self.job_pdf_path, width=50).grid(row=0, column=1)
        tk.Button(root, text="选择", command=self.select_job_pdf).grid(row=0, column=2)

        tk.Label(root, text="履历书PDF:").grid(row=1, column=0, sticky="e")
        tk.Entry(root, textvariable=self.resume_pdf_path, width=50).grid(row=1, column=1)
        tk.Button(root, text="选择", command=self.select_resume_pdf).grid(row=1, column=2)

        tk.Label(root, text="职务经验书PDF:").grid(row=2, column=0, sticky="e")
        tk.Entry(root, textvariable=self.experience_pdf_path, width=50).grid(row=2, column=1)
        tk.Button(root, text="选择", command=self.select_experience_pdf).grid(row=2, column=2)

        tk.Label(root, text="推荐信Excel模板:").grid(row=3, column=0, sticky="e")
        tk.Entry(root, textvariable=self.template_xlsx_path, width=50).grid(row=3, column=1)
        tk.Button(root, text="选择", command=self.select_template_xlsx).grid(row=3, column=2)

        tk.Label(root, text="输出文件路径:").grid(row=4, column=0, sticky="e")
        tk.Entry(root, textvariable=self.output_path, width=50).grid(row=4, column=1)
        tk.Button(root, text="保存为...", command=self.select_output_file).grid(row=4, column=2)

        tk.Label(root, text="补充说明（自由输入候选人详细信息）:").grid(row=5, column=0, sticky="ne")
        self.text_freetext = scrolledtext.ScrolledText(root, width=60, height=10)
        self.text_freetext.grid(row=5, column=1, columnspan=2, pady=5)

        self.btn_generate = tk.Button(root, text="生成推荐信", command=self.generate)
        self.btn_generate.grid(row=6, column=1, pady=10)

    def select_job_pdf(self):
        path = filedialog.askopenfilename(filetypes=[("PDF 文件", "*.pdf")])
        if path:
            self.job_pdf_path.set(path)

    def select_resume_pdf(self):
        path = filedialog.askopenfilename(filetypes=[("PDF 文件", "*.pdf")])
        if path:
            self.resume_pdf_path.set(path)

    def select_experience_pdf(self):
        path = filedialog.askopenfilename(filetypes=[("PDF 文件", "*.pdf")])
        if path:
            self.experience_pdf_path.set(path)

    def select_template_xlsx(self):
        path = filedialog.askopenfilename(filetypes=[("Excel 文件", "*.xlsx")])
        if path:
            self.template_xlsx_path.set(path)

    def select_output_file(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel 文件", "*.xlsx")])
        if path:
            self.output_path.set(path)

    def generate(self):
        try:
            job_pdf = self.job_pdf_path.get()
            resume_pdf = self.resume_pdf_path.get()
            experience_pdf = self.experience_pdf_path.get()
            template_xlsx = self.template_xlsx_path.get()
            output_file = self.output_path.get()
            freetext = self.text_freetext.get("1.0", "end").strip()

            if not all([job_pdf, resume_pdf, experience_pdf, template_xlsx]):
                messagebox.showwarning("缺少文件", "请确保所有PDF和模板Excel文件路径已选择。")
                return
            if not freetext:
                messagebox.showwarning("缺少说明", "请在补充说明框中输入候选人的详细信息。")
                return

            self.btn_generate.config(state=tk.DISABLED)
            self.root.update()

            process_files(job_pdf, resume_pdf, experience_pdf, template_xlsx, freetext, output_file)

            messagebox.showinfo("完成", f"推荐信已生成，保存路径：\n{output_file}")

        except FileNotFoundError as e:
            messagebox.showerror("文件未找到", str(e))
        except Exception as e:
            messagebox.showerror("错误", f"发生错误：{e}")
        finally:
            self.btn_generate.config(state=tk.NORMAL)


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
