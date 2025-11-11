import time
import pandas as pd
from playwright.sync_api import sync_playwright
from tqdm import tqdm
import argparse
import datetime
import random
from pathlib import Path
import re
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from pathlib import Path
from openpyxl.styles import Alignment

def read_excel(file_path):
    df = pd.read_excel(file_path)
    question_col = df.columns[0]
    questions = df[question_col].dropna().tolist()
    return questions


def export_excel(results, output_path):
    df = pd.DataFrame(results, columns=["题目", "元宝回答", "截图路径"])
    df.to_excel(output_path, index=False)
    print(f"\n✅ 导出完成：{output_path}")


def export_excel_with_images(results, output_path):
    """
    使用 openpyxl 导出 Excel，并把图片插入到第三列单元格
    results: [[问题, 答案, 图片路径], ...]
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "元宝问答"

    # 写入表头
    ws.append(["题目", "元宝回答", "截图", "截图文件路径"])

    # 设置列宽（可调节）
    ws.column_dimensions['A'].width = 50
    ws.column_dimensions['B'].width = 80
    ws.column_dimensions['C'].width = 30  # 图片列
    ws.column_dimensions['D'].width = 50  # 路径列

    for idx, (question, answer, img_path) in enumerate(results, start=2):
        # 问题列
        ws.cell(row=idx, column=1, value=question)

        # 答案列
        ws.cell(row=idx, column=2, value=answer)
        # answer_cell = ws.cell(row=idx, column=2, value=answer)
        # answer_cell.alignment = Alignment(wrap_text=False, shrink_to_fit=True, vertical="top")

        # 图片列
        if img_path and Path(img_path).exists():
            img = XLImage(img_path)

            # 缩放图片，保持单元格显示合理
            img.width = 200  # px，可调整
            img.height = 120  # px，可调整

            cell_ref = f"C{idx}"
            ws.add_image(img, cell_ref)

            # 可选：调整行高，让图片显示完整
            ws.row_dimensions[idx].height = 90  # approx height in points

        # 路径列
        ws.cell(row=idx, column=4, value=img_path)

    wb.save(output_path)
    print(f"\n✅ 导出完成（含图片）：{output_path}")

def sanitize_filename(name: str) -> str:
    """去除文件名中不合法的字符"""
    return re.sub(r'[\\/:*?"<>|]', "_", name)

def take_screenshot(page, question, index):
    """截图并按日期分类保存"""
    date_str = datetime.date.today().strftime("%Y-%m-%d")
    base_dir = Path("images") / date_str
    # 如果目录存在怎么办，会出问题吗
    base_dir.mkdir(parents=True, exist_ok=True)

    safe_name = sanitize_filename(f"问题_{index}_{question[:30]}")  # 防止文件名过长或有非法字符
    file_path = base_dir / f"{safe_name}.png"
    page.screenshot(path=str(file_path), full_page=True)
    return str(file_path)

def ask_yuanbao(page, question, timeout=60, poll_interval=2, stable_period=1.5):
    """
    基于发送按钮状态判断回答完成的 ask 函数。
    流程：
      1. 记录旧的 section.ybc-p 数量
      2. 在 Quill 编辑器中注入问题并点击发送按钮（id=yuanbao-send-btn）
      3. 等待发送按钮变为 <a class="style_send-btn___mN09m"> 并包含 svg[xmlns="http://www.w3.org/2000/svg"]
      4. 等待该 svg 元素消失（表明生成结束）
      5. 抓取 old_count 之后新增的 section.ybc-p 并拼接返回
    参数：
      - timeout: 整体超时（秒）
      - poll_interval: 轮询间隔（秒）
      - stable_period: 文本稳定判定时间（秒，作为兜底）
    """
    try:
        start_ts = time.time()
        deadline = start_ts + timeout

        # 1) 记录当前回答数量
        old_count = page.locator("section.ybc-p").count()

        # 2) 输入问题（Quill）
        input_box = page.locator("div.ql-editor[contenteditable='true']")
        input_box.click()
        page.keyboard.press("Control+A")
        page.keyboard.press("Backspace")
        page.evaluate(
            """(text) => {
                const p = document.querySelector('div.ql-editor[contenteditable="true"] p');
                if (p) {
                    p.innerText = text;
                    p.dispatchEvent(new InputEvent('input', { bubbles: true }));
                } else {
                    const el = document.querySelector('div.ql-editor[contenteditable="true"]');
                    if (el) {
                        el.innerHTML = '<p>' + text + '</p>';
                        el.dispatchEvent(new InputEvent('input', { bubbles: true }));
                    }
                }
            }""",
            question,
        )

        # 发送
        page.keyboard.press("Enter")

        # 3) 等待发送按钮转换为 a.style__send-btn___mN09m 且包含 svg[xmlns=...]
        # 通过元素捕捉
        btn_selector = ".style__send-btn___mNO9m"
        deadline = time.time() + timeout
        
        reSend = True
        try:
            # 等待按钮出现
            page.wait_for_selector(btn_selector, timeout=10000)
            send_btn = page.locator(btn_selector)
            print(f"✅ question: {question} 已发送，等待 Yuanbao 回答完成...")

            # 等待 svg 出现（表示开始生成）
            while time.time() < deadline:
                if send_btn.locator("svg").count() > 0:
                    print("⏳ Yuanbao 正在回答中...")
                    break
                time.sleep(1)
            else:
                print("⚠️ 未检测到回答开始，可能请求未触发")
                if(reSend):
                    # 重试发送
                    page.keyboard.press("Enter")
                    reSend = False
                    print("⚠️ 未检测到回答开始，可能请求未触发，正在重试...")
                    time.sleep(1)
                else:
                    return "未检测到回答开始，可能请求未触发，重试失败"

            # 等待 svg 消失（表示回答结束）
            while time.time() < deadline:
                if send_btn.locator("svg").count() == 0:
                    print(f"✅ question: {question} 生成结束。")
                    # 到这里，基于按钮的判断成功（生成结束）
                    new_count = page.locator("section.ybc-p").count()
                    # 仅抓取新增部分
                    new_sections = []
                    for i in range(old_count, new_count):
                        try:
                            content = page.locator("section.ybc-p").nth(i).inner_text().strip()
                        except Exception:
                            content = ""
                        if content:
                            new_sections.append(content)
                    if new_sections:
                        return "\n".join(new_sections)
                    else:
                        return "拼接数据出错"
                time.sleep(0.5)

            print(f"⚠️ question: {question} 等待超时（按钮仍在回答中）")
        except Exception:
            # 正在回答的icon一直没出现，可能没有触发相关的发送
            print("正在回答的icon一直没出现，可能没有触发相关的发送")
            pass

        # ====== 兜底策略：等待至少出现新 section 并判定内容稳定 ======
        # 等待新 section 出现（直到 deadline）
        while time.time() < deadline:
            current_count = page.locator("section.ybc-p").count()
            if current_count > old_count:
                break
            time.sleep(poll_interval)
        else:
            return "⚠️ 超时：未检测到新回答出现"

        # 等待数量在 stable_period 内不再变化
        last_change_ts = time.time()
        prev_count = page.locator("section.ybc-p").count()
        while time.time() < deadline:
            cur = page.locator("section.ybc-p").count()
            if cur != prev_count:
                prev_count = cur
                last_change_ts = time.time()
            else:
                if time.time() - last_change_ts >= stable_period:
                    break
            time.sleep(poll_interval)

        # 最后对新增 sections 做文本稳定轮询（短时间内文本不再变化即视为完成）
        new_count = page.locator("section.ybc-p").count()
        first_new_index = old_count
        last_text = ""
        last_text_change_ts = time.time()
        try:
            last_text = page.locator("section.ybc-p").nth(first_new_index).inner_text().strip()
        except Exception:
            last_text = ""
        while time.time() < deadline:
            try:
                cur_text = page.locator("section.ybc-p").nth(first_new_index).inner_text().strip()
            except Exception:
                cur_text = ""
            if cur_text != last_text:
                last_text = cur_text
                last_text_change_ts = time.time()
            else:
                if time.time() - last_text_change_ts >= stable_period:
                    break
            time.sleep(poll_interval)

        # 最终抓取新增 section 并返回
        new_count = page.locator("section.ybc-p").count()
        new_sections = []
        for i in range(old_count, new_count):
            try:
                content = page.locator("section.ybc-p").nth(i).inner_text().strip()
            except Exception:
                content = ""
            if content:
                new_sections.append(content)

        if not new_sections:
            return "⚠️ 未抓取到新回答（可能页面结构已变化）"

        return "\n".join(new_sections)

    except Exception as e:
        return f"❌ 抓取出错: {e}"


def main(input_path, output_path=None, interval=3, random_delay=True):
    questions = read_excel(input_path)
    results = []

    if not output_path:
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
        output_path = f"results_{timestamp}.xlsx"

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=100)
        context = browser.new_context()
        page = context.new_page()
        page.goto("https://yuanbao.tencent.com/")

        print("请手动登录元宝，登录完成后按 Enter 继续...")
        input()

        index = 2 # 当前处理到问题的编号
        for q in tqdm(questions, desc="正在处理题目"):
            ans = ask_yuanbao(page, q)

            # ✅ 新增：自动截图
            img_path = take_screenshot(page, q, index)
            index = index + 1
            print(f"📸 已保存截图：{img_path}")

            results.append([q, ans, img_path])

            delay = interval + (random.uniform(0, 1) if random_delay else 0)
            print(f"question:{q} 获取到回答{ans}\n睡眠{delay:.2f}秒再发送下一个问题")
            time.sleep(delay)

        export_excel_with_images(results, output_path)
        # export_excel(results, output_path)

        print("\n✅ 所有题目已完成！")
        print("📖 请在浏览器中查看并核对结果。")
        input("按 Enter 键关闭浏览器并退出程序...")
        browser.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="元宝自动问答工具（稳定版 v3）")
    parser.add_argument("--input", required=True, help="输入题目 Excel 文件路径")
    parser.add_argument("--output", help="输出结果 Excel 文件路径（可选）")
    parser.add_argument("--interval", type=int, default=3, help="每次调用间隔秒数")
    parser.add_argument("--no-random-delay", action="store_true", help="关闭随机延时")
    args = parser.parse_args()

    main(args.input, args.output, args.interval, not args.no_random_delay)
