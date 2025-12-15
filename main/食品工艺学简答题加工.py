import time

import requests
import xlwt
from bs4 import BeautifulSoup
from xls2xlsx import XLS2XLSX


def ollama_chat_non_stream(model_name, prompt):
	"""
	非流式调用Ollama API（带系统角色）
	:param model_name: 模型名称（如qwen2.5:3b）
	:param prompt: 提问的问题
	:return: 模型的回复内容
	"""
	url = "http://localhost:11434/api/chat"

	data = {
		"model":    model_name,
		"stream":   False,
		"messages": [
			{
				"role":    "system",
				"content": "你是一个资深的食品工艺学教授，学生会询问你食品工艺学相关的问题和提供学生认为的正确选项,你对正确选项进行解释，你的回答不需要使用markdown格式，用纯文本"
			},
			{
				"role":    "user",
				"content": prompt
			}
		]
	}

	try:
		response = requests.post(url, json = data)
		response.raise_for_status()  # 抛出HTTP错误（如404、500）

		result = response.json()
		return result["message"]["content"]

	except requests.exceptions.RequestException as e:
		return f"请求出错：{e}"
	except KeyError as e:
		return f"响应解析错误：缺少{e}字段"


def main(file_name):
	with open(file_name, 'r', encoding = 'utf-8') as f:
		html_content = f.read()

	soup = BeautifulSoup(html_content, 'html.parser')

	questions_with_ans = []

	question_containers = soup.find_all('div', class_ = 'questionLi')

	for idx, container in enumerate(question_containers, 1):
		qt_content = container.find('span', class_ = 'qtContent')
		if not qt_content:
			continue
		question_text = qt_content.get_text(strip = True)
		question_text = ' '.join(question_text.split())

		# <span class="rightAnswerContent">A</span>
		answer_content = container.find('dd', class_ = "rightAnswerContent")
		answer = answer_content.get_text(strip = True)
		anlysis_content = container.find('span', class_ = "qtAnalysis")
		if anlysis_content:
			analysis = anlysis_content.get_text(strip = True)
		else:
			analysis = None
		questions_with_ans.append((question_text, answer, analysis))
	return questions_with_ans


if __name__ == "__main__":
	htmls = ['简答题']
	for html in htmls:
		stime = time.time()
		filename = '食品工艺学' + html + '.html'
		savepath = '食品工艺学' + html
		results = main(filename)
		print(f"共提取到 {filename} {len(results)} 道题：")

		book = xlwt.Workbook()
		sheet = book.add_sheet('success')

		column = ("编号", "题目", "正确答案", "解析")
		for i in range(4):
			sheet.write(0, i, column[i])

		cnt = 1
		for res in results:
			qText, ans, analysis = res
			if not analysis:
				analysis = 'AIGC：' + ollama_chat_non_stream("qwen2.5:3b", qText + ans)
			print(qText, ans, analysis)
			sheet.write(cnt, 0, cnt)
			sheet.write(cnt, 1, qText)
			sheet.write(cnt, 2, ans)
			sheet.write(cnt, 3, analysis)
			cnt += 1
		book.save(savepath + '.xls')
		XLS2XLSX(savepath + '.xls').to_xlsx(savepath + '.xlsx')
		etime = time.time()
		print(f'cost {etime - stime} seconds')
		print('over')
