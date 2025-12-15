import ctypes
import datetime
import locale
import os
import random
import sys
import tempfile

from PySide6.QtCore import QPoint, Qt, QUrl
from PySide6.QtGui import QFont, QIcon, QShortcut, QKeySequence
from PySide6.QtMultimedia import QSoundEffect
from PySide6.QtWidgets import (
	QApplication, QWidget,
	QSplitter, QHBoxLayout, QVBoxLayout,
	QLineEdit, QTextEdit,
	QPushButton, QMessageBox,
	QToolTip, QLabel,
	QFileDialog, QDialog, QFontDialog
)
from PySide6.QtWidgets import QSystemTrayIcon
from openpyxl import Workbook
from openpyxl import load_workbook

from hardware_lock import HardwareLock


class QuizReader(QWidget):
	def __init__(self, free_mode = False):
		super().__init__()

		self.free_mode = free_mode
		self.app_manager = app_manager  # 关联应用管理器

		# 数据与控件初始化（使用list[dict]替代pandas的DataFrame）
		self.question_list = []  # 存储题库数据：每个元素是1道题的dict
		self.question_text = QTextEdit()  # 题目显示框
		self.explanation_text = QTextEdit()  # 解析显示框
		self.jump_input = QLineEdit()  # 题号跳转输入框

		# 快捷键初始化
		self.a_button = QShortcut(QKeySequence(Qt.Key.Key_A), self)
		self.b_button = QShortcut(QKeySequence(Qt.Key.Key_B), self)
		self.c_button = QShortcut(QKeySequence(Qt.Key.Key_C), self)
		self.d_button = QShortcut(QKeySequence(Qt.Key.Key_D), self)
		self.p_button = QShortcut(QKeySequence(Qt.Key.Key_P), self)
		self.bulb_shortcut = QShortcut(QKeySequence(Qt.Key.Key_L), self)
		self.random_shortcut = QShortcut(QKeySequence(Qt.Key.Key_R), self)
		self.mute_shortcut = QShortcut(QKeySequence(Qt.Key.Key_M), self)
		self.esc_shortcut = QShortcut(QKeySequence(Qt.Key.Key_Escape), self)
		self.ctrlw_button = QShortcut(QKeySequence("Ctrl+W"), self)

		# 功能按钮初始化
		self.export_button = QPushButton('导出错题(E)')
		self.font_button = QPushButton('字体(F)')
		self.jump_button = QPushButton('跳转(J)')
		self.bulb_button = QPushButton('黑夜(L)')
		self.switch_button = QPushButton('切换题型(Q)')
		self.mute_button = QPushButton('音效(M)：开')
		self.random_button = QPushButton('乱序模式(R)')
		self.next_button = QPushButton('下一题(S)')
		self.prev_button = QPushButton('上一题(W)')

		self.jump_label = QLabel(f"共{0}题 | 题号:")  # 题目计数标签

		# 模式与状态变量
		self.light = False
		self.random_mode = False  # 乱序模式开关
		self.sound_enabled = True  # 音效开关
		self.current_index = 0  # 当前题目索引
		self.user_answer = ""  # 用户答案
		self.wrong_questions = []  # 错题记录列表

		# 基础路径与界面初始化
		self.base_dir = os.path.dirname(os.path.abspath(__file__))  # 程序根目录
		self.init_sounds(self.base_dir)  # 初始化音效
		self.setWindowIcon(QIcon(os.path.join(self.base_dir, "icon.ico")))  # 设置窗口图标
		self.setStyleSheet(self._get_style())  # 设置界面样式
		self.init_ui()  # 初始化界面布局
		self.setAcceptDrops(True)  # 允许拖放文件
		self.select_file()  # 启动时选择题库文件

	def init_ui(self):
		"""初始化界面布局"""
		main_layout = QVBoxLayout()  # 主布局（垂直）

		# 题目与解析显示区（可拖动调整比例）
		splitter_layout = QSplitter(Qt.Orientation.Vertical)
		self.question_text.setFont(QFont('Microsoft YaHei', 18))
		self.question_text.setReadOnly(True)
		splitter_layout.addWidget(self.question_text)
		self.explanation_text.setFont(QFont('Microsoft YaHei', 18))
		self.explanation_text.setReadOnly(True)
		splitter_layout.addWidget(self.explanation_text)
		splitter_layout.setStretchFactor(0, 3)  # 题目区占比3
		splitter_layout.setStretchFactor(1, 1)  # 解析区占比1
		splitter_layout.setChildrenCollapsible(True)  # 允许折叠

		# 功能按钮布局（水平）
		func_layout = QHBoxLayout()
		self.jump_label.setMaximumWidth(120)
		self.jump_label.setFont(QFont('Microsoft YaHei', 12))
		func_layout.addWidget(self.jump_label)
		self.jump_input.setFont(QFont('Microsoft YaHei', 12))
		func_layout.addWidget(self.jump_input)
		self.jump_button.setFont(QFont('Microsoft YaHei', 12))
		self.jump_button.clicked.connect(self.jump_to_question)
		self.jump_button.setShortcut('J')
		func_layout.addWidget(self.jump_button)
		self.font_button.setFont(QFont('Microsoft YaHei', 12))
		self.font_button.clicked.connect(self.change_font)
		self.font_button.setShortcut('F')
		func_layout.addWidget(self.font_button)
		self.bulb_button.setFont(QFont('Microsooft YaHei', 12))
		self.bulb_button.clicked.connect(self.toggle_bulb)
		func_layout.addWidget(self.bulb_button)
		self.mute_button.setFont(QFont('Microsoft YaHei', 12))
		self.mute_button.clicked.connect(self.toggle_sound)
		func_layout.addWidget(self.mute_button)
		self.switch_button.setFont(QFont('Microsoft YaHei', 12))
		self.switch_button.clicked.connect(self.select_file)
		self.switch_button.setShortcut('Q')
		func_layout.addWidget(self.switch_button)
		self.export_button.setFont(QFont('Microsoft YaHei', 12))
		self.export_button.clicked.connect(self.save_wrong_questions)
		self.export_button.setShortcut('E')
		func_layout.addWidget(self.export_button)
		self.random_button.setFont(QFont('Microsoft YaHei', 12))
		self.random_button.clicked.connect(self.toggle_random_mode)
		func_layout.addWidget(self.random_button)

		# 导航按钮布局（水平）
		navi_layout = QHBoxLayout()
		self.prev_button.setFont(QFont('Microsoft YaHei', 12))
		self.prev_button.clicked.connect(self.prev_question)
		self.prev_button.setShortcut('W')
		navi_layout.addWidget(self.prev_button)
		self.next_button.setFont(QFont('Microsoft YaHei', 12))
		self.next_button.clicked.connect(self.next_question)
		self.next_button.setShortcut('S')
		navi_layout.addWidget(self.next_button)

		# 组装主布局
		main_layout.addLayout(func_layout)
		main_layout.addWidget(splitter_layout)
		main_layout.addLayout(navi_layout)
		self.setLayout(main_layout)

		# 快捷键绑定
		self.question_text.setFocus()
		self.a_button.activated.connect(lambda: self.check_answer('A'))
		self.b_button.activated.connect(lambda: self.check_answer('B'))
		self.c_button.activated.connect(lambda: self.check_answer('C'))
		self.d_button.activated.connect(lambda: self.check_answer('D'))
		self.p_button.activated.connect(lambda: self.check_answer('P'))
		self.bulb_shortcut.activated.connect(self.toggle_bulb)
		self.random_shortcut.activated.connect(self.toggle_random_mode)
		self.mute_shortcut.activated.connect(self.toggle_sound)
		self.esc_shortcut.activated.connect(self.confirm_close)
		self.ctrlw_button.activated.connect(self.confirm_close)

		# 窗口基础设置
		self.setWindowTitle('小步食品工艺学')
		self.setGeometry(400, 50, 800, 800)
		self.show()

	def init_sounds(self, base_dir):
		"""初始化所有音效（按字典批量创建音效对象）"""
		sound_files = {
			'correct_sound': 'correct.wav',  # 正确音效
			'wrong_sound':   'wrong.wav',  # 错误音效
			'next_sound':    'next.wav',  # 下一题音效
			'prev_sound':    'prev.wav',  # 上一题音效
			'mode_sound':    'mode.wav',  # 模式切换音效
			'export_sound':  'export.wav',  # 导出音效
			'select_sound':  'select.wav',  # 选择文件音效
			'jump_sound':    'jump.wav',  # 跳转音效
			'end_sound':     'end.wav',  # 结束音效
			'mute_sound':    'mute.wav',  # 静音音效
			'font_sound':    'font.wav',  # 字体切换音效
			'bulb_sound':    'bulb.wav',
			'welcome_sound': 'welcome.wav',
		}
		# 批量创建音效属性并绑定路径
		audio_dir = os.path.join(base_dir, "audios")
		for sound_name, sound_file in sound_files.items():
			sound = QSoundEffect()
			sound.setSource(QUrl.fromLocalFile(os.path.join(audio_dir, sound_file)))
			setattr(self, sound_name, sound)

	def _get_style(self):
		"""获取界面样式表"""
		return """
	    QToolTip {
	        background-color: transparent;
	        color: #ffffff;
	        border: 2px solid #ffffff;
	        border-radius: 8px;
	        padding: 12px 15px;
	        font-family: "Microsoft YaHei", "SimHei", sans-serif;
	        font-size: 25px;
	        font-weight: 500;
	        box-shadow: 0 4px 8px rgba(0, 0, 0, 0.15);
	        line-height: 1.5;
	    }
	    QLineEdit {
	        background-color: #000000;
	        color:#00ffff;
	        padding: 0px;
	        border-radius: 5px;
	        border: 1px solid #a0a0a0;  
	        text-align: center;
	        max-width: 45px;
	    }
	    QLineEdit:focus {
	        border: 1px solid #606060; 
	    }
	    QTextEdit {
	        text-align: center;
	        color: #ffffff;
	        background-color: #000000;
	    }
	    """

	def change_font(self):
		"""打开字体选择对话框，修改题目/解析字体（记忆当前选择）"""
		self.play_sound(self.font_sound)
		try:
			# 关键修改：获取当前显示框的字体作为默认值（而非固定字体）
			# 题目框和解析框字体一致，取其中一个即可
			current_font = self.question_text.font()

			# 打开字体对话框，默认选中当前字体
			ok, selected_font = QFontDialog.getFont(current_font, self, "选择字体")

			if ok:
				# 应用选中的字体到两个显示框
				self.question_text.setFont(selected_font)
				self.explanation_text.setFont(selected_font)
		except Exception as e:
			print(f"字体选择错误: {e}")
			QMessageBox.warning(self, "错误", f"字体选择失败: {e}")

	def toggle_sound(self):
		"""切换音效开关（开/关）"""
		self.sound_enabled = not self.sound_enabled
		if self.sound_enabled:
			self.mute_button.setText('音效(M)：开')
		else:
			self.mute_button.setText('音效(M)：关')
		self.play_sound(self.mute_sound)

	def toggle_bulb(self):
		"""切换音效开关（开/关）"""
		self.light = not self.light
		if self.light:
			self.bulb_button.setText('白天(L)')
			self.setStyleSheet(
					"""
		QToolTip {
            background-color: transparent;
            color: #ffffff;
            border: 2px solid #ffffff;
            border-radius: 8px;
            padding: 12px 15px;
            font-family: "Microsoft YaHei", "SimHei", sans-serif;
            font-size: 25px;
            font-weight: 500;
            box-shadow: 0 4px 8px rgba(0, 0, 0, 0.15);
            line-height: 1.5;
        }

        QLineEdit {
            background-color: #000000;
            padding: 0px;
            border-radius: 5px;
            border: 1px solid #a0a0a0;
            text-align: center;
            max-width: 45px;
        }

        QLineEdit:focus {
            border: 1px solid #606060;
        }

		QTextEdit {
				text-align: center;
				color: #000000;
				background-color: #ffffff;
		}
			"""
			)
		else:
			self.bulb_button.setText('黑夜(L)')
			self.setStyleSheet(
					"""
							QToolTip {
            background-color: transparent;
            color: #ffffff;
            border: 2px solid #ffffff;
            border-radius: 8px;
            padding: 12px 15px;
            font-family: "Microsoft YaHei", "SimHei", sans-serif;
            font-size: 25px;
            font-weight: 500;
            box-shadow: 0 4px 8px rgba(0, 0, 0, 0.15);
            line-height: 1.5;
        }

        QLineEdit {
            background-color: #000000;
            padding: 0px;
            border-radius: 5px;
            border: 1px solid #a0a0a0;
            text-align: center;
            max-width: 45px;
        }

        QLineEdit:focus {
            border: 1px solid #606060;
        }

		QTextEdit {
				text-align: center;
				color: #ffffff;
				background-color: #000000;
		}
			"""
			)
		self.play_sound(self.bulb_sound)

	def play_sound(self, sound):
		"""播放音效（音效开启时才播放）"""
		if self.sound_enabled:
			sound.play()

	def confirm_close(self):
		"""关闭前确认：先确认退出，再确认是否保存错题"""
		# 第一次确认：是否退出
		confirm = QMessageBox.question(
				self,
				"确认退出",
				"确认退出？",
				QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
				QMessageBox.StandardButton.No
		)
		if confirm != QMessageBox.StandardButton.Yes:
			return False

		# 第二次确认：是否保存错题
		reconfirm = QMessageBox.question(
				self,
				"是否保存错题",
				"是否保存错题以便复习？",
				QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
				QMessageBox.StandardButton.Yes
		)
		if reconfirm == QMessageBox.StandardButton.Yes:
			self.save_wrong_questions()

		sys.exit(0)

	def closeEvent(self, event):
		"""重写窗口关闭事件：触发退出确认"""
		if not self.confirm_close():
			event.ignore()
			return
		# 检查许可证状态，决定是否允许关闭
		if self.save_wrong_questions() == 'with license':
			event.ignore()
			return
		event.accept()

	def dragEnterEvent(self, event):
		"""拖放文件进入窗口时：允许拖放（仅Excel文件）"""
		if event.mimeData().hasUrls():
			event.acceptProposedAction()

	def dropEvent(self, event):
		"""拖放文件释放时：加载Excel题库"""
		for url in event.mimeData().urls():
			file_path = url.toLocalFile()
			if file_path.endswith(('.xlsx', '.xls')):
				self.load_file(file_path)
				break

	def save_wrong_questions(self):
		"""用openpyxl保存错题到Excel（替换pandas.to_excel）"""
		# 非免费模式需先验证许可证
		if not self.free_mode and not app_manager.check_license():
			return "without license"

		# 有错题才执行保存
		if self.wrong_questions:
			try:
				folder_name = "错题记录"
				# 文件夹不存在则创建
				if not os.path.exists(folder_name):
					os.makedirs(folder_name)
				self.play_sound(self.export_sound)

				# 创建Excel工作簿
				wb = Workbook()
				ws = wb.active  # 获取默认工作表
				ws.title = "错题记录"  # 重命名工作表

				# 写入表头（从错题数据中提取列名）
				if self.wrong_questions:
					headers = list(self.wrong_questions[0].keys())
					ws.append(headers)  # 第一行写入表头

					# 写入错题数据（逐行写入）
					for question in self.wrong_questions:
						row_data = [question[header] for header in headers]
						ws.append(row_data)

				# 保存文件（带时间戳避免重名）
				current_time = datetime.datetime.now().strftime("%Y%m%d%H%M%S")
				file_path = os.path.join(folder_name, f'错题记录{current_time}.xlsx')
				wb.save(file_path)
				wb.close()  # 关闭工作簿释放资源

				self.show_success_message(f"错题已保存至'{file_path}'")
			except Exception as e:
				self.play_sound(self.wrong_sound)
				self.show_error_message(f"保存错题失败: {e}")

		return 'with license'

	def toggle_random_mode(self):
		"""切换乱序/顺序模式（需验证许可证）"""
		if not self.free_mode and not app_manager.check_license():
			return 'without license'

		self.random_mode = not self.random_mode
		self.play_sound(self.mode_sound)
		# 更新按钮文本与提示
		if self.random_mode:
			self.random_button.setText('顺序模式(R)')
			self.show_success_message("已切换至乱序模式")
		else:
			self.random_button.setText('乱序模式(R)')
			self.show_success_message("已切换至顺序模式")

		return 'with license'

	def jump_to_question(self):
		"""跳转到指定题号（输入框输入题号）"""
		if not self.question_list:  # 检查题库是否为空
			return

		try:
			target = int(self.jump_input.text()) - 1  # 转换为0-based索引
			# 检查题号是否有效
			if 0 <= target < len(self.question_list):
				self.play_sound(self.jump_sound)
				self.current_index = target
				self.show_question()
			else:
				self.play_sound(self.wrong_sound)
				self.show_error_message("请输入有效题号！")
		except ValueError:
			self.play_sound(self.wrong_sound)
			self.show_error_message("请输入数字！")

	def add_wrong_question(self):
		"""将当前题目添加到错题记录（避免重复添加）"""
		if self.question_list and 0 <= self.current_index < len(self.question_list):
			current_question = self.question_list[self.current_index]
			# 检查题目是否已在错题列表中
			if not any(q['题目'] == current_question['题目'] for q in self.wrong_questions):
				self.wrong_questions.append(current_question)

	def select_file(self):
		"""打开文件选择对话框，选择Excel题库"""
		self.play_sound(self.select_sound)
		file_dialog = QFileDialog(self)
		file_dialog.setWindowTitle('选择题型')
		file_dialog.setNameFilter("Excel Files (*.xlsx *.xls)")
		if file_dialog.exec() == QDialog.DialogCode.Accepted:
			file_path = file_dialog.selectedFiles()[0]
			self.load_file(file_path)

	def load_file(self, file_path):
		"""用openpyxl读取Excel题库（替换pandas.read_excel）"""
		try:
			self.question_list = []  # 清空旧数据
			wb = load_workbook(file_path, data_only = True)  # 打开Excel文件（仅读取数据）
			ws = wb.active  # 获取默认工作表

			# 读取表头（第一行作为字典的键）
			headers = []
			for cell in ws[1]:  # ws[1]表示第一行
				headers.append(cell.value)

			# 读取题目数据（从第二行开始，逐行转为字典）
			for row in ws.iter_rows(min_row = 2, values_only = True):  # 跳过表头行
				question_dict = dict(zip(headers, row))  # 表头与行数据配对成字典
				self.question_list.append(question_dict)

			# 更新题目计数标签
			self.jump_label.setText(f"共{len(self.question_list)}题 | 题号:")
			self.show_question()
			self.play_sound(self.next_sound)
			wb.close()  # 关闭工作簿释放资源
		except Exception as e:
			self.play_sound(self.wrong_sound)
			self.show_error_message(f"读取文件失败: {e}")

	def show_question(self):
		"""显示当前题目与解析（纯文本格式）"""
		if self.question_list and 0 <= self.current_index < len(self.question_list):
			# 读取当前题目数据
			current_question = self.question_list[self.current_index]
			question = current_question['题目']
			option_a = current_question['选项A']
			option_b = current_question['选项B']
			option_c = current_question['选项C']
			option_d = current_question['选项D']

			# 格式化纯文本显示
			formatted_text = f"题目：\n\n{question}\n\nA. {option_a}\nB. {option_b}\nC. {option_c}\nD. {option_d}"
			self.question_text.setPlainText(formatted_text)
			self.question_text.setAlignment(Qt.AlignmentFlag.AlignCenter)

			# hook! （保留HTML格式显示的钩子，未启用）
			# formatted_text = f"""
			# <div style="text-align: center;">
			#     <p><strong>题目：</strong></p>
			#     <p>{question}</p>
			#     <p>A. {option_a}</p>
			#     <p>B. {option_b}</p>
			#     <p>C. {option_c}</p>
			#     <p>D. {option_d}</p>
			# </div>
			# """
			# self.question_text.setHtml(formatted_text)

			# 显示解析与正确答案
			explanation = current_question['解析']
			answer = current_question['正确答案']
			self.explanation_text.setPlainText(f"解析： {answer}\n\n{explanation}")
			self.explanation_text.setAlignment(Qt.AlignmentFlag.AlignCenter)

			self.update_counter_label()  # 更新题号输入框
		else:
			# 超出题库范围时显示结尾提示
			self.question_text.setPlainText('这是结尾...')
			self.explanation_text.setPlainText('这是结尾...')

		self.question_text.setFocus()

	def prev_question(self):
		"""显示上一题（乱序模式随机选，顺序模式前一题）"""
		if not self.question_list:  # 检查题库是否为空
			return

		if self.random_mode:
			self.current_index = random.randint(0, len(self.question_list) - 1)
		else:
			if self.current_index > 0:
				self.current_index -= 1

		self.play_sound(self.prev_sound)
		self.show_question()

	def next_question(self):
		"""显示下一题（乱序模式随机选，顺序模式下一题）"""
		if not self.question_list:  # 检查题库是否为空
			return

		if self.random_mode:
			self.current_index = random.randint(0, len(self.question_list) - 1)
		else:
			if self.current_index < len(self.question_list) - 1:
				self.current_index += 1
			elif self.current_index == len(self.question_list) - 1:
				# 最后一题时显示结尾
				self.current_index += 1
				self.question_text.setPlainText('这是结尾...')
				self.explanation_text.setPlainText('这是结尾...')
				self.play_sound(self.end_sound)
				return

		self.play_sound(self.next_sound)
		self.show_question()

	def check_answer(self, user_answer):
		"""检查用户答案是否正确（处理判断题特殊情况）"""
		if self.question_list and 0 <= self.current_index < len(self.question_list):
			current_question = self.question_list[self.current_index]
			correct_answer = current_question['正确答案']

			if user_answer == 'P':
				self.play_sound(self.correct_sound)
				self.show_success_message("回答正确！")
				self.next_question()
			else:

				if correct_answer in ['正确', '错误', '对', '错']:

					if correct_answer in ['正确', '对']:
						correct_answer = True
					else:
						correct_answer = False

					if user_answer in ['A', 'C']:
						user_answer = True
					else:
						user_answer = False

				if user_answer == correct_answer:
					self.play_sound(self.correct_sound)
					self.show_success_message("回答正确！")
					self.next_question()
				else:
					self.add_wrong_question()
					self.play_sound(self.wrong_sound)
					self.show_success_message("回答错误！")


	def update_counter_label(self):
		"""更新题号输入框：显示当前题号（1-based）"""
		if self.question_list and 0 <= self.current_index < len(self.question_list):
			current_num = self.current_index + 1
			self.jump_input.setText(str(current_num))

	def show_success_message(self, message):
		"""显示成功提示（悬浮 tooltip）"""
		QToolTip.showText(
				self.mapToGlobal(QPoint(250, 250)),  # 提示位置
				message,
				self,
				self.rect(),
				800  # 提示显示时间（毫秒）
		)

	def show_error_message(self, message):
		"""显示错误提示（弹窗）"""
		QMessageBox.warning(self, "错误", message)


class MachineCodeDialog(QDialog):
	def __init__(self, machine_code):
		super().__init__()
		self.machine_code = machine_code  # 机器码

		# 窗口基础设置
		self.setWindowTitle("请发给 小步")
		self.setFixedSize(400, 200)
		base_dir = os.path.dirname(os.path.abspath(__file__))
		self.setWindowIcon(QIcon(os.path.join(base_dir, "icon.ico")))

		# 布局与控件
		layout = QVBoxLayout()
		# 机器码显示标签
		self.code_label = QLabel(machine_code)
		self.code_label.setFont(QFont('Consolas', 14, QFont.Weight.Bold))
		self.code_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
		self.code_label.setStyleSheet(
				"background-color: #000000; padding: 20px; border-radius: 5px;"
		)
		layout.addWidget(self.code_label)
		# 复制按钮
		copy_btn = QPushButton("1. 一键复制")
		copy_btn.setFont(QFont('Microsoft YaHei', 12))
		copy_btn.clicked.connect(self.copy_to_clipboard)
		layout.addWidget(copy_btn)
		# 确认按钮
		confirm_btn = QPushButton("2. 进入验证")
		confirm_btn.setFont(QFont('Microsoft YaHei', 12))
		confirm_btn.clicked.connect(self.accept)
		layout.addWidget(confirm_btn)

		self.setLayout(layout)

	def copy_to_clipboard(self):
		"""复制机器码到剪贴板，并提示成功"""
		clipboard = QApplication.clipboard()
		clipboard.setText(self.machine_code)
		QMessageBox.information(
				self, "复制成功",
				"请发给 小步",
				QMessageBox.StandardButton.Ok
		)


class RegCodeDialog(QDialog):
	def __init__(self, attempts, max_attempts):
		super().__init__()
		self.attempts = attempts  # 当前尝试次数
		self.max_attempts = max_attempts  # 最大尝试次数

		# 窗口基础设置
		self.setWindowTitle("验证码输入")
		self.setFixedSize(400, 200)
		base_dir = os.path.dirname(os.path.abspath(__file__))
		self.setWindowIcon(QIcon(os.path.join(base_dir, "icon.ico")))

		# 布局与控件
		layout = QVBoxLayout()
		# 提示标签（显示剩余尝试次数）
		tip_label = QLabel(f"请粘贴验证码({attempts}/{max_attempts})")
		tip_label.setFont(QFont('Microsoft YaHei', 18))
		tip_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
		layout.addWidget(tip_label)
		# 验证码输入框
		self.input_field = QLineEdit()
		self.input_field.setFont(QFont('Consolas', 14, QFont.Weight.Bold))
		self.input_field.setAlignment(Qt.AlignmentFlag.AlignCenter)
		layout.addWidget(self.input_field)
		# 验证按钮
		confirm_btn = QPushButton("验证")
		confirm_btn.setFont(QFont('Microsoft YaHei', 12))
		confirm_btn.clicked.connect(self.accept)
		layout.addWidget(confirm_btn)

		self.setLayout(layout)

	def get_reg_code(self):
		"""获取用户输入的验证码（去除首尾空格）"""
		return self.input_field.text().strip()


class LicenseValidator:
	def __init__(self):
		self.lock = HardwareLock()  # 硬件锁对象（用于生成/验证机器码）
		self.max_attempts = 3  # 验证码最大尝试次数
		# 许可证文件路径（临时目录下的隐藏文件）
		self.license_path = os.path.join(tempfile.gettempdir(), ".ncu_quiz_license.key")
		self.base_dir = os.path.dirname(os.path.abspath(__file__))  # 程序根目录
		self.init_sounds(self.base_dir)  # 初始化音效

	def init_sounds(self, base_dir):
		"""初始化所有音效（按字典批量创建音效对象）"""
		sound_files = {
			'welcome_sound': 'welcome.wav',
		}
		# 批量创建音效属性并绑定路径
		for sound_name, sound_file in sound_files.items():
			sound = QSoundEffect()
			sound.setSource(QUrl.fromLocalFile(os.path.join(base_dir, sound_file)))
			setattr(self, sound_name, sound)

	def validate(self):
		"""完整许可证验证流程：先读现有许可证，无效则启动激活流程"""
		reg_code = self._try_read_license()
		if reg_code is None or not self.lock.verify_reg_code(reg_code):
			return self._run_activation_flow()
		return True

	def _try_read_license(self):
		"""尝试读取现有许可证文件，验证有效则返回"""
		try:
			with open(self.license_path, "r", encoding = 'utf-8') as f:
				reg_code = f.read().strip()
				if self.lock.verify_reg_code(reg_code):
					return reg_code
		except FileNotFoundError:
			pass  # 许可证文件不存在，直接返回None
		except Exception as e:
			print(f'许可证读取错误: {e}')
		return None

	def _run_activation_flow(self):
		"""激活流程：显示机器码→获取验证码→验证（最多3次尝试）"""
		attempts = 0
		self._show_machine_code(self.lock.generate_machine_code())  # 显示机器码

		while attempts < self.max_attempts:
			attempts += 1
			reg_input = self._get_registration_input(attempts)
			if reg_input is None:
				return False
			if self._validate_registration(reg_input):
				QMessageBox.information(None, "欢迎", "感谢你的支持！", QMessageBox.StandardButton.Ok)
				self.welcome_sound.play()
				return True

		return False

	@staticmethod
	def _show_machine_code(machine_code):
		"""显示机器码对话框"""
		code_dialog = MachineCodeDialog(machine_code)
		code_dialog.exec()

	@staticmethod
	def hide_file(path):
		"""设置文件为隐藏属性（仅Windows系统有效）"""
		if os.name == 'nt':
			try:
				ctypes.windll.kernel32.SetFileAttributesW(path, 2)
			except:
				pass

	def _get_registration_input(self, attempt):
		"""获取用户输入的验证码（通过对话框）"""
		reg_dialog = RegCodeDialog(attempt, self.max_attempts)
		if reg_dialog.exec() == QDialog.DialogCode.Accepted:
			return reg_dialog.get_reg_code()
		return None

	def _validate_registration(self, reg_input):
		"""验证验证码：有效则保存许可证文件"""
		if self.lock.verify_reg_code(reg_input):
			self._save_license(reg_input)
			return True
		return False

	def _save_license(self, reg_code):
		"""保存验证码到许可证文件，并设置为隐藏"""
		try:
			with open(self.license_path, "w", encoding = 'utf-8') as f:
				f.write(reg_code)
			LicenseValidator.hide_file(self.license_path)
		except Exception as e:
			print(f"许可证保存错误: {e}")

	@staticmethod
	def is_expired():
		"""检查许可证是否过期（暂不开启，固定返回False）"""
		# return datetime.datetime.now().year > 2025
		return False


class ApplicationManager:
	def __init__(self, free_mode = True):
		self.free_mode = free_mode  # 免费模式开关
		self.base_dir = os.path.dirname(os.path.abspath(__file__))  # 程序根目录
		self.app = QApplication(sys.argv)  # 应用实例
		self.app.setWindowIcon(QIcon(os.path.join(self.base_dir, "icon.ico")))  # 应用图标
		self.validator = LicenseValidator()  # 许可证验证对象
		self.welcome_sound = QSoundEffect()

		tray = QSystemTrayIcon(QIcon("icon.png"))

	# menu = QMenu()
	# tray.setContextMenu(menu)
	# tray.show()

	def run(self):
		"""运行应用程序：初始化环境→启动题库→处理退出"""
		try:
			self._setup_environment()
			reader = QuizReader(self.free_mode)  # 启动题库窗口
			ret = self.app.exec()  # 运行应用事件循环
			reader.save_wrong_questions()  # 退出前保存错题
			sys.exit(ret)
		except Exception as e:
			# 捕获全局错误，弹窗提示
			QMessageBox.critical(None, "系统错误", f"程序运行出错: {str(e)}")
			sys.exit(1)

	def _setup_environment(self):
		"""设置应用环境：中文 locale + Fusion 样式"""
		locale.setlocale(locale.LC_ALL, 'zh_CN.UTF-8')
		# self.app.setStyle('windows11')
		self.app.setStyle('Fusion')

	def check_license(self):
		"""检查许可证状态：先检查是否过期，再检查是否有效"""
		if self.validator.is_expired():
			QMessageBox.information(None, "时间过期", "请联系小步", QMessageBox.StandardButton.Ok)
			return False
		if not self.validator.validate():
			QMessageBox.information(None, "非开放功能", "请联系小步", QMessageBox.StandardButton.Ok)
			return False

		return True


if __name__ == '__main__':
	app_manager = ApplicationManager()
	app_manager.run()

# pyinstaller --onefile --windowed --clean --noconfirm --exclude-module=tkinter --exclude-module=unittest --exclude-module=test --add-binary "icon.ico;." --add-binary "audios;audios" --upx-dir "E:\upx-5.0.2-win64" --icon "icon.ico" --name "食品工艺学" --disable-windowed-traceback 食品工艺学.py
