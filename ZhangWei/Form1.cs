using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Diagnostics;

namespace ZhangWei
{
	public partial class Form1 : Form
	{
		// 导入user32.dll中的keybd_event函数
		[DllImport("user32.dll")]
		static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);

		// 虚拟键码定义
		private const byte VK_MENU = 0x12;   // Alt键
		private const byte VK_TAB = 0x09;    // Tab键
		private const byte VK_CONTROL = 0x11; // Ctrl键
		private const byte VK_V = 0x56;      // V键

		// 按键状态
		private const uint KEYEVENTF_KEYDOWN = 0x0000; // 按键按下
		private const uint KEYEVENTF_KEYUP = 0x0002;   // 按键释放

		// start
		// 全局变量定义（放在最前）
		private DataTable globalDt; // 表格数据源
		private int? currentSelectedNum = null; // 当前选中的Num值
		private bool OnTop = false;
		private bool AutoReadSum = false;
		private string _lastTextBox2Text = "";

		// 数据结构定义
		private struct CSVIN
		{
			public int num;          // 序号（初始0）
			public string name;      // 名称（初始空）
			public string nameText;  // 文本（初始空）
			public int sum;          // 累加器（初始0）
			public string[] PossibleName; // 可能的名称组合
		}

		private CSVIN[] CSV;  // 存储CSV数据的全局数组


		// 1. 构造函数（初始化UI相关）
		public Form1()
		{
			InitializeComponent();
			// 批量绑定按钮事件
			for (int i = 1; i <= 36; i++)
			{
				Control[] controls = this.Controls.Find($"button{i}", true);
				if (controls.Length > 0 && controls[0] is Button btn)
				{
					btn.Click += Button_Click;
				}
			}
			// 批量绑定标签事件
			for (int i = 9; i <= 23; i++)
			{
				// 查找名为label9到label23的控件
				Control[] controls = this.Controls.Find($"label{i}", true);
				if (controls.Length > 0 && controls[0] is Label lbl)
				{
					// 绑定自定义的标签点击事件
					lbl.Click += Label_Click;
				}
			}
			//Control[] btn39 = this.Controls.Find("button39", true);
			//if (btn39.Length > 0 && btn39[0] is Button b39)
			//{

			//	b39.Click += Button39_Click;
			//}
			//Control[] btn40 = this.Controls.Find("button40", true);
			//if (btn40.Length > 0 && btn40[0] is Button b40)
			//{
			//	b40.Click += Button40_Click;
			//}

			// 绑定表格选中事件
			dataGridView1.SelectionChanged += DataGridView1_SelectionChanged;

			textBox2.KeyPress += TextBox2_KeyPress;
		}

		// 2. 窗体加载（初始化数据和表格）
		private void Form1_Load(object sender, EventArgs e)
		{
			// 初始化表格数据源（解决null问题）
			globalDt = new DataTable();
			globalDt.Columns.Add("Name", typeof(string));
			globalDt.Columns.Add("Num", typeof(int));
			globalDt.Columns.Add("Sum", typeof(int));

			// 加载CSV数据
			LoadCsvData();

			// 设置表格样式
			dataGridView1.Font = new Font("微软雅黑", 10);
			dataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

			// 程序打开时初始化标签
			UpdateLabels();

			// 加载时触发文本框空状态的显示逻辑（显示所有项）
			textBox1_TextChanged(this, EventArgs.Empty);
		}


		// 3. 数据加载相关方法（读取CSV）
		private void LoadCsvData(string csvPath = null)
		{
			// 设置默认路径为当前程序目录下的inname.csv
			if (string.IsNullOrEmpty(csvPath))
			{
				csvPath = Path.Combine(Application.StartupPath, "inname.csv");
			}
			try
			{
				if (!File.Exists(csvPath))
				{
					MessageBox.Show($"未找到文件：{csvPath}");
					CSV = new CSVIN[0];
					return;
				}

				string[] allLines = File.ReadAllLines(csvPath, Encoding.Default);
				// 用列表收集有效行，替代固定长度数组
				List<CSVIN> csvList = new List<CSVIN>();

				foreach (string line in allLines)
				{
					string trimmedLine = line.Trim();
					if (string.IsNullOrEmpty(trimmedLine))
					{
						// 空行跳过（不再添加到数据中）
						continue;
					}

					string[] columns = trimmedLine.Split(',');

					// 检查首列是否为负数（注释行）
					if (columns.Length >= 1 && int.TryParse(columns[0], out int firstCol) && firstCol < 0)
					{
						// 注释行跳过
						continue;
					}

					CSVIN item = new CSVIN();

					// 序号（默认0）
					if (columns.Length >= 1 && int.TryParse(columns[0], out int num))
						item.num = num;
					else
						item.num = 0;

					// 名称（默认空）
					item.name = columns.Length >= 2 ? columns[1] : "";

					// 文本（默认空）
					item.nameText = columns.Length >= 3 ? columns[2] : "";

					// 累加器（默认0）
					if (columns.Length >= 4 && int.TryParse(columns[3], out int sum))
						item.sum = sum;
					else
						item.sum = 0;

					// 生成可能的名称组合
					item.PossibleName = GeneratePossibleNames(item.name);

					// 添加到有效行列表
					csvList.Add(item);
				}

				// 转换为数组
				CSV = csvList.ToArray();
			}
			catch (Exception ex)
			{
				MessageBox.Show($"读取CSV失败：{ex.Message}");
				CSV = new CSVIN[0];
			}
		}


		// 4. 表格相关事件（选中行变化）
		private void DataGridView1_SelectionChanged(object sender, EventArgs e)
		{
			if (dataGridView1.SelectedRows.Count > 0)
			{
				// 获取选中行的Num值
				currentSelectedNum = (int)dataGridView1.SelectedRows[0].Cells["Num"].Value;
			}
			else
			{
				// 未选中行时清空选中状态
				currentSelectedNum = null;
			}

			// 统一调用UpdateLabels更新标签
			UpdateLabels();
		}


		// 5. 文本框事件（输入变化时处理）
		private void textBox1_TextChanged(object sender, EventArgs e)
		{
			textBox1.TextChanged -= textBox1_TextChanged;
			try
			{
				string formattedText = FormatInput(textBox1.Text);
				textBox1.Text = formattedText;

				List<CSVIN> matchedCsvList = new List<CSVIN>();
				if (CSV != null)
				{
					if (string.IsNullOrEmpty(formattedText))
					{
						// 为空时显示所有项目，按num排序
						matchedCsvList.AddRange(CSV);
					}
					else if (IsAllDigits(formattedText))
					{
						// 全数字：匹配num以该数字开头的项
						foreach (var csvItem in CSV)
						{
							if (csvItem.num.ToString().StartsWith(formattedText))
							{
								matchedCsvList.Add(csvItem);
							}
						}
					}
					else
					{
						// 全字母：按原规则匹配PossibleName
						foreach (var csvItem in CSV)
						{
							if (csvItem.PossibleName != null && csvItem.PossibleName.Any(p =>
								string.Equals(p, formattedText, StringComparison.OrdinalIgnoreCase)))
							{
								matchedCsvList.Add(csvItem);
							}
						}
					}
				}

				// 排序逻辑：数字按num大小，字母按原规则，空按num
				List<CSVIN> sortedCsvList;
				if (string.IsNullOrEmpty(formattedText))
				{
					sortedCsvList = matchedCsvList.OrderBy(item => item.num).ToList();
				}
				else if (IsAllDigits(formattedText))
				{
					// 数字匹配结果按num从小到大排序
					sortedCsvList = matchedCsvList.OrderBy(item => item.num).ToList();
				}
				else
				{
					// 字母匹配结果按原排序规则
					sortedCsvList = SortMatchedCsv(matchedCsvList, formattedText);
				}

				RefreshDataGridView(sortedCsvList);
			}
			finally
			{
				textBox1.TextChanged += textBox1_TextChanged;
				textBox1.SelectionStart = textBox1.Text.Length;
			}
		}


		// 6. 按钮、标签事件（批量按钮和功能按钮）
		private void Button_Click(object sender, EventArgs e)
		{
			if (sender is Button btn)
			{
				textBox1.Text += btn.Text;
			}
		}
		private void Label_Click(object sender, EventArgs e)
		{
			if (sender is Label currentLabel)
			{
				// 将textbox2的文本设置为textbox2的文本 + 当前标签的文本
				textBox2.Text = textBox2.Text + currentLabel.Text;
			}
		}

		private void button1_Click(object sender, EventArgs e)
		{
			// 预留按钮1逻辑
		}

		private void button37_Click(object sender, EventArgs e)
		{
			textBox1.Text = ""; // 清空文本框
		}

		private void button38_Click(object sender, EventArgs e)
		{
			if (textBox1.Text.Length > 0)
			{
				textBox1.Text = textBox1.Text.Substring(0, textBox1.Text.Length - 1); // 删除末尾字符
			}
		}


		// 7. 核心业务方法（表格刷新）
		private void RefreshDataGridView(List<CSVIN> sortedCsvList)
		{
			globalDt.Clear(); // 清空现有数据

			foreach (var csv in sortedCsvList)
			{
				globalDt.Rows.Add(
					csv.nameText,  // Name列（空字符串默认）
					csv.num,       // Num列（0默认）
					csv.sum        // Sum列（0默认）
				);
			}

			// 绑定并设置列宽
			dataGridView1.DataSource = null;
			dataGridView1.DataSource = globalDt;
			dataGridView1.Columns["Name"].Width = 90;
			dataGridView1.Columns["Num"].Width = 60;
			dataGridView1.Columns["Sum"].Width = 70;
		}


		// 8. 核心业务方法（排序匹配数据）
		private List<CSVIN> SortMatchedCsv(List<CSVIN> matchedList, string searchText)
		{
			if (matchedList.Count == 0 || string.IsNullOrEmpty(searchText))
				return matchedList;

			var sortedWithKeys = matchedList.Select(csv => new
			{
				CsvItem = csv,
				SortKey = GenerateSortKey(csv.name, searchText)
			}).ToList();

			sortedWithKeys.Sort((a, b) =>
			{
				int minLen = Math.Min(a.SortKey.Length, b.SortKey.Length);
				for (int i = 0; i < minLen; i++)
				{
					if (a.SortKey[i] != b.SortKey[i])
						return a.SortKey[i].CompareTo(b.SortKey[i]);
				}
				if (a.SortKey.Length != b.SortKey.Length)
					return a.SortKey.Length.CompareTo(b.SortKey.Length);
				return a.CsvItem.name.CompareTo(b.CsvItem.name);
			});

			return sortedWithKeys.Select(item => item.CsvItem).ToList();
		}

		private int[] GenerateSortKey(string name, string searchText)
		{
			if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(searchText))
				return new int[0];

			List<int> key = new List<int>();
			int lastIndex = -1;

			foreach (char c in searchText)
			{
				int index = name.IndexOf(char.ToUpper(c), lastIndex + 1);
				key.Add(index == -1 ? int.MaxValue : index);
				lastIndex = index == -1 ? lastIndex : index;
			}

			return key.ToArray();
		}
		
		// 辅助方法：判断字符串是否全部由数字组成
		private bool IsAllDigits(string input)
		{
			return !string.IsNullOrEmpty(input) && input.All(char.IsDigit);
		}

		// 9. 辅助方法（输入格式化）
		private string FormatInput(string input)
		{
			if (string.IsNullOrEmpty(input))
				return "";

			StringBuilder sb = new StringBuilder();
			bool isFirstChar = true;
			bool firstIsLetter = false;
			bool firstIsDigit = false;

			foreach (char c in input)
			{
				// 过滤非ASCII和非字母数字
				if ((c < 32 || c > 126) || (!char.IsLetterOrDigit(c)))
					continue;

				char upperC = char.ToUpper(c);

				if (isFirstChar)
				{
					isFirstChar = false;
					firstIsLetter = char.IsLetter(upperC);
					firstIsDigit = char.IsDigit(upperC);
					sb.Append(upperC);
				}
				else
				{
					if ((firstIsLetter && char.IsDigit(upperC)) || (firstIsDigit && char.IsLetter(upperC)))
						continue;

					sb.Append(upperC);
				}
			}

			return sb.ToString();
		}


		// 10. 辅助方法（生成PossibleName相关）
		private string[] GeneratePossibleNames(string name)
		{
			if (string.IsNullOrEmpty(name))
				return new string[0];

			List<string> groups = SplitByUpperCase(name);
			List<List<string>> groupPrefixes = new List<List<string>>();

			foreach (var group in groups)
			{
				List<string> prefixes = new List<string>();
				for (int i = 1; i <= group.Length; i++)
				{
					prefixes.Add(group.Substring(0, i));
				}
				groupPrefixes.Add(prefixes);
			}

			List<string> combinations = new List<string>();
			CalculateCombinations(groupPrefixes, 0, "", false, combinations);

			return combinations.ToArray();
		}

		private List<string> SplitByUpperCase(string input)
		{
			List<string> groups = new List<string>();
			if (string.IsNullOrEmpty(input))
				return groups;

			int startIndex = 0;
			for (int i = 1; i < input.Length; i++)
			{
				if (char.IsUpper(input[i]))
				{
					groups.Add(input.Substring(startIndex, i - startIndex));
					startIndex = i;
				}
			}
			groups.Add(input.Substring(startIndex));
			return groups;
		}

		private void CalculateCombinations(List<List<string>> prefixGroups, int groupIndex, string currentCombination, bool isSkipping, List<string> result)
		{
			if (groupIndex == prefixGroups.Count)
			{
				result.Add(currentCombination);
				return;
			}

			if (groupIndex == 0)
			{
				foreach (var prefix in prefixGroups[groupIndex])
				{
					CalculateCombinations(prefixGroups, groupIndex + 1, currentCombination + prefix, false, result);
				}
			}
			else
			{
				if (isSkipping)
				{
					CalculateCombinations(prefixGroups, groupIndex + 1, currentCombination, true, result);
				}
				else
				{
					foreach (var prefix in prefixGroups[groupIndex])
					{
						CalculateCombinations(prefixGroups, groupIndex + 1, currentCombination + prefix, false, result);
					}
					CalculateCombinations(prefixGroups, groupIndex + 1, currentCombination, true, result);
				}
			}
		}

		private void button39_Click(object sender, EventArgs e)
		{
			// 下一项：选中表格中当前行的下一行，若已是最后一行则不变
			if (dataGridView1.Rows.Count == 0) return; // 表格无数据时不操作

			int currentIndex = -1;
			// 获取当前选中行的索引
			if (dataGridView1.SelectedRows.Count > 0)
			{
				currentIndex = dataGridView1.SelectedRows[0].Index;
			}

			// 计算目标索引：如果当前是最后一行则保持不变，否则+1
			int targetIndex = currentIndex == -1 ? 0 : // 无选中行时默认选中第一行
							  currentIndex == dataGridView1.Rows.Count - 1 ? currentIndex : currentIndex + 1;

			// 执行选中操作
			dataGridView1.ClearSelection();
			dataGridView1.Rows[targetIndex].Selected = true;
			// 滚动到选中行，确保可见
			dataGridView1.FirstDisplayedScrollingRowIndex = targetIndex;
		}

		private void button40_Click(object sender, EventArgs e)
		{
			// 上一项：选中表格中当前行的上一行，若已是第一行则不变
			if (dataGridView1.Rows.Count == 0) return; // 表格无数据时不操作

			int currentIndex = -1;
			// 获取当前选中行的索引
			if (dataGridView1.SelectedRows.Count > 0)
			{
				currentIndex = dataGridView1.SelectedRows[0].Index;
			}

			// 计算目标索引：如果当前是第一行则保持不变，否则-1；无选中行时默认选中最后一行
			int targetIndex = currentIndex == -1 ? dataGridView1.Rows.Count - 1 : // 无选中行时默认选中最后一行
							  currentIndex == 0 ? 0 : currentIndex - 1;

			// 执行选中操作
			dataGridView1.ClearSelection();
			dataGridView1.Rows[targetIndex].Selected = true;
			// 滚动到选中行，确保可见
			dataGridView1.FirstDisplayedScrollingRowIndex = targetIndex;
		}
		private void UpdateLabels()
		{
			if (currentSelectedNum.HasValue)
			{
				var selectedItem = CSV.FirstOrDefault(item => item.num == currentSelectedNum);
				label1.Text = selectedItem.nameText;
				label2.Text = selectedItem.num.ToString();
				label3.Text = $"sum={selectedItem.sum}";
				if(AutoReadSum)
				{
					textBox2.Text = selectedItem.sum.ToString();
				}
				else
				{
					
				}
			}
			else
			{
				label1.Text = "";
				label2.Text = "";
				label3.Text = "";
			}
		}

		private void label4_Click(object sender, EventArgs e)
		{
			Clipboard.SetText(label1.Text);
		}

		private void label5_Click(object sender, EventArgs e)
		{
			try
			{
				// 1. 将label1的文本复制到剪贴板
				Clipboard.SetText(label1.Text);

				// 2. 模拟按Alt+Tab
				SimulateAltTab(); Thread.Sleep(30);

				// 3. 模拟按Ctrl+V
				SimulateCtrlV(); Thread.Sleep(30);

				// 4. 再次模拟按Alt+Tab
				SimulateAltTab();
			}
			catch (Exception ex)
			{
				MessageBox.Show("操作失败: " + ex.Message);
			}
		}
		// 模拟Alt+Tab组合键
		private void SimulateAltTab()
		{
			// 按下Alt键
			keybd_event(VK_MENU, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
			Thread.Sleep(10); // 短暂延迟确保按键被识别

			// 按下Tab键
			keybd_event(VK_TAB, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
			Thread.Sleep(10);

			// 释放Tab键
			keybd_event(VK_TAB, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
			Thread.Sleep(10);

			// 释放Alt键
			keybd_event(VK_MENU, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
		}

		// 模拟Ctrl+V组合键
		private void SimulateCtrlV()
		{
			// 按下Ctrl键
			keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
			Thread.Sleep(10);

			// 按下V键
			keybd_event(VK_V, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
			Thread.Sleep(10);

			// 释放V键
			keybd_event(VK_V, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
			Thread.Sleep(10);

			// 释放Ctrl键
			keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
		}

		private void label6_Click(object sender, EventArgs e)
		{
			SaveFileDialog saveFileDialog = new SaveFileDialog();
			saveFileDialog.Filter = "CSV文件 (*.csv)|*.csv";
			saveFileDialog.Title = "保存CSV文件";
			saveFileDialog.DefaultExt = "csv";

			if (saveFileDialog.ShowDialog() == DialogResult.OK)
			{
				try
				{
					List<string> lines = new List<string>();
					foreach (var item in CSV)
					{
						// 按格式拼接行：num,name,nameText,sum
						string line = $"{item.num},{item.name},{item.nameText},{item.sum}";
						lines.Add(line);
					}

					// 使用ANSI编码保存
					File.WriteAllLines(saveFileDialog.FileName, lines, Encoding.Default);
					MessageBox.Show("保存成功！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
				}
				catch (Exception ex)
				{
					MessageBox.Show($"保存失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
				}
			}
		}

		private void label7_Click(object sender, EventArgs e)
		{
			OpenFileDialog openFileDialog = new OpenFileDialog();
			openFileDialog.Filter = "CSV文件 (*.csv)|*.csv";
			openFileDialog.Title = "打开CSV文件";

			if (openFileDialog.ShowDialog() == DialogResult.OK)
			{
				try
				{
					// 加载选中的CSV文件
					LoadCsvData(openFileDialog.FileName);

					// 刷新表格
					textBox1_TextChanged(this, EventArgs.Empty);

					// 刷新标签
					UpdateLabels();

					MessageBox.Show("加载成功！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
				}
				catch (Exception ex)
				{
					MessageBox.Show($"加载失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
				}
			}
		}

		private void label8_Click(object sender, EventArgs e)
		{
			// 切换OnTop状态
			OnTop = !OnTop;

			// 设置窗口置顶属性
			this.TopMost = OnTop;

			// 修改label文本
			label8.Text = OnTop ? "TOP=1" : "TOP=0";

			// 确保窗口能真正显示在最顶层（高于任务栏）
			if (OnTop)
			{
				// 强制窗口刷新并置于顶层
				this.BringToFront();
				this.Refresh();
			}
		}

		private void checkBox1_CheckedChanged(object sender, EventArgs e)
		{
			AutoReadSum = !AutoReadSum;
		}

		private void textBox2_TextChanged(object sender, EventArgs e)
		{
			// 避免递归触发
			textBox2.TextChanged -= textBox2_TextChanged;
			try
			{
				string currentText = textBox2.Text;
				// 只有文本变长时才检查（处理输入场景）
				if (currentText.Length > _lastTextBox2Text.Length)
				{
					int newCharIndex = currentText.Length - 1;
					char newChar = currentText[newCharIndex];

					// 检查第一个或第二个字符
					if (newCharIndex < 2)
					{
						// 允许的字符：0-9、+、-、*、/、=
						string allowedChars = "0123456789+-*/=";
						if (!allowedChars.Contains(newChar))
						{
							// 移除不允许的字符
							currentText = currentText.Remove(newCharIndex, 1);
						}
					}
					// 检查第三个及以后的字符
					else
					{
						// 只允许数字
						if (!char.IsDigit(newChar))
						{
							// 移除不允许的字符
							currentText = currentText.Remove(newCharIndex, 1);
						}
					}

					textBox2.Text = currentText;
					// 保持光标在末尾
					textBox2.SelectionStart = currentText.Length;
				}
				_lastTextBox2Text = textBox2.Text;
			}
			finally
			{
				textBox2.TextChanged += textBox2_TextChanged;
			}
		}

		private void TextBox2_KeyPress(object sender, KeyPressEventArgs e)
		{
			if (e.KeyChar == (char)Keys.Enter)
			{
				e.Handled = true; // 防止系统提示音
				button41_Click(sender, e);
			}
		}
		private void button41_Click(object sender, EventArgs e)
		{
			// 保存当前选中的Num（用于刷新后恢复）
			int? selectedNum = currentSelectedNum;

			// 检查是否有选中项
			if (!selectedNum.HasValue) return;

			string input = textBox2.Text.Trim();
			if (string.IsNullOrEmpty(input)) return;

			// 找到当前选中的项
			int index = Array.FindIndex(CSV, item => item.num == selectedNum.Value);
			if (index < 0) return;

			int originalSum = CSV[index].sum;
			int newSum = originalSum; // 默认保持原始值

			try
			{
				if (input[0] != '=')
				{
					// 直接赋值（确保是数字）
					if (int.TryParse(input, out int num))
					{
						newSum = num;
					}
				}
				else
				{
					// 处理运算表达式（=运算符数字）
					if (input.Length < 3) return; // 至少需要=+1这样的格式

					char op = input[1];
					if (!"+-*/".Contains(op)) return;

					if (!int.TryParse(input.Substring(2), out int value)) return;

					// 执行运算
					switch (op)
					{
						case '+':
							checked { newSum = originalSum + value; }
							break;
						case '-':
							checked { newSum = originalSum - value; }
							break;
						case '*':
							checked { newSum = originalSum * value; }
							break;
						case '/':
							if (value == 0) return; // 除以0，保持原值
							checked { newSum = originalSum / value; }
							break;
					}
				}

				// 更新sum值
				CSV[index].sum = newSum;
				UpdateLabels(); // 刷新显示
								// 刷新表格数据
				textBox1_TextChanged(this, EventArgs.Empty);

				// 恢复选中状态
				RestoreSelectedRow(selectedNum.Value);
			}
			catch
			{
				// 溢出等错误，保持原始值
				return;
			}
		}

		private void button42_Click(object sender, EventArgs e)
		{
			// 保存当前选中的Num（用于刷新后恢复）
			int? selectedNum = currentSelectedNum;

			if (CSV == null || CSV.Length == 0) return;

			string input = textBox2.Text.Trim();
			if (string.IsNullOrEmpty(input)) return;

			try
			{
				// 遍历所有CSV项进行更新
				for (int i = 0; i < CSV.Length; i++)
				{
					int originalSum = CSV[i].sum;
					int newSum = originalSum;

					if (input[0] != '=')
					{
						if (int.TryParse(input, out int num))
						{
							newSum = num;
						}
					}
					else
					{
						if (input.Length < 3) continue;

						char op = input[1];
						if (!"+-*/".Contains(op)) continue;

						if (!int.TryParse(input.Substring(2), out int value)) continue;

						switch (op)
						{
							case '+':
								checked { newSum = originalSum + value; }
								break;
							case '-':
								checked { newSum = originalSum - value; }
								break;
							case '*':
								checked { newSum = originalSum * value; }
								break;
							case '/':
								if (value == 0) continue;
								checked { newSum = originalSum / value; }
								break;
						}
					}

					CSV[i].sum = newSum;
				}

				// 刷新表格和标签
				UpdateLabels();
				// 重新加载表格数据
				textBox1_TextChanged(this, EventArgs.Empty);

				// 恢复选中状态（如果之前有选中项）
				if (selectedNum.HasValue)
				{
					RestoreSelectedRow(selectedNum.Value);
				}
			}
			catch
			{
				// 出错时不修改（保持原始值）
				return;
			}
		}

		// 辅助方法：恢复表格中指定Num的行选中状态
		private void RestoreSelectedRow(int targetNum)
		{
			// 遍历表格行，找到Num匹配的行并选中
			foreach (DataGridViewRow row in dataGridView1.Rows)
			{
				if (row.Cells["Num"].Value != null && (int)row.Cells["Num"].Value == targetNum)
				{
					dataGridView1.ClearSelection();
					row.Selected = true;
					// 滚动到选中行（可选）
					dataGridView1.FirstDisplayedScrollingRowIndex = row.Index;
					break;
				}
			}
		}

		// button43_Click：对textbox2中的值加1
		private void button43_Click(object sender, EventArgs e)
		{
			UpdateTextBox2Value(1);
		}

		private void button44_Click(object sender, EventArgs e)
		{
			this.textBox2.Text = "";
		}

		// 辅助方法：更新textbox2的值（加1或减1）
		private void UpdateTextBox2Value(int delta)
		{
			string input = textBox2.Text.Trim();
			if (string.IsNullOrEmpty(input)) return;

			try
			{
				if (input[0] != '=')
				{
					// 纯数字情况
					if (int.TryParse(input, out int num))
					{
						textBox2.Text = (num + delta).ToString();
					}
				}
				else
				{
					// 表达式情况（=运算符数字）
					if (input.Length < 3) return;

					char op = input[1];
					if (!"+-*/".Contains(op)) return;

					if (int.TryParse(input.Substring(2), out int value))
					{
						// 只修改数字部分
						textBox2.Text = $"{input[0]}{op}{value + delta}";
					}
				}
			}
			catch
			{
				// 无效值时不做处理
			}
		}

		private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
		{
			Process.Start("https://github.com/iqonli/ZhangWei");
		}
	}
}