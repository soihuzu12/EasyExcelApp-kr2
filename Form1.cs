using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using OfficeOpenXml;

namespace EasyExcelApp
{
    public partial class Form1 : Form
    {
        private List<ExcelFunctionInfo> functionList = new List<ExcelFunctionInfo>();
        private List<Button> functionButtons = new List<Button>();
        private Panel buttonScrollPanel;

        public Form1()
        {
            InitializeComponent();
            this.Load += Form1_Load;
            txtSearch.TextChanged += TxtSearch_TextChanged;

            // 버튼 클릭 이벤트 연결
            btnExportExcel.Click += BtnExportExcel_Click;
            btnImportExcel.Click += BtnImportExcel_Click;

            // 💡 헷갈리던 라이선스 코드는 Program.cs로 이동하여 여기선 말끔히 제외되었습니다.
        }

        public class ExcelFunctionInfo
        {
            public string ExcelName { get; set; }
            public string KoreanName { get; set; }
            public string Keywords { get; set; }
            public List<string> GuideSteps { get; set; }
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            // 화면 레이아웃 사이즈 고정
            this.Width = 615;
            this.Height = 800;
            this.FormBorderStyle = FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;

            txtSearch.Location = new Point(10, 15);
            txtSearch.Size = new Size(575, 25);

            // 버튼 전용 스크롤 방(Panel) 생성
            buttonScrollPanel = new Panel();
            buttonScrollPanel.Location = new Point(10, 50);
            buttonScrollPanel.Size = new Size(580, 320);
            buttonScrollPanel.AutoScroll = true;
            buttonScrollPanel.BorderStyle = BorderStyle.FixedSingle;
            this.Controls.Add(buttonScrollPanel);

            // 메모장 파일 로드
            string filePath = "ExcelFunctions.txt";

            if (File.Exists(filePath))
            {
                string[] lines = File.ReadAllLines(filePath);
                foreach (string line in lines)
                {
                    if (string.IsNullOrWhiteSpace(line)) continue;

                    string[] parts = line.Split('|');
                    if (parts.Length >= 3)
                    {
                        var info = new ExcelFunctionInfo
                        {
                            ExcelName = parts[0].Trim(),
                            KoreanName = parts[1].Trim(),
                            Keywords = parts[2].Trim(),
                            GuideSteps = new List<string>()
                        };

                        if (parts.Length >= 4)
                        {
                            string[] steps = parts[3].Split('^');
                            foreach (string step in steps)
                            {
                                info.GuideSteps.Add(step.Trim().Replace("\\n", Environment.NewLine));
                            }
                        }
                        else
                        {
                            info.GuideSteps.Add("계산할 칸들을 마우스로 드래그하여 선택해 주세요.");
                        }

                        functionList.Add(info);
                    }
                }
            }

            // 스크롤 패널 내부에 함수 버튼 배치
            int startLeft = 10;
            int startTop = 10;
            int buttonWidth = 105;
            int buttonHeight = 40;
            int padding = 6;

            for (int i = 0; i < functionList.Count; i++)
            {
                var func = functionList[i];
                Button btn = new Button();
                btn.Text = func.KoreanName;
                btn.Tag = func;
                btn.Size = new Size(buttonWidth, buttonHeight);

                int row = i / 5;
                int col = i % 5;

                int left = startLeft + (col * (buttonWidth + padding));
                int top = startTop + (row * (buttonHeight + padding));

                btn.Location = new Point(left, top);
                btn.Click += ExcelButton_Click;

                buttonScrollPanel.Controls.Add(btn);
                functionButtons.Add(btn);
            }

            // 표 위치 및 크기 고정
            dataGridView1.Location = new Point(10, 395);
            dataGridView1.Size = new Size(575, 240);

            btnImportExcel.Location = new Point(10, 650);
            btnImportExcel.Size = new Size(280, 45);
            btnImportExcel.Text = "엑셀 파일 불러오기 📂";

            btnExportExcel.Location = new Point(305, 650);
            btnExportExcel.Size = new Size(280, 45);
            btnExportExcel.Text = "엑셀 파일로 저장하기 💾";

            // 초기 샘플 데이터 세팅
            dataGridView1.ColumnCount = 3;
            dataGridView1.Columns[0].Name = "A";
            dataGridView1.Columns[1].Name = "B";
            dataGridView1.Columns[2].Name = "C";
            dataGridView1.Rows.Clear();
            dataGridView1.Rows.Add("10", "100", "5");
            dataGridView1.Rows.Add("20", "200", "10");
            dataGridView1.Rows.Add("30", "300", "15");
            dataGridView1.Rows.Add("", "", "");
            dataGridView1.Rows.Add("", "", "");
        }

        // 📂 컴퓨터에 있는 엑셀 파일을 읽어와 표에 뿌려주는 코드
        private void BtnImportExcel_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Filter = "Excel Files (*.xlsx)|*.xlsx";

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    FileInfo fileInfo = new FileInfo(openFileDialog.FileName);

                    using (ExcelPackage package = new ExcelPackage(fileInfo))
                    {
                        ExcelWorksheet worksheet = package.Workbook.Worksheets[0];

                        int totalRows = worksheet.Dimension?.End.Row ?? 0;
                        int totalCols = worksheet.Dimension?.End.Column ?? 0;

                        if (totalRows == 0 || totalCols == 0)
                        {
                            MessageBox.Show("엑셀 파일에 데이터가 없습니다!", "안내", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }

                        dataGridView1.Rows.Clear();
                        dataGridView1.ColumnCount = totalCols;

                        for (int col = 0; col < totalCols; col++)
                        {
                            dataGridView1.Columns[col].Name = Convert.ToChar(65 + col).ToString();
                        }

                        for (int row = 1; row <= totalRows; row++)
                        {
                            string[] rowData = new string[totalCols];
                            for (int col = 1; col <= totalCols; col++)
                            {
                                var cell = worksheet.Cells[row, col];
                                if (!string.IsNullOrEmpty(cell.Formula))
                                {
                                    rowData[col - 1] = "=" + cell.Formula;
                                }
                                else
                                {
                                    rowData[col - 1] = cell.Value?.ToString() ?? "";
                                }
                            }
                            dataGridView1.Rows.Add(rowData);
                        }

                        dataGridView1.Rows.Add(new string[totalCols]);
                        dataGridView1.Rows.Add(new string[totalCols]);

                        MessageBox.Show("엑셀 데이터를 성공적으로 불러왔습니다!\n이제 마우스로 칸을 드래그해서 함수 버튼을 눌러보세요.", "불러오기 완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"엑셀 파일을 불러오는 중 에러가 발생했습니다:\n{ex.Message}", "에러", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // 함수 버튼 클릭 시 작동하는 가이드 로직
        private void ExcelButton_Click(object sender, EventArgs e)
        {
            Button clickedButton = (Button)sender;
            ExcelFunctionInfo funcInfo = (ExcelFunctionInfo)clickedButton.Tag;

            string finalFormulaCells = "";

            for (int i = 0; i < funcInfo.GuideSteps.Count; i++)
            {
                string msg = $"[안내] {funcInfo.KoreanName} ({funcInfo.ExcelName}) 기능\n\n" +
                             $"{funcInfo.GuideSteps[i]}\n\n" +
                             $"👉 칸을 마우스로 선택(클릭 또는 드래그)한 뒤 [확인]을 눌러주세요.";

                MessageBox.Show(msg, $"{i + 1}단계 안내", MessageBoxButtons.OK, MessageBoxIcon.Information);

                var selectedCells = dataGridView1.SelectedCells;
                if (selectedCells.Count == 0)
                {
                    MessageBox.Show("선택된 칸이 없습니다. 처음부터 다시 시도해 주세요.");
                    return;
                }

                int minRow = int.MaxValue;
                int maxRow = int.MinValue;
                int currentColumn = selectedCells[0].ColumnIndex;

                foreach (DataGridViewCell cell in selectedCells)
                {
                    if (cell.RowIndex < minRow) minRow = cell.RowIndex;
                    if (cell.RowIndex > maxRow) maxRow = cell.RowIndex;
                }

                string columnName = dataGridView1.Columns[currentColumn].Name;
                string currentSelection = "";

                if (minRow == maxRow)
                {
                    currentSelection = $"{columnName}{minRow + 1}";
                }
                else
                {
                    currentSelection = $"{columnName}{minRow + 1}:{columnName}{maxRow + 1}";
                }

                if (i == 0)
                    finalFormulaCells = currentSelection;
                else
                    finalFormulaCells += $", {currentSelection}";
            }

            string excelFormula = $"={funcInfo.ExcelName}({finalFormulaCells})";

            var selectedList = dataGridView1.SelectedCells;
            int deepestRow = 0;
            int targetCol = 0;
            foreach (DataGridViewCell cell in selectedList)
            {
                if (cell.RowIndex > deepestRow) deepestRow = cell.RowIndex;
                targetCol = cell.ColumnIndex;
            }

            int targetRow = deepestRow + 1;
            if (targetRow < dataGridView1.RowCount)
            {
                dataGridView1.Rows[targetRow].Cells[targetCol].Value = excelFormula;
                MessageBox.Show($"엑셀 수식이 입력되었습니다.\n\n입력된 수식: {excelFormula}", "수식 완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        // 💾 데이터 저장 기능
        private void BtnExportExcel_Click(object sender, EventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "Excel Files (*.xlsx)|*.xlsx";
            saveFileDialog.FileName = "내스마트엑셀결과.xlsx";

            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    using (ExcelPackage package = new ExcelPackage())
                    {
                        ExcelWorksheet worksheet = package.Workbook.Worksheets.Add("Sheet1");

                        for (int row = 0; row < dataGridView1.Rows.Count; row++)
                        {
                            for (int col = 0; col < dataGridView1.Columns.Count; col++)
                            {
                                var cellValue = dataGridView1.Rows[row].Cells[col].Value?.ToString();

                                if (!string.IsNullOrEmpty(cellValue))
                                {
                                    if (cellValue.StartsWith("="))
                                    {
                                        worksheet.Cells[row + 1, col + 1].Formula = cellValue.Substring(1);
                                    }
                                    else
                                    {
                                        if (double.TryParse(cellValue, out double numericValue))
                                        {
                                            worksheet.Cells[row + 1, col + 1].Value = numericValue;
                                        }
                                        else
                                        {
                                            worksheet.Cells[row + 1, col + 1].Value = cellValue;
                                        }
                                    }
                                }
                            }
                        }

                        FileInfo fileInfo = new FileInfo(saveFileDialog.FileName);
                        package.SaveAs(fileInfo);
                    }

                    MessageBox.Show("엑셀 파일이 성공적으로 저장되었습니다.", "저장 완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"엑셀 저장 중 에러가 발생했습니다: {ex.Message}", "에러", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // 실시간 검색 로직
        private void TxtSearch_TextChanged(object sender, EventArgs e)
        {
            string searchText = txtSearch.Text.Trim().ToLower();

            if (string.IsNullOrEmpty(searchText) || searchText == "검색 (예: 더하기, 평균)")
            {
                foreach (var btn in functionButtons) btn.Visible = true;
                return;
            }

            foreach (var btn in functionButtons)
            {
                var funcInfo = (ExcelFunctionInfo)btn.Tag;
                if (funcInfo.Keywords.Contains(searchText) || funcInfo.KoreanName.Contains(searchText) || funcInfo.ExcelName.ToLower().Contains(searchText))
                {
                    btn.Visible = true;
                }
                else
                {
                    btn.Visible = false;
                }
            }
        }
    }
}