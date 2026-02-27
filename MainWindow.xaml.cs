using ClosedXML.Excel;
using Microsoft.Win32;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;

namespace EnDataGenerator
{
    public partial class MainWindow : Window
    {

        public class SentenceItem : INotifyPropertyChanged
        {
            public int Index { get; set; }
            public string Korean { get; set; } = "";
            public string English { get; set; } = "";

            public event PropertyChangedEventHandler PropertyChanged;
            protected void OnPropertyChanged([CallerMemberName] string name = null)
            {
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
            }
        }
        public ObservableCollection<SentenceItem> Sentences { get; set; } = new();

        public MainWindow()
        {
            InitializeComponent();
            this.DataContext = this;
            LoadEmptyData();
        }

        private void LoadEmptyData()
        {
            Sentences.Clear();
            for (int i = 1; i <= 10; i++)
                Sentences.Add(new SentenceItem { Index = i });
        }

        private void btnReset_Click(object sender, RoutedEventArgs e)
        {
            if (MessageBox.Show("입력 내용을 초기화할까요?", "알림", MessageBoxButton.YesNo) == MessageBoxResult.Yes)
                LoadEmptyData();
        }

        private void btnSave_Click(object sender, RoutedEventArgs e)
        {
            SaveFileDialog saveDialog = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = "MyEnglish_01.xlsx" // 초기 제안 파일명
            };

            if (saveDialog.ShowDialog() == true)
            {
                try
                {
                    using (var workbook = new XLWorkbook())
                    {

                        var worksheet = workbook.Worksheets.Add("Sheet1");
                        worksheet.Cell("E1").Value = "학습목표";
                        worksheet.Cell("F1").Value = txtGoal.Text;
                        // 헤더 작성
                        worksheet.Cell(1, 1).Value = "번호";
                        worksheet.Cell(1, 2).Value = "한글";
                        worksheet.Cell(1, 3).Value = "영어";

                        // 데이터 작성
                        for (int i = 0; i < Sentences.Count; i++)
                        {
                            worksheet.Cell(i + 2, 1).Value = Sentences[i].Index;
                            worksheet.Cell(i + 2, 2).Value = Sentences[i].Korean;
                            worksheet.Cell(i + 2, 3).Value = Sentences[i].English;
                        }
                        
                        // 서식 살짝 추가
                        worksheet.Range("A1:C1").Style.Font.Bold = true;
                        worksheet.Columns().AdjustToContents();

                        workbook.SaveAs(saveDialog.FileName);
                    }
                    MessageBox.Show("엑셀 파일이 성공적으로 생성되었습니다!");
                }
                catch (System.Exception ex)
                {
                    MessageBox.Show($"저장 오류: {ex.Message}");
                }
            }
        }
    }
}