using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocxGeneratorApp
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }



        private void GenerateBtn_Click(object sender, RoutedEventArgs e)
        {
            string templatePath = "Письмо.docx";
            string outputPath = $"Отчет_{DateTime.Now:yyyyMMdd_HHmmss}.docx";

            if (!File.Exists(templatePath))
            {
                MessageBox.Show($"Файл шаблона {templatePath} не найден!", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }


            //Список 
            var replacements = new Dictionary<string, string>
            {
                { "{ДОЛЖНОСТЬ}", tbDOLJ.Text }, 
                { "{ФИО}", tbFIO.Text },
                { "{ДАТА}", tbDATA.Text },
                { "{ТЕМА}", tbTEMA.Text },
                { "{ОБРАЩЕНИЕ}", tbOBR.Text },
                { "{ДОЛЖНОСТЬОТПРАВИТЕЛЯ}", tbDOLJOT.Text },
                { "{ФИООТПРАВИТЕЛЯ}", tbFIOOT.Text },
                { "{ГОД}", tbGOD.Text }
            };



            try
            {
                File.Copy(templatePath, outputPath, true);

                using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(outputPath, true))
                {
                    ReplaceInPart(wordDoc.MainDocumentPart!, replacements);

                    foreach (var headerPart in wordDoc.MainDocumentPart.HeaderParts)
                    {
                        ReplaceInPart(headerPart, replacements);
                    }

                    foreach (var footerPart in wordDoc.MainDocumentPart.FooterParts)
                    {
                        ReplaceInPart(footerPart, replacements);
                    }

                    wordDoc.MainDocumentPart.Document.Save();
                }

                MessageBox.Show($"Документ успешно сгенерирован!\nФайл: {outputPath}", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Произошла ошибка: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(outputPath) { UseShellExecute = true });
        }



        private void ReplaceInPart(OpenXmlPart part, Dictionary<string, string> replacements)
        {
            if (part == null) return;

            string content;
            using (var sr = new StreamReader(part.GetStream()))
            {
                content = sr.ReadToEnd();
            }

            foreach (var item in replacements)
            {
                if (content.Contains(item.Key))
                {
                    content = content.Replace(item.Key, item.Value);
                }
            }

            using (var sw = new StreamWriter(part.GetStream(FileMode.Create)))
            {
                sw.Write(content);
            }
        }
    }
}




/*< Label Content = "Должность и организация адресата:" />
            < TextBox x: Name = "tbRecipientPost" Text = "" />

            < Label Content = "ФИО адресата:" />
            < TextBox x: Name = "tbRecipientName" Text = "" />

            < Label Content = "Факс:" />
            < TextBox x: Name = "tbFax" Text = "" />

            < Label Content = "Обращение:" />
            < TextBox x: Name = "tbGreeting" Text = "" />

            < Label Content = "Сумма задолженности:" />
            < TextBox x: Name = "tbDebtAmount" Text = "" />

            < Label Content = "ФИО управляющего:" />
            < TextBox x: Name = "tbManagerName" Text = "\" />             */