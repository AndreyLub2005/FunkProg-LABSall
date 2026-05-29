using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Windows;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocxGeneratorApp
{
    public class AttachmentItem
    {
        public string Title { get; set; } = "";
        public string Content { get; set; } = "";
        public string Pages { get; set; } = "1";
    }

    public partial class MainWindow : Window
    {
        public ObservableCollection<AttachmentItem> Attachments { get; set; } = new ObservableCollection<AttachmentItem>();

        public MainWindow()
        {
            InitializeComponent();
            dgAttachments.ItemsSource = Attachments;

            // ЛР3: подписка на просмотр
            tbDOLJ.TextChanged += (s, e) => UpdatePreview();
            tbFIO.TextChanged += (s, e) => UpdatePreview();
            tbDATA.TextChanged += (s, e) => UpdatePreview();
            tbTEMA.TextChanged += (s, e) => UpdatePreview();
            tbOBR.TextChanged += (s, e) => UpdatePreview();
            tbOSNTEXT.TextChanged += (s, e) => UpdatePreview();
            tbDOLJOT.TextChanged += (s, e) => UpdatePreview();
            tbFIOOT.TextChanged += (s, e) => UpdatePreview();
            tbGOD.TextChanged += (s, e) => UpdatePreview();
            Attachments.CollectionChanged += (s, e) => UpdatePreview();

            UpdatePreview();
        }

        private void GenerateBtn_Click(object sender, RoutedEventArgs e)
        {
            // ЛР3: Валидация
            if (string.IsNullOrWhiteSpace(tbTEMA.Text))
            {
                MessageBox.Show("Заполните обязательное поле 'Тема письма' перед генерацией!", "Валидация данных", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            if (string.IsNullOrWhiteSpace(tbFIO.Text) || string.IsNullOrWhiteSpace(tbFIOOT.Text))
            {
                MessageBox.Show("Поля ФИО получателя и ФИО отправителя не могут быть пустыми!", "Валидация данных", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var attachments = Attachments.Where(a => !string.IsNullOrWhiteSpace(a.Title)).ToList();

            string attachmentsListText = "";
            if (attachments.Count > 0)
            {
                attachmentsListText = "Приложение:\n";
                for (int i = 0; i < attachments.Count; i++)
                {
                    attachmentsListText += $"{i + 1}. {attachments[i].Title} на {attachments[i].Pages} л.\n";
                }
            }

            string templatePath = "Письмо.docx";
            string outputPath = $"Отчет_{DateTime.Now:yyyyMMdd_HHmmss}.docx";

            if (!File.Exists(templatePath))
            {
                MessageBox.Show($"Файл {templatePath} не найден!", "Ошибка");
                return;
            }

            var replacements = new Dictionary<string, string>
            {
                { "{ДОЛЖНОСТЬ}", tbDOLJ.Text },
                { "{ФИО}", tbFIO.Text },
                { "{ДАТА}", tbDATA.Text },
                { "{ТЕМА}", tbTEMA.Text },
                { "{ОБРАЩЕНИЕ}", tbOBR.Text },
                { "{ОСНОВНОЙ_ТЕКСТ}", tbOSNTEXT.Text },
                { "{ДОЛЖНОСТЬОТПРАВИТЕЛЯ}", tbDOLJOT.Text },
                { "{ФИООТПРАВИТЕЛЯ}", tbFIOOT.Text },
                { "{ГОД}", tbGOD.Text },
                { "{СПИСОК_ПРИЛОЖЕНИЙ}", attachmentsListText }
            };

            try
            {
                File.Copy(templatePath, outputPath, true);

                using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(outputPath, true))
                {
                    ReplaceInPart(wordDoc.MainDocumentPart!, replacements);

                    foreach (var part in wordDoc.MainDocumentPart!.HeaderParts) ReplaceInPart(part, replacements);
                    foreach (var part in wordDoc.MainDocumentPart!.FooterParts) ReplaceInPart(part, replacements);

                    Body body = wordDoc.MainDocumentPart.Document.Body!;

                    for (int i = 0; i < attachments.Count; i++)
                    {
                        var att = attachments[i];
                        if (!int.TryParse(att.Pages, out int totalPages)) totalPages = 1;

                        for (int p = 0; p < totalPages; p++)
                        {
                            body.Append(new Paragraph(new Run(new Break() { Type = BreakValues.Page })));

                            if (p == 0)
                            {
                                string headerText = attachments.Count == 1 ? "Приложение" : $"Приложение {i + 1}";

                                Paragraph pHeader = new Paragraph(new ParagraphProperties(new Justification() { Val = JustificationValues.Right }));
                                pHeader.Append(new Run(new Text(headerText)));
                                body.Append(pHeader);

                                Paragraph pTitle = new Paragraph(new ParagraphProperties(new Justification() { Val = JustificationValues.Center }));
                                pTitle.Append(new Run(new RunProperties(new Bold()), new Text(att.Title)));
                                body.Append(pTitle);

                                Paragraph pContent = new Paragraph();
                                Run rContent = new Run();
                                string[] lines = att.Content.Split(new[] { "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries);
                                for (int j = 0; j < lines.Length; j++)
                                {
                                    rContent.Append(new Text(lines[j]));
                                    if (j < lines.Length - 1) rContent.Append(new Break());
                                }
                                pContent.Append(rContent);
                                body.Append(pContent);
                            }
                            else
                            {
                                body.Append(new Paragraph(new Run(new Text(" "))));
                            }
                        }
                    }

                    wordDoc.MainDocumentPart.Document.Save();
                }

                MessageBox.Show($"Документ успешно сгенерирован!", "Успех");
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(outputPath) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Произошла ошибка: {ex.Message}");
            }
        }

        // ЛР3: предпросмотр
        private void UpdatePreview()
        {
            if (txtLivePreview == null) return;

            string attListText = "";
            var validAtts = Attachments.Where(a => !string.IsNullOrWhiteSpace(a.Title)).ToList();
            if (validAtts.Count > 0)
            {
                attListText = "\nПриложение:\n";
                for (int i = 0; i < validAtts.Count; i++)
                {
                    attListText += $"{i + 1}. {validAtts[i].Title} на {validAtts[i].Pages} л.\n";
                }
            }
            txtLivePreview.Text =
                $"[ СТРУКТУРА ДОКУМЕНТА ]\n" +
                $"Публичное акционерное общество  \t\t {tbDOLJ.Text} \n" +
                $"«Научно-производственное объединение  \t ООО \"Станкин\" \n" +
                $"„Алмаз “имени академика А. А. Расплетина»  \t {tbFIO.Text} \n" +
                $"(ПАО \"НПО \"Алмаз») \n" +
                $"Телефон 7(499)-940-02-22, факс (495) 123-44-4 \n" +
                $"E-mail: info@raspletin.com \n" +
                $"ОКПО 64609789, ОГРН 1027700118984 \n" +
                $"ИНН 7712040285, КПП 997450001 \n" +
                $"--------------------------------------------------\n" +
                $"\n" +
                $"От {tbDATA.Text} N№______\n" +
                $"На N№_______ от ________\n" +
                $"\n" +
                $"\t Отчет о {tbTEMA.Text}\n\n" +
                $"\t\t Уважаемый {tbOBR.Text}\n\n" +
                $"{tbOSNTEXT.Text}\n\n" +
                $"{tbDOLJOT.Text} \t Подпись_________ {tbFIOOT.Text}\n\n" +
                $"{attListText}\n" +
                $"\n" +
                $"\n" +
                $"\n" +
                $"\n" +
                $"\t\t\tМосква {tbGOD.Text} г.";
        }
        // ЛР3: шаблоны
        private void CbTemplates_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (tbDOLJ == null || cbTemplates == null) return;

            if (cbTemplates.SelectedIndex == 0)
            {
                // Очищенные поля
                tbDOLJ.Text = ""; tbFIO.Text = ""; tbDATA.Text = ""; tbTEMA.Text = "";
                tbOBR.Text = ""; tbDOLJOT.Text = ""; tbFIOOT.Text = ""; tbGOD.Text = "";
                Attachments.Clear();
            }
            else if (cbTemplates.SelectedIndex == 1)
            {
                // Вариант 1: Поставка IT
                tbDOLJ.Text = "Директор";
                tbFIO.Text = "Иванов И.И.";
                tbDATA.Text = DateTime.Now.ToString("dd.MM.yyyy");
                tbTEMA.Text = "Поставка серверного оборудования";
                tbOBR.Text = "Иван Иванович!";
                tbOSNTEXT.Text = "Настоящим уведомляем Вас, что оборудование по государственному контракту №45-ФЗ " +
                    "успешно прошло таможенную очистку и доставлено на наш центральный склад. Наша инженерная группа " +
                    "готова приступить к монтажу и пусконаладочным работам в Ваших серверных помещениях, начиная с " +
                    "ближайшего понедельника. Просим обеспечить допуск специалистов на объект.";
                tbDOLJOT.Text = "Руководитель IT-отдела";
                tbFIOOT.Text = "Петров П.П.";
                tbGOD.Text = DateTime.Now.ToString("yyyy");

                Attachments.Clear();
                Attachments.Add(new AttachmentItem { Title = "Спецификация серверов", Content = "1. Процессоры\n2. Накопители SSD", Pages = "2" });
            }
            else if (cbTemplates.SelectedIndex == 2)
            {
                // Вариант 2: Конференция
                tbDOLJ.Text = "Ректор Университета";
                tbFIO.Text = "Сидоров С.С.";
                tbDATA.Text = "25.05.2026";
                tbTEMA.Text = "Организация научной конференции";
                tbOBR.Text = "Сергей Сергеевич!";
                tbOSNTEXT.Text = "Направляем Вам на согласование финальный проект регламента проведения ежегодной конференции молодых ученых." +
                    " В этом году мы ожидаем более 200 очных участников и спикеров из 5 стран. Нам необходимо Ваше утверждение сметы расходов " +
                    "на кофе-брейки и печать раздаточных материалов, а также выделение главного актового зала на три рабочих дня.";
                tbDOLJOT.Text = "Заведующий кафедрой";
                tbFIOOT.Text = "Алексеев А.А.";
                tbGOD.Text = "2026";

                Attachments.Clear();
                Attachments.Add(new AttachmentItem { Title = "Программа мероприятий", Content = "09:00 - Регистрация\n10:00 - Доклады", Pages = "3" });
                Attachments.Add(new AttachmentItem { Title = "Список делегатов", Content = "Состав участников из 15 вузов", Pages = "1" });
            }
        }

        private void ReplaceInPart(OpenXmlPart part, Dictionary<string, string> replacements)
        {
            if (part == null) return;
            string content;
            using (var sr = new StreamReader(part.GetStream())) content = sr.ReadToEnd();

            foreach (var item in replacements)
            {
                string safeValue = (item.Value ?? "").Replace("\n", "</w:t><w:br/><w:t>");
                content = content.Replace(item.Key, safeValue);
            }

            using (var sw = new StreamWriter(part.GetStream(FileMode.Create))) sw.Write(content);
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

/*$"--------------------------------------------------\n" +
$"Кому: {tbDOLJ.Text} — {tbFIO.Text}\n" +
$"Дата: {tbDATA.Text} \t Год: {tbGOD.Text}\n" +
$"--------------------------------------------------\n" +
$"Тема: {tbTEMA.Text}\n\n" +
$"{tbOBR.Text}\n\n" +
$"[ Основной текст официального письма из шаблона ]\n" +
$"{attListText}\n" +
$"--------------------------------------------------\n" +
$"От кого: {tbDOLJOT.Text} — {tbFIOOT.Text}\n";*/