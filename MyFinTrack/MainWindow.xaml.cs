using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Win32;
using System.IO;
using System.Linq;
using ClosedXML.Excel;

namespace FinTrack
{
    public partial class MainWindow : Window
    {
        public class FinancialRecord
        {
            public decimal Amount { get; set; }
            public string Category { get; set; }
            public DateTime Date { get; set; }
            public string Type { get; set; }
        }

        private List<FinancialRecord> incomes = new List<FinancialRecord>();
        private List<FinancialRecord> expenses = new List<FinancialRecord>();

        public MainWindow()
        {
            InitializeComponent();
            IncomeDate.SelectedDate = DateTime.Today;
            ExpenseDate.SelectedDate = DateTime.Today;
        }

        // Валидация числового ввода
        private void NumberValidationTextBox(object sender, TextCompositionEventArgs e)
        {
            System.Text.RegularExpressions.Regex regex = new System.Text.RegularExpressions.Regex("[^0-9,]+");
            e.Handled = regex.IsMatch(e.Text);
        }

        // Добавление дохода
        private void AddIncome_Click(object sender, RoutedEventArgs e)
        {
            if (decimal.TryParse(IncomeAmount.Text, out decimal amount) && amount > 0)
            {
                var record = new FinancialRecord
                {
                    Amount = amount,
                    Category = (IncomeCategory.SelectedItem as ComboBoxItem).Content.ToString(),
                    Date = IncomeDate.SelectedDate.Value,
                    Type = "Доход"
                };

                incomes.Add(record);
                IncomesGrid.ItemsSource = null;
                IncomesGrid.ItemsSource = incomes;

                IncomeAmount.Text = "0";
            }
            else
            {
                MessageBox.Show("Введите корректную сумму дохода");
            }
        }

        // Добавление расхода
        private void AddExpense_Click(object sender, RoutedEventArgs e)
        {
            if (decimal.TryParse(ExpenseAmount.Text, out decimal amount) && amount > 0)
            {
                var record = new FinancialRecord
                {
                    Amount = amount,
                    Category = (ExpenseCategory.SelectedItem as ComboBoxItem).Content.ToString(),
                    Date = ExpenseDate.SelectedDate.Value,
                    Type = "Расход"
                };

                expenses.Add(record);
                ExpensesGrid.ItemsSource = null;
                ExpensesGrid.ItemsSource = expenses;

                ExpenseAmount.Text = "0";
            }
            else
            {
                MessageBox.Show("Введите корректную сумму расхода");
            }
        }

        // Обновление аналитики
        private void UpdateAnalytics_Click(object sender, RoutedEventArgs e)
        {
            decimal totalIncome = incomes.Sum(i => i.Amount);
            decimal totalExpense = expenses.Sum(i => i.Amount);
            decimal balance = totalIncome - totalExpense;

            TotalIncomeText.Text = totalIncome.ToString("N2");
            TotalExpenseText.Text = totalExpense.ToString("N2");
            BalanceText.Text = balance.ToString("N2");

            // Объединяем доходы и расходы для отображения в аналитике
            var allRecords = incomes.Select(i => new { i.Category, i.Amount, i.Type })
                                  .Concat(expenses.Select(e => new { e.Category, e.Amount, e.Type }))
                                  .ToList();

            AnalyticsGrid.ItemsSource = null;
            AnalyticsGrid.ItemsSource = allRecords;
        }

        // Сохранение в Excel
        private void SaveToExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                SaveFileDialog saveFileDialog = new SaveFileDialog();
                saveFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx|All files (*.*)|*.*";
                saveFileDialog.FileName = $"FinTrack_Report_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx";

                if (saveFileDialog.ShowDialog() == true)
                {
                    using (var workbook = new XLWorkbook())
                    {
                        // Лист с доходами
                        var incomeWorksheet = workbook.Worksheets.Add("Доходы");
                        incomeWorksheet.Cell(1, 1).Value = "Дата";
                        incomeWorksheet.Cell(1, 2).Value = "Категория";
                        incomeWorksheet.Cell(1, 3).Value = "Сумма";

                        int row = 2;
                        foreach (var income in incomes)
                        {
                            incomeWorksheet.Cell(row, 1).Value = income.Date.ToString("dd.MM.yyyy");
                            incomeWorksheet.Cell(row, 2).Value = income.Category;
                            incomeWorksheet.Cell(row, 3).Value = income.Amount;
                            row++;
                        }

                        // Лист с расходами
                        var expenseWorksheet = workbook.Worksheets.Add("Расходы");
                        expenseWorksheet.Cell(1, 1).Value = "Дата";
                        expenseWorksheet.Cell(1, 2).Value = "Категория";
                        expenseWorksheet.Cell(1, 3).Value = "Сумма";

                        row = 2;
                        foreach (var expense in expenses)
                        {
                            expenseWorksheet.Cell(row, 1).Value = expense.Date.ToString("dd.MM.yyyy");
                            expenseWorksheet.Cell(row, 2).Value = expense.Category;
                            expenseWorksheet.Cell(row, 3).Value = expense.Amount;
                            row++;
                        }

                        // Лист с аналитикой
                        var analyticsWorksheet = workbook.Worksheets.Add("Аналитика");
                        analyticsWorksheet.Cell(1, 1).Value = "Общий доход";
                        analyticsWorksheet.Cell(1, 2).Value = "Общий расход";
                        analyticsWorksheet.Cell(1, 3).Value = "Баланс";

                        decimal totalIncome = incomes.Sum(i => i.Amount);
                        decimal totalExpense = expenses.Sum(i => i.Amount);
                        decimal balance = totalIncome - totalExpense;

                        analyticsWorksheet.Cell(2, 1).Value = totalIncome;
                        analyticsWorksheet.Cell(2, 2).Value = totalExpense;
                        analyticsWorksheet.Cell(2, 3).Value = balance;

                        // Форматирование
                        var incomeRange = incomeWorksheet.Range("A1:C1");
                        incomeRange.Style.Font.Bold = true;
                        incomeRange.Style.Fill.BackgroundColor = XLColor.FromArgb(0, 191, 165);

                        var expenseRange = expenseWorksheet.Range("A1:C1");
                        expenseRange.Style.Font.Bold = true;
                        expenseRange.Style.Fill.BackgroundColor = XLColor.FromArgb(0, 191, 165);

                        var analyticsRange = analyticsWorksheet.Range("A1:C1");
                        analyticsRange.Style.Font.Bold = true;
                        analyticsRange.Style.Fill.BackgroundColor = XLColor.FromArgb(0, 191, 165);

                        incomeWorksheet.Columns().AdjustToContents();
                        expenseWorksheet.Columns().AdjustToContents();
                        analyticsWorksheet.Columns().AdjustToContents();

                        workbook.SaveAs(saveFileDialog.FileName);
                    }

                    MessageBox.Show("Данные успешно экспортированы в Excel!", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при экспорте в Excel: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}