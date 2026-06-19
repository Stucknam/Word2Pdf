using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Runtime.CompilerServices;
using System.Text;
using System.Windows;
using System.Windows.Input;
using Word2Pdf.Commands;
using Word2Pdf.Models;
using Word2Pdf.Services;

namespace Word2Pdf.ViewModels
{
    public class MainViewModel : INotifyPropertyChanged
    {
        private readonly IConverterService _converterService;
        private readonly ILanguageService _languageService;
        
        private FileItem _selectedFile;
        public FileItem SelectedFile
        {
            get => _selectedFile;
            set
            {
                _selectedFile = value;

                if (_selectedFile != null && string.IsNullOrEmpty(_selectedFile.FilePath))
                    SelectFileFromDialog();
            }
        }

        public ObservableCollection<FileItem> Files { get; } = [];

        private int _overallProgress;
        public int OverallProgress
        {
            get => _overallProgress;
            set
            {
                _overallProgress = value;
                OnPropertyChanged(nameof(OverallProgress));
            }
        }

        public ICommand ConvertCommand { get; }
        public ICommand ClearFinishedCommand { get; }
        public ICommand ClearAllCommand { get; }
        public ICommand ChangeLanguageCommand { get; }
        public ICommand AddFileCommand {  get; }


        public MainViewModel(IConverterService converterService, ILanguageService languageService)
        {
            _converterService = converterService;
            _languageService = languageService;

            ConvertCommand = new RelayCommand(Convert, CanConvert);
            ClearFinishedCommand = new RelayCommand(ClearFinished, () => Files.Any(f => f.Status == ConvertingStatus.Completed));
            ClearAllCommand = new RelayCommand(ClearAll);
            ChangeLanguageCommand = new RelayCommand(ChangeLanguage);
            AddFileCommand = new RelayCommand(AddFile);
            _converterService.ProgressChanged += p => OverallProgress = p;

        }

        private async void Convert()
        {
            await _converterService.ConvertAsync(Files, new CancellationToken());
        }

        private void ClearFinished()
        {
            var convertedFiles = Files.Where(f => f.Status == ConvertingStatus.Completed).ToList();
            
            foreach (var file in convertedFiles)
            {
                Files.Remove(file);
            }
        }

        private void ClearAll()
        {
            Files.Clear();
        }

        private void ChangeLanguage()
        {

            if (Files.Any())
            {
                var option = MessageBox.Show(
                    "После смены языка список файлов очистится. Хотите продолжить?",
                    "Смена языка",
                    MessageBoxButton.OKCancel);

                if (option != MessageBoxResult.OK)
                    return;
            }

            _languageService.ChangeLanguage();

            Files.Clear();

        }

        private bool CanConvert()
        {
            if (Files.Any()) return true;
            return false;
        }

        public event PropertyChangedEventHandler? PropertyChanged;

        protected void OnPropertyChanged([CallerMemberName] string propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        private void SelectFileFromDialog()
        {
            var dialog = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "Word Documents (*.docx)|*.docx"
            };

            if (dialog.ShowDialog() == true)
            {
                _selectedFile.FilePath = dialog.FileName;
                _selectedFile.Status = ConvertingStatus.NotStarted;
            }
        }

        private void AddFile()
        {
            var dialog = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "Word Documents (*.docx)|*.docx",
                Multiselect = true
            };

            if (dialog.ShowDialog() == true)
            {
                foreach (var file in dialog.FileNames)
                {
                    Files.Add(new FileItem
                    {
                        FilePath = file,
                        OutputPath = GetOutputPath(file),
                        Status = ConvertingStatus.NotStarted
                    });
                }
            }
        }

        public string GetOutputPath(string inputPath)
        {
            var directory = System.IO.Path.GetDirectoryName(inputPath);
            var nameWithoutExt = System.IO.Path.GetFileNameWithoutExtension(inputPath);

            return System.IO.Path.Combine(directory!, nameWithoutExt + ".pdf");
        }

    }
}
