using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Input;
using Word2Pdf.Commands;
using Word2Pdf.Models;
using Word2Pdf.Services;

namespace Word2Pdf.ViewModels
{
    public class MainViewModel : INotifyPropertyChanged, IDisposable
    {
        private readonly IConverterService _converterService;
        private readonly ILanguageService _languageService;
        private CancellationTokenSource? _cts;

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

        public bool IsConverting => Files.Any(f => f.Status == ConvertingStatus.InProgress);

        public Visibility ConvertBtnVisibility =>
            IsConverting ? Visibility.Hidden : Visibility.Visible;

        public Visibility CancelBtnVisibility =>
            IsConverting ? Visibility.Visible : Visibility.Collapsed;

        public ICommand ConvertCommand { get; }
        public ICommand ClearFinishedCommand { get; }
        public ICommand ClearAllCommand { get; }
        public ICommand ChangeLanguageCommand { get; }
        public ICommand AddFileCommand { get; }
        public ICommand CancelCommand { get; }


        public MainViewModel(IConverterService converterService, ILanguageService languageService)
        {
            _converterService = converterService;
            _languageService = languageService;

            ConvertCommand = new RelayCommand(Convert, CanConvert);
            ClearFinishedCommand = new RelayCommand(ClearFinished, () => Files.Any(f => f.Status == ConvertingStatus.Completed));
            ClearAllCommand = new RelayCommand(ClearAll);
            ChangeLanguageCommand = new RelayCommand(ChangeLanguage);
            AddFileCommand = new RelayCommand(AddFile);
            CancelCommand = new RelayCommand(Cancel);

            _converterService.ProgressChanged += OnProgressChanged;

            Files.CollectionChanged += OnFilesCollectionChanged;
        }


        private async void Convert()
        {
            _cts = new CancellationTokenSource();
            try
            {
                await _converterService.ConvertAsync(Files, _cts.Token);
            }
            finally
            {
                _cts = null;
            }

        }

        private void ClearFinished()
        {
            var convertedFiles = Files.Where(f => f.Status == ConvertingStatus.Completed).ToList();

            foreach (var file in convertedFiles)
            {
                Files.Remove(file);
            }
            OverallProgress = 0;
        }

        private void ClearAll()
        {
            Files.Clear();
            OverallProgress = 0;
        }

        private void Cancel()
        {
            _cts?.Cancel();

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

        private void OnProgressChanged(int p)
        {
            OverallProgress = p;
        }

        private void OnFilesCollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
        {
            if (e.NewItems != null)
            {
                OverallProgress = 0;

                foreach (FileItem item in e.NewItems)
                    item.PropertyChanged += OnFileItemChanged;
            }

            if (e.OldItems != null)
            {
                foreach (FileItem item in e.OldItems)
                    item.PropertyChanged -= OnFileItemChanged;
            }
        }

        private void OnFileItemChanged(object? sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(FileItem.Status))
            {
                OnPropertyChanged(nameof(IsConverting));
                OnPropertyChanged(nameof(CancelBtnVisibility));
                OnPropertyChanged(nameof(ConvertBtnVisibility));
            }
        }

        public void Dispose()
        {
            _converterService.ProgressChanged -= OnProgressChanged;
            Files.CollectionChanged -= OnFilesCollectionChanged;

            foreach (var item in Files)
                item.PropertyChanged -= OnFileItemChanged;

            _cts?.Cancel();
            _cts?.Dispose();
        }

    }
}
