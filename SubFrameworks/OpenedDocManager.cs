using DocumentFormat.OpenXml.Packaging;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace IDCollectorAddIn.SubFrameworks
{
    #region CLASS QUẢN LÝ TẬP TRUNG CÁC FILE ĐANG MỜ
    /// <summary>
    /// Quản lý tập trung các file Word đang mở ở chế độ ReadWrite Stream. 
    /// Tự động kiểm tra file bị khóa bởi Word và quản lý Cache trong RAM.
    /// </summary>
    public class OpenedDocManager : IDisposable
    {
        private bool _isDisposed;

        // Dictionary lưu vết các file đang mở: Key = FilePath, Value = WordprocessingDocument
        private readonly Dictionary<string, WordprocessingDocument> _openedDocs = new Dictionary<string, WordprocessingDocument>(StringComparer.OrdinalIgnoreCase);        
        private List<string> _activePaths = new List<string>(); // Danh sách lưu vết các đường dẫn file hiện tại (null nếu có file bị khóa chưa đóng)
        
        /// <summary>
        /// Sự kiện phát đi thông báo khi danh sách FilePath bị thay đổi
        /// </summary>
        public event EventHandler PathsChanged;
        
        /// <summary>
        /// Kiểm tra xem file có đang bị mở/khóa bởi tiến trình khác (ví dụ: Word) hay không.
        /// </summary>
        public bool IsFileLocked(string filePath)
        {
            if (!File.Exists(filePath)) return false;

            try
            {
                using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                    return false; // File hoàn toàn rảnh, có thể mở ReadWrite
                }
            }
            catch (IOException)
            {
                return true; // File đang bị khóa bởi tiến trình khác (Word, Excel...)
            }
            catch (UnauthorizedAccessException)
            {
                return true; // File bị khóa hoặc không có quyền ghi
            }
        }
        
        /// <summary>
        /// Lấy đường dẫn file gốc theo chỉ số FileIndex trong danh sách hiện tại
        /// </summary>
        public string GetFilePath(int index)
        {
            if (_activePaths != null && index >= 0 && index < _activePaths.Count)
                return _activePaths[index];
            return string.Empty;
        }

        /// <summary>
        /// Property quản lý danh sách đường dẫn file.
        /// - get: Trả về bản sao danh sách đường dẫn hiện tại. Trả về NULL nếu kiểm tra phát hiện file đang bị mở.
        /// - set: Buộc kiểm tra file bị mở, phát cảnh báo yêu cầu đóng file. Nếu vẫn còn file mở -> gán null và dừng.
        /// </summary>
        public List<string> FilePaths
        {
            get => _activePaths == null ? null : _activePaths.ToList();
            set
            {
                if (value == null)
                {
                    CloseAllDocuments();
                    _activePaths = null;
                    OnPathsChanged();
                    return;
                }

                // Lọc các file hợp lệ và xóa trùng lặp
                var newPathList = value.Where(p => !string.IsNullOrWhiteSpace(p) && File.Exists(p))
                    .Distinct(StringComparer.OrdinalIgnoreCase).ToList();

                if (newPathList.Count == 0)     //Nếu danh sách đưa vào bị xóa trắng thì đóng tất cả Doc đang mở->reset UI
                {
                    CloseAllDocuments();
                    _activePaths = new List<string>();
                    OnPathsChanged();
                    return;
                }

                // 1. KIỂM TRA CHỦ ĐỘNG XEM CÓ FILE NÀO ĐANG MỞ/KHÓA TRONG WORD KHÔNG
                var lockedFiles = newPathList.Where(IsFileLocked).ToList();
                if (lockedFiles.Count > 0)
                {
                    string fileNames = string.Join("\n - ", lockedFiles.Select(Path.GetFileName));
                    MessageBox.Show(
                        $"Có {lockedFiles.Count} file đang mở:\n - {fileNames}\n\n. Nên đóng các file này nếu cần ghi dữ liệu!",
                        "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }

                // 2. Tìm và đóng các file cũ trong RAM không còn nằm trong danh sách mới
                var newPathSet = new HashSet<string>(newPathList, StringComparer.OrdinalIgnoreCase);
                var pathsToRemove = _openedDocs.Keys.Where(p => !newPathSet.Contains(p)).ToList();

                foreach (var path in pathsToRemove)
                {
                    CloseDocument(path);
                }

                // 3. Cập nhật lại danh sách active
                _activePaths = newPathList;

                // 4. Phát sự kiện thông báo cho các Class đang lắng nghe
                OnPathsChanged();
            }
        }        
        /// <summary>
        /// Lấy đối tượng WordprocessingDocument đã mở sẵn từ Cache RAM. 
        /// Nếu chưa có thì tự động đọc file thành MemoryStream và mở ở chế độ RAM (isEditable = true).
        /// Đảm bảo KHÔNG BAO GIỜ ghi đè hay làm thay đổi file gốc trên ổ đĩa.
        /// </summary>
        public WordprocessingDocument GetOrOpenDocument(string filePath)
        {
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
                throw new FileNotFoundException("File không tồn tại.", filePath);

            // 1. Nếu đã có trong RAM Cache -> Trả về ngay (0 mili-giây)
            if (_openedDocs.TryGetValue(filePath, out var existingDoc))
            {
                return existingDoc;
            }
            // 2. Đọc file vào MemoryStream (Dùng FileShare.ReadWrite để không bị đụng độ kể cả khi file đang mở)
            byte[] byteArray;
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                byteArray = new byte[fs.Length];
                fs.Read(byteArray, 0, byteArray.Length);
            }

            // 3. Tạo MemoryStream độc lập trên RAM
            var memStream = new MemoryStream();
            memStream.Write(byteArray, 0, byteArray.Length);

            // 4. Mở WordprocessingDocument hoàn toàn trên RAM (cho phép chỉnh sửa XML trên RAM)
            var newDoc = WordprocessingDocument.Open(memStream, isEditable: true);

            // 5. Lưu vào Cache để các hàm SAX, StandardizeSourceFile, ExportProblemToTempDocx dùng chung
            _openedDocs[filePath] = newDoc;
            return newDoc;
        }

        /// <summary>
        /// Overload mở file theo chỉ số index trong danh sách
        /// </summary>
        public WordprocessingDocument GetOrOpenDocument(int index)
        {
            string filePath = GetFilePath(index);
            if (string.IsNullOrEmpty(filePath))
                throw new IndexOutOfRangeException($"Chỉ số file {index} nằm ngoài phạm vi danh sách đang quản lý.");
            return GetOrOpenDocument(filePath);
        }

        #region QUẢN LÝ TRẠNG THÁI SỬA ĐỔI & LƯU FILE GỐC
        private readonly HashSet<string> _dirtyPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public bool HasUnsavedChanges => _dirtyPaths.Count > 0;
        public bool IsFileModified(int index) => _dirtyPaths.Contains(GetFilePath(index));

        /// <summary>
        /// Hoán đổi nguyên tử bản WordprocessingDocument đã được OpenXmlValidator kiểm định hợp lệ vào Cache RAM.
        /// Tự động giải phóng bản cũ và đánh dấu file có thay đổi chưa lưu ra ổ đĩa.
        /// </summary>
        public bool CommitValidatedDocument(int index, WordprocessingDocument validatedDoc)
        {
            string filePath = GetFilePath(index);
            if (string.IsNullOrEmpty(filePath) || validatedDoc == null) return false;

            if (_openedDocs.TryGetValue(filePath, out var oldDoc) && !ReferenceEquals(oldDoc, validatedDoc))
            {
                oldDoc?.Dispose();
            }

            _openedDocs[filePath] = validatedDoc;
            _dirtyPaths.Add(filePath);
            return true;
        }
        public void MarkAsModified(int index)
        {
            string filePath = GetFilePath(index);
            if (!string.IsNullOrEmpty(filePath))
                _dirtyPaths.Add(filePath);
        }

        public bool SaveDocumentToDisk(int index)
        {
            string filePath = GetFilePath(index);
            if (string.IsNullOrEmpty(filePath)) return false;

            if (IsFileLocked(filePath))
            {
                MessageBox.Show(
                    $"File '{Path.GetFileName(filePath)}' đang mở trong Word nên không thể ghi đè.\nVui lòng đóng file này trước khi lưu!",
                    "File đang bị khóa", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            WordprocessingDocument doc = GetOrOpenDocument(index);
            if (doc == null) return false;

            doc.MainDocumentPart?.Document?.Save();
            using (var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (var clonedDoc = doc.Clone(fs))
            {
                clonedDoc.MainDocumentPart?.Document?.Save();
            }

            _dirtyPaths.Remove(filePath);
            return true;
        }

        public int SaveAllModifiedDocuments()
        {
            if (_activePaths == null) return 0;
            int savedCount = 0;
            for (int i = 0; i < _activePaths.Count; i++)
            {
                if (IsFileModified(i) && SaveDocumentToDisk(i))
                    savedCount++;
            }
            return savedCount;
        }
        #endregion

        /// <summary>
        /// Đóng 1 file cụ thể và giải phóng RAM khi người dùng xóa file đó khỏi danh sách
        /// </summary>
        public void CloseDocument(string filePath)
        {
            if (string.IsNullOrEmpty(filePath)) return;

            if (_openedDocs.TryGetValue(filePath, out var doc))
            {
                doc?.Dispose();
                _openedDocs.Remove(filePath);
            }
            _dirtyPaths.Remove(filePath);
        }

        public void CloseAllDocuments()
        {
            foreach (var doc in _openedDocs.Values)
            {
                doc?.Dispose();
            }
            _openedDocs.Clear();
            _dirtyPaths.Clear();
        }
        protected virtual void OnPathsChanged()
        {
            PathsChanged?.Invoke(this, EventArgs.Empty);
        }

        public void Dispose()
        {
            if (_isDisposed) return;
            CloseAllDocuments();
            _activePaths?.Clear();
            _activePaths = null;
            _isDisposed = true;
            GC.SuppressFinalize(this);
        }
    }
}
    #endregion