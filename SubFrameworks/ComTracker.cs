using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;

namespace IDCollectorAddIn.SubFrameworks
{
    // <summary>
    /// Đăng ký và quản lý các đối tượng COM cần giải phóng tự động khi kết thúc scope (sử dụng với using)
    /// </summary>
    public class ComTracker : IDisposable
    {
        private readonly List<object> _comObjects = new List<object>();
        public T Track<T>(T comObj) where T : class
        {
            if (comObj != null && Marshal.IsComObject(comObj))
            {
                _comObjects.Add(comObj);
            }
            return comObj;
        }
        public void Dispose()   // Giải phóng tất cả đối tượng COM đã được lưu theo thứ tự ngược lại (LIFO)
        {
            for (int i = _comObjects.Count - 1; i >= 0; i--)
            {
                var obj = _comObjects[i];
                if (obj != null && Marshal.IsComObject(obj))
                {
                    try
                    {
                        Marshal.ReleaseComObject(obj);
                    }
                    catch (InvalidComObjectException)
                    {
                        // Tránh crash nếu đối tượng bị hủy ngoài ý muốn từ phía Word
                    }
                }
            }
            _comObjects.Clear();
        }
        /// <summary>
        /// Giải phóng COM object ngay lập tức và XÓA HẲN khỏi danh sách theo dõi
        /// </summary>
        public void Release<T>(ref T comObj) where T : class
        {
            if (comObj != null && Marshal.IsComObject(comObj))
            {
                _comObjects.Remove(comObj); // Xóa khỏi danh sách tracking để Dispose không gọi lại
                Marshal.ReleaseComObject(comObj);
                comObj = null; // Reset biến truyền vào về null
            }
        }

    }
}
