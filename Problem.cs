using IDCollectorAddIn.Properties;
using Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools.Word;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Net.NetworkInformation;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;
namespace IDCollectorAddIn
{
    /*Ta có thể dùng kiểu Microsoft.Office.Tools.Word.ContentControl cho ID (khi đó lệnh tạo mới 1 ID sẽ là:
     vstoDoc.Controls.AddContentControl(currentSelection.Range, "myID", WdContentControlType.wdContentControlText);
     So sánh giữa 2 kiểu này ta dùng prompt: PlainTextContentControl vs ContentControl with WdContentControlType = wdContentControlText*/
    public class Problem : INotifyPropertyChanged, IDisposable
    {
        private Word.ContentControl ID;        
        private string _tagCache;  // ĐÂY LÀ BIẾN CACHE: Nó đóng vai trò như một bản sao lưu (mirror) của Tag
        public Word.Document Doc  //Lấy Document chứa ID - CHỈ DÙNG CHO CÁC TRƯỜNG HỢP ĐƠN LẺ, KHÔNG DÙNG CHO VÒNG LẶP
        {
            get
            {
                Range tempRange = null;
                try
                {
                    tempRange = ID.Range;       // Tạo biến tạm để hứng ID.Range                    
                    return tempRange.Document;  // Lấy Document cha
                }
                catch (Exception ex)
                {
                    //Ném lỗi cho hàm cha để xử lý
                    throw new Exception($"Lỗi ở class Problem: Không thể lấy Document chứa ID hiện tại: {ex.Message}", ex);
                }
                finally
                {
                    if (tempRange != null)      // Giết ngay kẻ dẫn đường sau khi qua cầu!!!
                    {
                        Marshal.ReleaseComObject(tempRange);
                        tempRange = null;
                    }
                }
            }
        }

        //Hai kiểu contructor. Chính vì dùng contructor nên không cần đặt get; set cho ID
        // CONSTRUCTOR 1: Hàm khởi tạo CHÍNH (Dành cho trường hợp chỉ có ContentControl)
        // Nhiệm vụ: Thiết lập các giá trị cốt lõi (ID, Doc, _tagCache)
        // -------------------------------------------------------------------------
        public Problem(Word.ContentControl CControl)
        {
            ID = CControl;            
            try
            {                                
                _tagCache = ID.Tag ?? "";   // Lấy giá trị Tag hiện tại từ Word đưa vào Cache ngay lập tức. Dùng ?? "" để đảm bảo không bị null               
            }
            catch
            {
                _tagCache = "";     //Không ném lỗi để tránh bị crash. Nếu gặp lỗi khi tạo 1 đối tượng Problem, chỉ đơn giản là để Tag="" ->Load lên Grid cũng là ""
            }            
        }

        // -------------------------------------------------------------------------
        // CONSTRUCTOR 2: Hàm khởi tạo PHỤ (Dành cho trường hợp muốn gán Tag mới)
        // : this(CControl) -> Nghĩa là: "Hãy chạy Constructor 1 ở trên trước đi!"
        // -------------------------------------------------------------------------
        public Problem(Word.ContentControl CControl, string tag) : this(CControl)
        {            
            string targetTag = tag ?? "";       // Sau khi Constructor 1 chạy xong, ta đã có _tagCache phản ánh đúng thực tế trong Word.
            // CHECK AN TOÀN (Fix lỗi Ctrl+Z): Nếu Tag trong Word (đang nằm trong cache) đã giống hệt cái Tag ta định gán-> Thì KHÔNG ĐƯỢC LÀM GÌ CẢ
            if (_tagCache == targetTag) return; // Thoát ngay, để tránh lỗi khi Word đang Undo
                        
            try
            {
                this.Tag = targetTag;   // Nếu khác nhau thì mới gán (thông qua Property để update cả Cache lẫn Word)
            }
            catch
            {                
                _tagCache = ID.Tag ?? "";   // Nếu Word cấm ghi (Read-only/Lock), ta cập nhật lại cache theo cái đang có
            }
        }        
        public string IDText            // Thuộc tính này sẽ được bind vào DataGridView; Nếu IDText bị đổi, sẽ kích hoạt OnPropertyChanged
        {
            get => valueOf("ID");
            set
            {
                Word.Range rng = null;  // Cập nhật Giao diện Word (Phần tốn kém & Nguy hiểm nhất)
                try
                {
                    rng = ID.Range;
                    rng.Text = value;   // Dòng này làm thay đổi hiển thị trên Word
                }
                catch (Exception ex)    // Nếu có lỗi (ví dụ file bị ReadOnly) thì ném lỗi cho biết là không thể thay đổi IDText
                {
                    throw new Exception($"Class Problem-IDText. Không thể cập nhật nội dung vào Word: {ex.Message}", ex);
                }       
                finally
                {
                    if (rng != null) { Marshal.ReleaseComObject(rng); rng = null; }   // BẮT BUỘC: Dọn dẹp Range ngay lập tức
                }               
            }
        }
        public bool selected { get; set; }
        public int type
        {
            //Chú ý: Nếu thừa khoảng trắng bên trong ID ->-1. Với [#TN ...], [#TLN ...] chỉ chấp nhận đúng 1 khoảng trắng phía sau #TL
            get
            {
                string s = valueOf("ID").Trim();            // Loại bỏ khoảng trắng thừa 2 đầu 
                if (string.IsNullOrEmpty(s)) return -1;                
                var match = Regex.Match(s, Resources.ID_pattern, RegexOptions.IgnoreCase);
                if (!match.Success) return -1;
                if (match.Groups["TN"].Success) return 0;   // [x.x.x.x.x]
                if (match.Groups["DS"].Success) return 1;   // [#ĐS]
                if (match.Groups["TL"].Success) return 2;   // [#TL x.x.x.x.x]
                if (match.Groups["TLN"].Success) return 3;  // [#TLN x.x.x.x.x]
                if (match.Groups["CAU"].Success) return 4;  // Nhóm này chấp nhận việc thừa khoảng trắng bên trong            

                return -1;
            }
        }
        /*public int type

        {

            get

            {

                string pattern = Resources.ID_pattern;

                if (valueOf("ID").StartsWith("Câu")) return 4;

                var regex = Regex.Match(valueOf("ID"), pattern, RegexOptions.IgnoreCase);

                if (!regex.Success) return -1;

                string textID = regex.Groups[1].Value;

                if (textID != string.Empty)

                {

                    if (textID == "#TLN") return 2;

                    if (textID == "#TL") return 3;

                    return 1;

                }

                return 0;

            }

        }*/


        public string Tag                    // RẤT QUAN TRỌNG, DỮ LIỆU DATAGRID CHỈ ĐƯỢC THAY ĐỔI KHI TAG THAY ĐỔI
        {            
            get => _tagCache;                // GET: Trả về Cache (Tốc độ C#, siêu nhanh) thay vì hỏi Word
            set
            {                
                if (_tagCache != value)      // SET: So sánh với Cache trước (Siêu nhanh)
                {                                                       
                    try
                    {
                        ID.Tag = value;     // Thử ghi vào Word trước (Nơi dễ xảy ra lỗi nhất)
                        _tagCache = value;  // Sau đó mới cập nhật biến Cache khi Word ghi thành công. Nếu làm trước, sẽ bị lỗi lệch đồng bộ
                        OnPropertyChanged(nameof(Tag));     // Kích hoạt thông báo khi Tag thay đổi               
                        OnPropertyChanged(nameof(IDText));  // Thông báo Binding (Tag ĐÃ THAY ĐỔI ->Update lên Binding ngay)
                    }
                    catch (Exception ex)
                    {
                        // Word ghi thất bại: _tagCache giữ nguyên giá trị cũ-> không cập nhật UI. Đồng thời ném lỗi để DataGridView tự Revert ô nhập
                        throw new Exception($"Không thể đồng bộ Tag vào Word: {ex.Message}", ex);
                    }
                    
                }
            }
        }


        public string nangluc
        {
            get => valueOf("nangluc");
        }
        public string rating
        {
            get => valueOf("rating");
        }

        public string valueOf(string key)
        {
            if (string.IsNullOrEmpty(key)) return string.Empty;
            try
            {                
                var regex = Regex.Match(Tag, $@"\b{key}:([^;]*)");  // \b giúp bắt đúng tên Key độc lập. Đọc từ Tag (không phải ID.Tag) để tối ưu tốc độ
                return regex.Groups[1].Value;
            }
            catch
            {
                return string.Empty;
            }
        }
        public void modifySubID(string subID, bool add, bool del)
        {
            var regex = Regex.Match(ID.Tag, @"(SubID:)([^;]*)");
            string key = regex.Groups[2].Value;
            if (add && !key.Contains(subID)) key += subID;
            if (del && key.Contains(subID))
            {
                int i = key.IndexOf(subID);
                key = key.Substring(0, i) + key.Substring(i + subID.Length);
            }

            int L = regex.Groups[2].Index, R = regex.Groups[2].Index + regex.Groups[2].Length;
            ID.Tag = ID.Tag.Substring(0, L) + key + ID.Tag.Substring(R);
        }
        public void updateTag(string key, string newValue, string oldValue)
        {
            /* UpdateTag ID: Cập nhật IDTag. ID.Tag có dạng: ID:[x.x.x.x.x];dayused:___;rating:___;nangluc:___;nguon:____; 
             Chú ý là để cập nhật ID thực sự thì phải gán IDText = value, trong phần này đã đảm nhận việc đổi Text mới cho Word rồi; */
            if (string.IsNullOrEmpty(key)) return;
            string targetValue = newValue;            
            if (key == "SubID")     // 1. Tính toán giá trị riêng cho SubID nếu cần
            {                
                if (newValue == string.Empty && oldValue == string.Empty)       // Nếu newValue và oldValue là rỗng thì xoá hết SubID -> Dùng ở lệnh deleteSubID trong _fwCommon
                {
                    targetValue = string.Empty;
                }                
                else if (newValue != string.Empty && oldValue != string.Empty)  // Nếu newValue và oldValue khác rỗng thì cập nhật lại SubID mới
                {
                    targetValue = valueOf("SubID").Replace(oldValue, newValue);
                }
            }            
            Tag = Regex.Replace(Tag, $@"\b{Regex.Escape(key)}:[^;]*", $"{key}:{targetValue}");  // 2. Cập nhật Tag TRƯỚC để _tagCache nhận dữ liệu mới nhất

            // 3. Phát sự kiện thông báo UI cho các key có xử lý riêng
            switch (key)
            {
                case "ID": // Nếu cập nhật ID thì phải cập nhật Tag -> Update lên datagridview
                    IDText = newValue;
                    break;

                case "nangluc":
                    OnPropertyChanged(nameof(nangluc)); // BÁO CHO HỆ THỐNG BIẾT nangluc ĐÃ THAY ĐỔI
                    break;

                case "rating":
                    OnPropertyChanged(nameof(rating));  // BÁO CHO HỆ THỐNG BIẾT rating ĐÃ THAY ĐỔI
                    break;
            }
        }

        /*public void updateTag(string key, string newValue, string oldValue)
        {
            *//* UpdateTag ID: Cập nhật IDTag. ID.Tag có dạng: ID:[x.x.x.x.x];dayused:___;rating:___;nangluc:___;nguon:____; 
             Chú ý là để cập nhật ID thực sự thì phải gán IDText = value, trong phần này đã đảm nhận việc đổi Text mới cho Word rồi; *//*
            string pattern = "(" + key + ":)([^;]*)";
            var regex = Regex.Match(Tag, @pattern);
            int L = regex.Groups[2].Index, R = regex.Groups[2].Index + regex.Groups[2].Length;
            if (key == "ID")                            //Nếu cập nhật ID thì phải cập nhật Tag -> Update lên datagridview
            {
                Tag = Tag.Substring(0, L) + newValue + Tag.Substring(R);
                IDText = newValue;
            }

            //Nếu newValue và oldValue là rỗng thì xoá hết SubID ->Dùng ở lệnh deleteSubID trong _fwCommon
            if (key == "SubID" && newValue == string.Empty && oldValue == string.Empty)
                Tag = Tag.Substring(0, L) + Tag.Substring(R);

            //Nếu newValue và oldValue khác rỗng thì cập nhật lại SubID mới
            if (key == "SubID" && newValue != string.Empty && oldValue != string.Empty)
                Tag = Tag.Substring(0, L) + regex.Groups[2].Value.Replace(oldValue, newValue) + Tag.Substring(R);

            if (key == "nangluc")
            {
                Tag = Tag.Substring(0, L) + newValue + Tag.Substring(R);
                OnPropertyChanged(nameof(nangluc));      // BÁO CHO HỆ THỐNG BIẾT nangluc ĐÃ THAY ĐỔI
            }
            if (key == "rating")
            {
                Tag = Tag.Substring(0, L) + newValue + Tag.Substring(R);
                OnPropertyChanged(nameof(rating));      // BÁO CHO HỆ THỐNG BIẾT nangluc ĐÃ THAY ĐỔI
            }
            if (key == "nguon")
            {
                Tag = Tag.Substring(0, L) + newValue + Tag.Substring(R);
            }
        }*/

        /*public Word.Range rgnOfID   //Cái này có tác dụng. Nó được dùng để tìm kiếm 
        {
            get
            {
                try
                {
                    return ID.Range;
                }
                catch { return null; }
            }
        }*/

        public (int Start, int End) rgnOfID     // Khai báo Property trả về Tuple có tên
        {
            get
            {
                Word.Range rng = null;
                try
                {
                    rng = ID.Range; // Vẫn phải tạo Range để lấy thông số ; Trả về tuple với tên trường tự động khớp hoặc gán thủ công
                    return (Start: rng.Start, End: rng.End);
                }
                catch
                {
                    return (-1, -1); // Giá trị báo lỗi
                }
                finally
                {
                    // QUAN TRỌNG: Dùng xong Range là phải hủy ngay tại đây! Nhờ trả về int (value type), ta hủy range thoải mái mà không mất dữ liệu.
                    if (rng != null) Marshal.ReleaseComObject(rng);
                }
            }
        }


        //Cái này được thiết lập sau khi tạo ds câu tại fwOnForm->UpdateView() và được dùng cho lúc tạo đề FrameworkOnRibb->CreateTask() 
        public Word.Range rgnOfProblem { get; set; }
        
        public event PropertyChangedEventHandler PropertyChanged;
        protected void OnPropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
        public void Dispose()
        {
            if (ID != null)             // Giải phóng ContentControl. Đừng quên cái này, nó cũng là COM object nặng
            {
                try { Marshal.ReleaseComObject(ID); } catch { } finally { ID = null; }   //Nếu gặp lỗi, ta cứ lờ đi                
            }
        }
    }
}
