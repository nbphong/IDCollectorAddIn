using DocumentFormat.OpenXml.Office2010.Excel;
using IDCollectorAddIn;
using IDCollectorAddIn.SubFrameworks;
using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;

public class XmlProblem : INotifyPropertyChanged
{
    #region CÁC PROPERTY
    public int FileIndex { get; set; }      // Lưu chỉ số FileIndex thay vì cả đường dẫn FilePath dài tốn RAM    
    public int Type { get; set; }
    /// <summary>
    /// ID cố định từ file XML nguồn (Bất biến)
    /// </summary>
    public string SdtId { get; set; }    
    public int ChildIndex { get; set; }   // Mã w:paraId của Paragraph chứa câu hỏi
    public int IndexInFile { get; set; } // Chỉ số thứ tự câu hỏi trong file (0, 1, 2...)
    /// <summary>
    /// ID thực tế của ContentControl trên Document hiện tại do Word Interop tự cấp sau khi InsertFile.
    /// Giá trị này sẽ là string.Empty nếu câu chưa được chèn/hiển thị trên Word.
    /// </summary>
    public string CcId { get; set; } = string.Empty;
    public string IdText { get; set; }  // ID Text của ContentControl hoặc Câu <n> . Cái này dùng để tạo DisplayID hiển thị trên Dtv

    public string _Tag { get; set; }    // ĐÂY LÀ BIẾN CACHE: Nó đóng vai trò như một bản sao lưu (mirror) của Tag

    //PROPERTY HIỂN THỊ ID (Dùng cho Cột IDText trên DataGridView)
    public bool Selected { get; set; } = false;         // Cột 0
    public string DisplayID                             // Cột 1
    {
        get => ValueOf("ID");        
    }
    public string NangLuc                               // Cột 2
    {
        get => ValueOf("nangluc");
    }
    public string Rating                                // Cột 3
    {
        get => ValueOf("rating");
    }
    public string Tag               // RẤT QUAN TRỌNG, DỮ LIỆU DATAGRID CHỈ ĐƯỢC THAY ĐỔI KHI TAG THAY ĐỔI
    {
        get => _Tag;                // GET: Trả về Cache (Tốc độ C#, siêu nhanh) thay vì hỏi Word
        set
        {
            if (_Tag != value)      // SET: So sánh với Cache trước (Siêu nhanh)
            {
                try
                {
                    _Tag = value;  // Sau đó mới cập nhật biến Cache khi Word ghi thành công. Nếu làm trước, sẽ bị lỗi lệch đồng bộ                    
                    OnPropertyChanged(nameof(DisplayID));  // Thông báo Binding (Tag ĐÃ THAY ĐỔI ->Update lên Binding ngay)
                }
                catch (Exception ex)
                {
                    // Word ghi thất bại: _tagCache giữ nguyên giá trị cũ-> không cập nhật UI. Đồng thời ném lỗi để DataGridView tự Revert ô nhập
                    throw new Exception($"Không thể đồng bộ Tag vào Word: {ex.Message}", ex);
                }

            }
        }
    }
    #endregion

    #region CÁC HÀM TIỆN ÍCH TRÊN ID
    /*private bool deleteSubID(Problem p, int index, List<Problem> data)
    {
        DialogResult result = MessageBox.Show("Xoá tất cả các SubID trong câu này?", "Thông báo", MessageBoxButtons.YesNo);
        Range rgn = null;
        try
        {
            if (result == DialogResult.Yes)
            {
                rgn = rgnOfproblem(p, index, data);
                foreach (ContentControl item in rgn.ContentControls)
                    if (item != null && item.Title.StartsWith("SubID")) item.Delete();
                p.updateTag("SubID", "", "");
                return true;
            }
        }
        catch { throw; } // Nếu có lỗi, thì ném lỗi ra ngoài để debug                                
        finally { if (rgn != null) Marshal.ReleaseComObject(rgn); }

        return false;
    }*/
    public void updateTag(string key, string newValue, ContentControl cc = null, Range pRange = null)
    {
        /* UpdateTag ID: Cập nhật IDTag. ID.Tag có dạng: ID:[x.x.x.x.x];dayused:___;rating:___;nangluc:___;nguon:____; 
         Chú ý là để cập nhật ID thực sự thì phải gán IDText = value, trong phần này đã đảm nhận việc đổi Text mới cho Word rồi; */
        if (string.IsNullOrEmpty(key)) return;
                        
        /*if (key == "SubID")     // 1. Tính toán giá trị riêng cho SubID nếu cần
        {
            if (newValue == string.Empty && oldValue == string.Empty)       // Nếu newValue và oldValue là rỗng thì xoá hết SubID -> Dùng ở lệnh deleteSubID trong _fwCommon
            {
                targetValue = string.Empty;
            }
            else if (newValue != string.Empty && oldValue != string.Empty)  // Nếu newValue và oldValue khác rỗng thì cập nhật lại SubID mới
            {
                targetValue = ValueOf("SubID").Replace(oldValue, newValue);
            }
        }*/        

        // 3. Phát sự kiện thông báo UI cho các key có xử lý riêng
        switch (key)
        {
            case "ID": // Nếu cập nhật ID thì phải cập nhật Tag -> Update lên datagridview
                string oldID = this.ValueOf("ID");
                /*if (Type == 1 && !Regex.Match(newValue, @"^\[#[DĐ]S\]", RegexOptions.IgnoreCase).Success)       //Nếu ID được chuyển từ Đ-S sang dạng khác thì xoá hết SubID
                {
                    if (!deleteSubID(p, index, data))                    //Nếu người dùng ấn "No" thì trả lại ID cũ, không cập nhật Tag
                    {
                        p.IDText = oldID;                               //Lệnh gán này chỉ làm thay đổi Text của ID, không thay đổi Tag
                        return;
                    }
                }*/

                Tag = Regex.Replace(Tag, $@"\b{Regex.Escape(key)}:[^;]*", $"{key}:{newValue}");
                if (cc != null)
                {
                    cc.Tag = Tag;
                    cc.Range.Text = ValueOf("ID");
                }
                break;


                /* case "nangluc":
                     OnPropertyChanged(nameof(nangluc)); // BÁO CHO HỆ THỐNG BIẾT nangluc ĐÃ THAY ĐỔI
                     break;

                 case "rating":
                     OnPropertyChanged(nameof(rating));  // BÁO CHO HỆ THỐNG BIẾT rating ĐÃ THAY ĐỔI
                     break;*/
        }
    }
    

    
    public string ValueOf(string key)
    {
        if (string.IsNullOrEmpty(key) || string.IsNullOrEmpty(Tag)) return string.Empty;
        try
        {
            string pattern = $@"\b{Regex.Escape(key)}[ \t]*:[ \t]*([^;]*)";
            var match = Regex.Match(Tag, pattern, RegexOptions.IgnoreCase);
            return match.Success ? match.Groups[1].Value.Trim() : string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }
    #endregion
    public string UniqueKey => $"{FileIndex}|{SdtId}|{ChildIndex}";  // Key duy nhất toàn hệ thống để tra cứu tức thì

    public event PropertyChangedEventHandler PropertyChanged;
    protected void OnPropertyChanged(string propertyName)
    {
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
    }
}