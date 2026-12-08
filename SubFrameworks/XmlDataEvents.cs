using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace IDCollectorAddIn.SubFrameworks
{
    internal class XmlDataEvents
    {
        private FormXML _formXml;
        private FrameworksFormXML _fwFormXml;        
        private bool _isDisposed = false;
        
        public XmlDataEvents(FormXML formXml, FrameworksFormXML fwFormXml)
        {
            _formXml = formXml ?? throw new ArgumentNullException(nameof(formXml));
            _fwFormXml = fwFormXml ?? throw new ArgumentNullException(nameof(fwFormXml));            
        }
        public void EnableEvents()
        {
            if (_formXml == null || _formXml.IsDisposed || _formXml.DtvProblem == null) return;

            // Ép hủy trước để tránh lặp event
            _formXml.DtvProblem.CurrentCellDirtyStateChanged -= _fwFormXml.DtvProblem_CurrentCellDirtyStateChanged;            
            _formXml.DtvProblem.CellValueChanged -= _fwFormXml.DtvProblem_CellValueChanged;
            _formXml.DtvProblem.CellEnter -= _fwFormXml.DtvProblem_CellEnter;
            _formXml.DtvProblem.RowLeave -= _fwFormXml.DtvProblem_RowLeave;

            // Đăng ký các sự kiện đồng bộ chuẩn
            _formXml.DtvProblem.CurrentCellDirtyStateChanged += _fwFormXml.DtvProblem_CurrentCellDirtyStateChanged;            
            _formXml.DtvProblem.CellValueChanged += _fwFormXml.DtvProblem_CellValueChanged;
            _formXml.DtvProblem.CellEnter += _fwFormXml.DtvProblem_CellEnter;
            _formXml.DtvProblem.RowLeave += _fwFormXml.DtvProblem_RowLeave;

            // Nếu cần bắt sự kiện xóa ContentControl trên file Word:
            /*var _doc = _formXml.Doc;            
            if (_doc == null)
            {
                _doc = _formXml.Doc;
            }
            if (_doc != null)
            {
                _doc.ContentControlBeforeDelete -= Doc_ContentControlBeforeDelete;
                _doc.ContentControlBeforeDelete += Doc_ContentControlBeforeDelete;
            }*/
        }

        

        private void Doc_ContentControlBeforeDelete(Word.ContentControl OldContentControl, bool InUndoRedo)
        {
            // Bắt sự kiện người dùng tự xóa ContentControl trực tiếp trên Word
            if (OldContentControl == null || string.IsNullOrEmpty(OldContentControl.ID)) return;

            // Đồng bộ lại Selected = false cho problem tương ứng trong LstProblem
            var problem = _formXml.LstProblem?.Find(p => p.SdtId == OldContentControl.ID);
            if (problem != null)
            {
                problem.Selected = false;
                problem.SdtId = string.Empty;
                _formXml.DtvProblem.Invalidate(); // Làm mới hiển thị trên Grid
            }
        }
       

        public void DisableEvents()
        {
            if (_formXml != null && !_formXml.IsDisposed)
            {
                if (_formXml.DtvProblem != null)
                {
                    _formXml.DtvProblem.CurrentCellDirtyStateChanged -= _fwFormXml.DtvProblem_CurrentCellDirtyStateChanged;                    
                    _formXml.DtvProblem.CellValueChanged -= _fwFormXml.DtvProblem_CellValueChanged;
                    _formXml.DtvProblem.CellEnter -= _fwFormXml.DtvProblem_CellEnter;
                    _formXml.DtvProblem.RowLeave -= _fwFormXml.DtvProblem_RowLeave;

                }

                /*try
                {
                    if (_doc != null)
                    {
                        _doc.ContentControlBeforeDelete -= Doc_ContentControlBeforeDelete;
                    }
                }
                catch { }*/
            }
        }

        public void Dispose()
        {
            if (_isDisposed) return;
            DisableEvents();
            //_doc = null;
            _formXml = null;
            _isDisposed = true;
            GC.SuppressFinalize(this);
        }
    }
}
