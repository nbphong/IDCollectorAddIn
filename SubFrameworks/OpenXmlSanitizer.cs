using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security;
using System.Text;
using WpDocProperties = DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties;
using VmlOleObject = DocumentFormat.OpenXml.Vml.Office.OleObject;

namespace IDCollectorAddIn.SubFrameworks
{
    
    /// <summary>
    /// Trạm chuẩn hóa, làm sạch cấu trúc OpenXML và kiểm định Schema cho toàn bộ dự án:
    /// - Bóc vỏ smartTag (kèm tái định kiểu Run/OfficeMath), hyperlink (gỡ màu xanh gạch chân), Track Changes (ins/moveTo).
    /// - Loại bỏ smartTagType, del/moveFrom/*PrChange, proofErr, permStart/End, bookmark (cả cấp Body), tham chiếu mồ côi, sdt placeholder.
    /// - Tái cấp phát ID duy nhất cho đồ họa (wp:docPr/@id) và đoạn văn (w14:paraId).
    /// - Kiểm định Schema bằng OpenXmlValidator hỗ trợ cơ chế Rollback tự động.
    /// </summary>
    public static class OpenXmlSanitizer
    {
        // Khai báo chuẩn của toàn bộ hệ sinh thái Microsoft Office (2007 -> 365) dùng để tái định kiểu thẻ con của <w:smartTag>
        private const string StandardOfficeNamespaces =
            "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
            "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
            "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" " +
            "xmlns:v=\"urn:schemas-microsoft-com:vml\" " +
            "xmlns:o=\"urn:schemas-microsoft-com:office:office\" " +
            "xmlns:w10=\"urn:schemas-microsoft-com:office:word\" " +
            "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
            "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" " +
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
            "xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" " +
            "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" " +
            "xmlns:wpc=\"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas\" " +
            "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" " +
            "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" " +
            "xmlns:wpi=\"http://schemas.microsoft.com/office/word/2010/wordprocessingInk\" " +
            "xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\" " +
            "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" " +
            "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" " +
            "xmlns:w16se=\"http://schemas.microsoft.com/office/word/2015/wordml/symex\" " +
            "xmlns:w16cid=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\" " +
            "xmlns:w16=\"http://schemas.microsoft.com/office/word/2018/wordml\" " +
            "xmlns:w16cex=\"http://schemas.microsoft.com/office/word/2018/wordml/cex\" " +
            "xmlns:w16sdtdh=\"http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash\" " +
            "xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\" " +
            "xmlns:cx1=\"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex\"";

        #region 1. API CÔNG KHAI - LÀM SẠCH CẤU TRÚC XML

        /// <summary>
        /// Làm sạch toàn diện một WordprocessingDocument khi nạp lên RAM (dùng trong StandardizeSourceFile)
        /// </summary>
        public static bool SanitizeDocument(WordprocessingDocument doc, bool removeAllBookmarks = true, bool forceRemoveNotes = false)
        {
            if (doc?.MainDocumentPart == null) return false;
            bool changed = false;

            var mainPart = doc.MainDocumentPart;
            
            // Chỉ xóa Footnote/Endnote/Comment reference nếu bị ép xóa hoặc file gốc không có Part tương ứng
            bool removeFootnotes = forceRemoveNotes || mainPart.FootnotesPart == null;
            bool removeEndnotes = forceRemoveNotes || mainPart.EndnotesPart == null;
            bool removeComments = mainPart.WordprocessingCommentsPart == null;

            // 1. Xóa <w:smartTagType> trong settings.xml
            var settings = mainPart.DocumentSettingsPart?.Settings;
            if (settings != null)
            {
                var smartTagTypes = settings.ChildElements
                    .Where(e => string.Equals(e.LocalName, "smartTagType", StringComparison.OrdinalIgnoreCase))
                    .ToList();

                if (smartTagTypes.Count > 0)
                {
                    foreach (var stt in smartTagTypes) stt.Remove();
                    settings.Save();
                    changed = true;
                }
            }

            // 2. Làm sạch Body chính (quét cả các thẻ đánh dấu đứng trực tiếp dưới <w:body>)
            var body = mainPart.Document?.Body;
            if (body != null && SanitizeElement(body, removeAllBookmarks, removeComments, removeFootnotes, removeEndnotes))
            {
                changed = true;
            }

            // 3. Làm sạch Header, Footer, Footnotes, Endnotes
            foreach (var hp in mainPart.HeaderParts)
            {
                if (hp.Header != null && SanitizeElement(hp.Header, removeAllBookmarks, removeComments, removeFootnotes, removeEndnotes))
                {
                    hp.Header.Save();
                    changed = true;
                }
            }
            foreach (var fp in mainPart.FooterParts)
            {
                if (fp.Footer != null && SanitizeElement(fp.Footer, removeAllBookmarks, removeComments, removeFootnotes, removeEndnotes))
                {
                    fp.Footer.Save();
                    changed = true;
                }
            }
            if (mainPart.FootnotesPart?.Footnotes != null &&
                SanitizeElement(mainPart.FootnotesPart.Footnotes, removeAllBookmarks, removeComments, removeFootnotes: false, removeEndnotes: false))
            {
                mainPart.FootnotesPart.Footnotes.Save();
                changed = true;
            }
            if (mainPart.EndnotesPart?.Endnotes != null &&
                SanitizeElement(mainPart.EndnotesPart.Endnotes, removeAllBookmarks, removeComments, removeFootnotes: false, removeEndnotes: false))
            {
                mainPart.EndnotesPart.Endnotes.Save();
                changed = true;
            }

            return changed;
        }

        /// <summary>
        /// Làm sạch danh sách phần tử cấp Body của một câu hỏi tách rời (dùng trong UpdateBodyProblemFromFile).
        /// Xử lý triệt để cả các thẻ biên đứng trực tiếp dưới &lt;w:body&gt; như bookmarkStart/End, permStart/End...
        /// </summary>
        public static bool SanitizeElements(List<OpenXmlElement> elements, bool removeAllBookmarks = true, bool removeOrphanedNotes = true)
        {
            if (elements == null || elements.Count == 0) return false;
            bool anyChanged = false;

            // 1. Gỡ bỏ trực tiếp các thẻ đánh dấu đứng ở cấp con trực tiếp của <w:body>
            int removedTopLevel = elements.RemoveAll(el =>
                el == null || IsRemovableTopLevelMarker(
                    el,
                    removeAllBookmarks: removeAllBookmarks,
                    removeComments: true,
                    removeFootnotes: removeOrphanedNotes,
                    removeEndnotes: removeOrphanedNotes));

            if (removedTopLevel > 0) anyChanged = true;

            // 2. Nếu giữ bookmark thường, vẫn quét toàn bộ List để xóa _GoBack và bookmark lẻ cặp
            if (!removeAllBookmarks && CleanListBookmarks(elements))
            {
                anyChanged = true;
            }

            // 3. Làm sạch cây thẻ con bên trong từng phần tử (Paragraph, Table, SdtBlock...)
            foreach (var el in elements)
            {
                if (SanitizeElement(el,removeAllBookmarks: removeAllBookmarks, removeComments: true, removeFootnotes: removeOrphanedNotes, removeEndnotes: removeOrphanedNotes))
                {
                    anyChanged = true;
                }
            }

            return anyChanged;
        }

        /// <summary>
        /// Làm sạch một cây phần tử XML theo đúng thứ tự: bóc vỏ trước -> xóa thẻ nhiễu sau
        /// </summary>
        public static bool SanitizeElement(OpenXmlElement root, bool removeAllBookmarks = true, bool removeComments = true, bool removeFootnotes = true, bool removeEndnotes = true)
        {
            if (root == null) return false;
            bool changed = false;

            // Bước 1: Bóc vỏ <w:smartTag> & tái định kiểu thẻ con về Run/OfficeMath chuẩn
            if (UnwrapSmartTags(root)) changed = true;

            // Bước 2: Dọn Track Changes (xóa <w:del>/<w:moveFrom>/*PrChange, bóc vỏ <w:ins>/<w:moveTo>)
            if (CleanTrackChanges(root)) changed = true;

            // Bước 3: Bóc vỏ <w:hyperlink> và gỡ style màu xanh gạch chân
            if (UnwrapHyperlinks(root)) changed = true;

            // Bước 4: Xóa thẻ kiểm tra chính tả <w:proofErr> và khóa vùng <w:permStart>/<w:permEnd>
            if (RemoveProofAndPermissions(root)) changed = true;

            // Bước 5: Xóa bookmark (_GoBack, bookmark mồ côi hoặc toàn bộ bookmark)
            if (CleanBookmarks(root, removeAllBookmarks)) changed = true;

            // Bước 6: Xóa tham chiếu Comment / Footnote / Endnote mồ côi
            if (RemoveOrphanedReferences(root, removeComments, removeFootnotes, removeEndnotes)) changed = true;

            // Bước 7: Xóa <w:placeholder> / <w:showingPlcHdr> trong <w:sdtPr>
            if (CleanSdtPlaceholders(root)) changed = true;

            return changed;
        }
        
        #endregion

        #region 2. TÁI CẤP PHÁT ID DUY NHẤT (WP:DOCPR, W14:PARAID, VML/MATHTYPE, SDTID)

        private const string VmlNamespace = "urn:schemas-microsoft-com:vml";
        private const string OfficeVmlNamespace = "urn:schemas-microsoft-com:office:office";

        /// <summary>
        /// Đảm bảo mọi ID cấp tài liệu trong newElements đều hợp lệ và không trùng với phần còn lại của targetDocumentBody:
        /// - DrawingML: wp:docPr/@id
        /// - Paragraph / TableRow: w14:paraId
        /// - VML &amp; MathType OLE: v:shapetype/@id (+ v:shape/@type), v:shape/@id (+ o:spid &amp; o:OLEObject/@ShapeID), o:OLEObject/@ObjectID
        /// - ContentControl phụ: w:sdtPr/w:id (SdtId gốc của câu hỏi không bị ảnh hưởng vì node cũ đã được xóa khỏi targetDocumentBody trước khi gọi)
        /// </summary>
        public static void ReindexUniqueIds(IEnumerable<OpenXmlElement> newElements, OpenXmlElement targetDocumentBody)
        {
            if (newElements == null || targetDocumentBody == null) return;

            var allNewNodes = newElements.Where(r => r != null).SelectMany(r => new[] { r }.Concat(r.Descendants())).ToList();

            if (allNewNodes.Count == 0) return;

            ReindexDrawingAndParaIds(allNewNodes, targetDocumentBody);
            ReindexVmlAndOleIds(allNewNodes, targetDocumentBody);
            ReindexDuplicateSdtIds(allNewNodes, targetDocumentBody);
        }

        private static void ReindexDrawingAndParaIds(List<OpenXmlElement> allNewNodes, OpenXmlElement targetDocumentBody)
        {
            var usedDocPrIds = new HashSet<uint>();
            foreach (var docPr in targetDocumentBody.Descendants<WpDocProperties>())
            {
                if (docPr.Id != null && docPr.Id.HasValue)
                    usedDocPrIds.Add(docPr.Id.Value);
            }

            var usedParaIds = new HashSet<uint>();
            foreach (var p in targetDocumentBody.Descendants<Paragraph>())
            {
                if (TryParseValidParaId(p.ParagraphId?.Value, out uint val))
                    usedParaIds.Add(val);
            }
            foreach (var tr in targetDocumentBody.Descendants<TableRow>())
            {
                if (TryParseValidParaId(tr.ParagraphId?.Value, out uint val))
                    usedParaIds.Add(val);
            }

            uint nextDocPrId = 1;
            uint nextParaId = 0x10000001;

            foreach (var node in allNewNodes)
            {
                if (node is WpDocProperties docPr)
                {
                    while (usedDocPrIds.Contains(nextDocPrId))
                        nextDocPrId++;

                    docPr.Id = new UInt32Value(nextDocPrId);
                    usedDocPrIds.Add(nextDocPrId);
                    nextDocPrId++;
                }
                else if (node is Paragraph p && p.ParagraphId != null && !string.IsNullOrEmpty(p.ParagraphId.Value))
                {
                    if (!TryParseValidParaId(p.ParagraphId.Value, out uint curVal) || usedParaIds.Contains(curVal))
                    {
                        uint freshId = AllocateNextParaId(usedParaIds, ref nextParaId);
                        p.ParagraphId = new HexBinaryValue(freshId.ToString("X8", CultureInfo.InvariantCulture));
                    }
                    else
                    {
                        usedParaIds.Add(curVal);
                    }
                }
                else if (node is TableRow tr && tr.ParagraphId != null && !string.IsNullOrEmpty(tr.ParagraphId.Value))
                {
                    if (!TryParseValidParaId(tr.ParagraphId.Value, out uint curVal) || usedParaIds.Contains(curVal))
                    {
                        uint freshId = AllocateNextParaId(usedParaIds, ref nextParaId);
                        tr.ParagraphId = new HexBinaryValue(freshId.ToString("X8", CultureInfo.InvariantCulture));
                    }
                    else
                    {
                        usedParaIds.Add(curVal);
                    }
                }
            }
        }

        /// <summary>
        /// Tái cấp phát toàn bộ ID của VML (v:shapetype, v:shape, v:group, v:rect...) và đồng bộ o:OLEObject (MathType)
        /// </summary>
        private static void ReindexVmlAndOleIds(List<OpenXmlElement> allNewNodes, OpenXmlElement targetDocumentBody)
        {
            var usedVmlIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var usedOleObjectIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var el in targetDocumentBody.Descendants())
            {
                if (string.Equals(el.NamespaceUri, VmlNamespace, StringComparison.Ordinal))
                {
                    string id = GetAttributeValue(el, "id", string.Empty);
                    if (!string.IsNullOrEmpty(id)) usedVmlIds.Add(id);

                    string spid = GetAttributeValue(el, "spid", OfficeVmlNamespace);
                    if (!string.IsNullOrEmpty(spid)) usedVmlIds.Add(spid);
                }
                else if (el is VmlOleObject ole && !string.IsNullOrEmpty(ole.ObjectId?.Value))
                {
                    usedOleObjectIds.Add(ole.ObjectId.Value);
                }
            }

            // Bước 1: Xử lý trùng <v:shapetype id="_x0000_t75"> và đồng bộ thuộc tính type="#..." trên các v:shape đi kèm
            var shapetypeGlobalMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            int nextTypeNum = 1000;

            foreach (var st in allNewNodes.
                Where(e => string.Equals(e.NamespaceUri, VmlNamespace, StringComparison.Ordinal) && string.Equals(e.LocalName, "shapetype", StringComparison.Ordinal)))
            {
                string oldId = GetAttributeValue(st, "id", string.Empty);
                if (string.IsNullOrEmpty(oldId)) continue;

                if (usedVmlIds.Contains(oldId))
                {
                    string newId;
                    do { newId = $"_x0000_t{nextTypeNum++}"; }
                    while (usedVmlIds.Contains(newId));

                    usedVmlIds.Add(newId);
                    SetAttributeValue(st, string.Empty, "id", string.Empty, newId);
                    shapetypeGlobalMap[oldId] = newId;

                    // Cập nhật ngay các v:shape nằm cùng thẻ cha (<w:object> hoặc <w:pict>) với shapetype này
                    if (st.Parent != null)
                    {
                        foreach (var sibling in st.Parent.Descendants())
                        {
                            if (!string.Equals(sibling.NamespaceUri, VmlNamespace, StringComparison.Ordinal)) continue;
                            string typeAttr = GetAttributeValue(sibling, "type", string.Empty);
                            if (string.Equals(typeAttr, "#" + oldId, StringComparison.OrdinalIgnoreCase) ||
                                string.Equals(typeAttr, oldId, StringComparison.OrdinalIgnoreCase))
                            {
                                SetAttributeValue(sibling, string.Empty, "type", string.Empty, "#" + newId);
                            }
                        }
                    }
                }
                else
                {
                    usedVmlIds.Add(oldId);
                }
            }

            // Đồng bộ nốt các v:shape khác trong cùng câu hỏi tham chiếu tới shapetype vừa đổi tên
            if (shapetypeGlobalMap.Count > 0)
            {
                foreach (var vmlEl in allNewNodes.Where(e => string.Equals(e.NamespaceUri, VmlNamespace, StringComparison.Ordinal)))
                {
                    string typeAttr = GetAttributeValue(vmlEl, "type", string.Empty);
                    if (string.IsNullOrEmpty(typeAttr)) continue;

                    string refKey = typeAttr.StartsWith("#", StringComparison.Ordinal) ? typeAttr.Substring(1) : typeAttr;
                    if (shapetypeGlobalMap.TryGetValue(refKey, out string mappedTypeId))
                    {
                        SetAttributeValue(vmlEl, string.Empty, "type", string.Empty, "#" + mappedTypeId);
                    }
                }
            }

            // Bước 2: Xử lý trùng id của mọi phần tử VML còn lại (v:shape, v:group, v:rect...) & đồng bộ o:OLEObject/@ShapeID
            var shapeGlobalMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            int nextShapeNum = 1025;

            foreach (var vmlEl in allNewNodes.Where(e =>
                string.Equals(e.NamespaceUri, VmlNamespace, StringComparison.Ordinal) &&
                !string.Equals(e.LocalName, "shapetype", StringComparison.Ordinal)))
            {
                string oldId = GetAttributeValue(vmlEl, "id", string.Empty);
                if (string.IsNullOrEmpty(oldId)) continue;

                if (usedVmlIds.Contains(oldId))
                {
                    string prefix = oldId.StartsWith("_x0000_s", StringComparison.OrdinalIgnoreCase) ? "_x0000_s" : "_x0000_i";

                    string newId;
                    do { newId = prefix + nextShapeNum++; }
                    while (usedVmlIds.Contains(newId));

                    usedVmlIds.Add(newId);
                    SetAttributeValue(vmlEl, string.Empty, "id", string.Empty, newId);
                    shapeGlobalMap[oldId] = newId;

                    // Đồng bộ thuộc tính o:spid nếu trùng với oldId
                    string oldSpid = GetAttributeValue(vmlEl, "spid", OfficeVmlNamespace);
                    if (!string.IsNullOrEmpty(oldSpid) && string.Equals(oldSpid, oldId, StringComparison.OrdinalIgnoreCase))
                    {
                        SetAttributeValue(vmlEl, "o", "spid", OfficeVmlNamespace, newId);
                    }

                    // QUAN TRỌNG CHO MATHTYPE: Cập nhật ngay o:OLEObject/@ShapeID trong cùng <w:object>
                    if (vmlEl.Parent is EmbeddedObject parentObj)
                    {
                        foreach (var ole in parentObj.Descendants<VmlOleObject>())
                        {
                            if (string.Equals(ole.ShapeId?.Value, oldId, StringComparison.OrdinalIgnoreCase)) ole.ShapeId = newId;
                        }
                    }
                }
                else
                {
                    usedVmlIds.Add(oldId);
                }
            }

            // Bước 3: Kiểm tra o:OLEObject (fallback ShapeID + chống trùng ObjectID)
            var oleRnd = new Random(Guid.NewGuid().GetHashCode());
            foreach (var ole in allNewNodes.OfType<VmlOleObject>())
            {
                string shapeId = ole.ShapeId?.Value;
                if (!string.IsNullOrEmpty(shapeId) && shapeGlobalMap.TryGetValue(shapeId, out string mappedShapeId))
                {
                    // Chỉ áp dụng fallback nếu trong cùng <w:object> chưa có sẵn v:shape mang đúng shapeId này
                    bool hasLocalMatch = ole.Parent != null && ole.Parent.Descendants().Any(e =>
                        string.Equals(e.NamespaceUri, VmlNamespace, StringComparison.Ordinal) &&
                        string.Equals(GetAttributeValue(e, "id", string.Empty), shapeId, StringComparison.OrdinalIgnoreCase));

                    if (!hasLocalMatch)
                        ole.ShapeId = mappedShapeId;
                }

                string objId = ole.ObjectId?.Value;
                if (!string.IsNullOrEmpty(objId))
                {
                    if (usedOleObjectIds.Contains(objId))
                    {
                        string newObjId;
                        do { newObjId = $"_{oleRnd.Next(1000000000, int.MaxValue)}"; }
                        while (usedOleObjectIds.Contains(newObjId));

                        ole.ObjectId = newObjId;
                        usedOleObjectIds.Add(newObjId);
                    }
                    else
                    {
                        usedOleObjectIds.Add(objId);
                    }
                }
            }
        }

        /// <summary>
        /// Chống trùng SdtId cho các ContentControl phụ (nếu người dùng copy-paste nhầm SDT khi sửa trên Word)
        /// </summary>
        private static void ReindexDuplicateSdtIds(List<OpenXmlElement> allNewNodes, OpenXmlElement targetDocumentBody)
        {
            var usedSdtIds = new HashSet<int>();
            foreach (var idElem in targetDocumentBody.Descendants<SdtId>())
            {
                if (idElem.Val != null && idElem.Val.HasValue)
                    usedSdtIds.Add(idElem.Val.Value);
            }

            var rnd = new Random(Guid.NewGuid().GetHashCode());
            foreach (var sdtId in allNewNodes.OfType<SdtId>())
            {
                if (sdtId.Val == null || !sdtId.Val.HasValue) continue;

                int val = sdtId.Val.Value;
                if (usedSdtIds.Contains(val))
                {
                    int freshId;
                    do { freshId = rnd.Next(10000000, int.MaxValue); }
                    while (usedSdtIds.Contains(freshId));

                    sdtId.Val = freshId;
                    usedSdtIds.Add(freshId);
                }
                else
                {
                    usedSdtIds.Add(val);
                }
            }
        }

        private static string GetAttributeValue(OpenXmlElement elem, string localName, string namespaceUri)
        {
            if (elem == null) return null;
            foreach (var attr in elem.GetAttributes())
            {
                if (string.Equals(attr.LocalName, localName, StringComparison.Ordinal) &&
                    string.Equals(attr.NamespaceUri ?? string.Empty, namespaceUri ?? string.Empty, StringComparison.Ordinal))
                {
                    return attr.Value;
                }
            }
            return null;
        }

        private static void SetAttributeValue(OpenXmlElement elem, string defaultPrefix, string localName, string namespaceUri, string newValue)
        {
            if (elem == null) return;
            string actualPrefix = defaultPrefix ?? string.Empty;

            foreach (var attr in elem.GetAttributes())
            {
                if (string.Equals(attr.LocalName, localName, StringComparison.Ordinal) &&
                    string.Equals(attr.NamespaceUri ?? string.Empty, namespaceUri ?? string.Empty, StringComparison.Ordinal))
                {
                    actualPrefix = attr.Prefix ?? string.Empty;
                    break;
                }
            }

            elem.SetAttribute(new OpenXmlAttribute(actualPrefix, localName, namespaceUri ?? string.Empty, newValue));
        }

        private static bool TryParseValidParaId(string hex, out uint value)
        {
            value = 0;
            if (string.IsNullOrWhiteSpace(hex) || hex.Length != 8) return false;
            if (!uint.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out value))
                return false;

            // Theo chuẩn MS-DOCX: paraId phải nằm trong khoảng (0x00000000, 0x80000000)
            return value > 0 && value < 0x80000000u;
        }

        private static uint AllocateNextParaId(HashSet<uint> usedParaIds, ref uint cursor)
        {
            while (usedParaIds.Contains(cursor) || cursor == 0 || cursor >= 0x80000000u)
            {
                cursor++;
                if (cursor >= 0x7FFFFFFEu) cursor = 1;
            }
            uint allocated = cursor;
            usedParaIds.Add(allocated);
            cursor++;
            return allocated;
        }

        #endregion

        #region 3. KIỂM ĐỊNH SCHEMA & HỖ TRỢ ROLLBACK (VALIDATOR)

        /// <summary>
        /// Kiểm định toàn bộ gói WordprocessingDocument theo chuẩn Office chỉ định
        /// </summary>
        public static bool ValidateDocument(WordprocessingDocument doc, out List<ValidationErrorInfo> errors, FileFormatVersions version = FileFormatVersions.Office2016)
        {
            errors = new List<ValidationErrorInfo>();
            if (doc == null) return false;

            var validator = new OpenXmlValidator(version);
            errors = validator.Validate(doc).ToList();
            return errors.Count == 0;
        }

        /// <summary>
        /// Kiểm định gói sandboxDoc trước khi Commit vào RAM.
        /// - ignorePreExistingErrors = false (mặc định): Yêu cầu sandboxDoc sạch 100% (0 lỗi Schema).
        /// - ignorePreExistingErrors = true: Chỉ chặn và Rollback nếu thao tác sửa làm phát sinh lỗi MỚI so với baselineDoc.
        /// </summary>
        public static bool ValidateBeforeCommit(WordprocessingDocument baselineDoc, WordprocessingDocument sandboxDoc,
            out List<ValidationErrorInfo> blockingErrors, bool ignorePreExistingErrors = false, FileFormatVersions version = FileFormatVersions.Office2016)
        {
            blockingErrors = new List<ValidationErrorInfo>();
            if (sandboxDoc == null) return false;

            var validator = new OpenXmlValidator(version);
            var sandboxErrors = validator.Validate(sandboxDoc).ToList();

            // Trường hợp lý tưởng (99%): sạch hoàn toàn -> Commit ngay chỉ với 1 lần Validate
            if (sandboxErrors.Count == 0) return true;

            if (!ignorePreExistingErrors || baselineDoc == null)
            {
                blockingErrors = sandboxErrors;
                return false;
            }

            // So sánh số lượng từng chữ ký lỗi với file trước khi sửa để chỉ chặn các lỗi MỚI phát sinh
            var baselineCounts = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (var err in validator.Validate(baselineDoc))
            {
                string sig = BuildErrorSignature(err);
                baselineCounts[sig] = baselineCounts.TryGetValue(sig, out int c) ? c + 1 : 1;
            }

            var seenSandboxCounts = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (var err in sandboxErrors)
            {
                string sig = BuildErrorSignature(err);
                int curCount = seenSandboxCounts.TryGetValue(sig, out int c) ? c + 1 : 1;
                seenSandboxCounts[sig] = curCount;

                int allowed = baselineCounts.TryGetValue(sig, out int b) ? b : 0;
                if (curCount > allowed)
                {
                    blockingErrors.Add(err);
                }
            }

            return blockingErrors.Count == 0;
        }

        /// <summary>
        /// Định dạng danh sách lỗi Schema thành chuỗi dễ đọc để hiển thị hoặc ghi log khi Rollback
        /// </summary>
        public static string FormatValidationErrors(IEnumerable<ValidationErrorInfo> errors, int maxCount = 3)
        {
            if (errors == null) return string.Empty;
            var list = errors.ToList();
            if (list.Count == 0) return string.Empty;

            var sb = new StringBuilder();
            int limit = Math.Min(list.Count, maxCount);
            for (int i = 0; i < limit; i++)
            {
                var err = list[i];
                sb.AppendLine($"[{i + 1}] {err.Description}");
                if (!string.IsNullOrEmpty(err.Path?.XPath)) sb.AppendLine($"    Path: {err.Path.XPath}");
            }

            if (list.Count > maxCount) sb.AppendLine($"... và còn {list.Count - maxCount} lỗi Schema khác.");

            return sb.ToString().Trim();
        }

        private static string BuildErrorSignature(ValidationErrorInfo err)
        {
            string partUri = err.Part?.Uri?.ToString() ?? string.Empty;
            return $"{partUri}|{(int)err.ErrorType}|{err.Description}";
        }

        #endregion

        #region 4. XỬ LÝ SMARTTAG & TÁI ĐỊNH KIỂU THẺ CON

        private static bool UnwrapSmartTags(OpenXmlElement root)
        {
            var smartTags = root.Descendants().Where(e => string.Equals(e.LocalName, "smartTag", StringComparison.OrdinalIgnoreCase)).ToList();
            if (smartTags.Count == 0) return false;

            // root.Descendants() luôn trả về danh sách theo thứ tự từ trên xuống dưới (thẻ cha đứng trước thẻ con). Do đó khi chạy vòng lặp ngược
            // thì với các smartTag lồng nhau, thẻ con sẽ được xét trước. Với mỗi thẻ con (<w:r>, <m:oMath>...) trong smartTag, ta đẩy ra đặt ngay phía trước <w:smartTag> 
            // Thao tác này tựa như việc xóa node trung gian trong cây EulerTour. Cuối cùng tất cả đều gom đủ vào 1 thẻ smartTag cha cấp cao nhất và đẩy nó ra ngoài
            for (int i = smartTags.Count - 1; i >= 0; i--)
            {
                var st = smartTags[i];
                var parent = st.Parent;
                if (parent == null) continue;
                bool isOutermost = !(parent is OpenXmlUnknownElement) || !string.Equals(parent.LocalName, "smartTag", StringComparison.OrdinalIgnoreCase);

                // Xử lý 1 smartTag con, lọc bỏ thẻ thuộc tính <w:smartTagPr>, rồi mới xóa cái vỏ <w:smartTag> rỗng.
                foreach (var child in st.ChildElements.ToList())
                {
                    child.Remove();
                    if (string.Equals(child.LocalName, "smartTagPr", StringComparison.OrdinalIgnoreCase)) continue;

                    // Nếu isOutermost==true (thẻ parent không còn là smartTag) thì parse lại chuỗi XML bằng hàm RehydrateAsStronglyTyped
                    // Ngược lại, vẫn chưa thoát ra được smartTag cấp cao nhất thì nodeToInsert = biến child hiện tại. Ta chèn chính nó vào trước nó rồi xóa nó đi
                    OpenXmlElement nodeToInsert = isOutermost ? RehydrateAsStronglyTyped(child, st) : child;
                    parent.InsertBefore(nodeToInsert, st);
                }
                st.Remove();
            }
            return true;
        }

        private static OpenXmlElement RehydrateAsStronglyTyped(OpenXmlElement unknownChild, OpenXmlElement smartTagNode)
        {
            if (!(unknownChild is OpenXmlUnknownElement)) return unknownChild;

            var sb = new StringBuilder();
            sb.Append("<w:p ").Append(StandardOfficeNamespaces);

            // Bổ sung thêm các khai báo cục bộ trên chính smartTag hoặc các thẻ cha (nếu có namespace lạ từ add-in ngoài)
            foreach (var ancestor in smartTagNode.Ancestors().Concat(new[] { smartTagNode }))
            {
                foreach (var ns in ancestor.NamespaceDeclarations)
                {
                    if (!string.IsNullOrEmpty(ns.Key) &&
                        StandardOfficeNamespaces.IndexOf($"xmlns:{ns.Key}=", StringComparison.Ordinal) < 0)
                    {
                        sb.Append($" xmlns:{ns.Key}=\"{SecurityElement.Escape(ns.Value)}\"");
                    }
                }
            }

            sb.Append(">").Append(unknownChild.OuterXml).Append("</w:p>");

            try
            {
                var tempP = new Paragraph(sb.ToString());
                var typedChild = tempP.FirstChild;
                if (typedChild != null && !(typedChild is OpenXmlUnknownElement))
                {
                    typedChild.Remove();
                    return typedChild;
                }
            }
            catch
            {
                // Giữ nguyên node nếu cấu trúc không thuộc phạm vi con trực tiếp của Paragraph
            }
            return unknownChild;
        }

        #endregion

        #region 5. DỌN HYPERLINK, TRACK CHANGES, BOOKMARK & THẺ NHIỄU SCHEMA

        private static bool UnwrapHyperlinks(OpenXmlElement root)
        {
            var hyperlinks = root.Descendants<Hyperlink>().ToList();
            if (hyperlinks.Count == 0) return false;

            for (int i = hyperlinks.Count - 1; i >= 0; i--)
            {
                var hl = hyperlinks[i];
                var parent = hl.Parent;
                if (parent == null) continue;

                foreach (var child in hl.ChildElements.ToList())
                {
                    child.Remove();

                    // Gỡ style "Hyperlink" (màu xanh gạch chân), giữ nguyên phông, cỡ chữ, đậm/nghiêng
                    foreach (var rStyle in child.Descendants<RunStyle>()
                        .Where(rs => string.Equals(rs.Val?.Value, "Hyperlink", StringComparison.OrdinalIgnoreCase)).ToList())
                    {
                        rStyle.Remove();
                    }
                    parent.InsertBefore(child, hl);
                }
                hl.Remove();
            }
            return true;
        }

        private static bool CleanTrackChanges(OpenXmlElement root)
        {
            bool changed = false;
            var toRemove = root.Descendants().Where(e =>
                e is DeletedRun || e is MoveFromRun || e is MoveFromRangeStart || e is MoveFromRangeEnd || e is MoveToRangeStart ||
                e is MoveToRangeEnd || e is RunPropertiesChange || e is ParagraphPropertiesChange || e is TablePropertiesChange ||
                e is TableRowPropertiesChange || e is TableCellPropertiesChange || e is SectionPropertiesChange).ToList();

            if (toRemove.Count > 0)
            {
                foreach (var item in toRemove) item.Remove();
                changed = true;
            }
            var wrappers = root.Descendants().Where(e => e is InsertedRun || e is MoveToRun).ToList();

            if (wrappers.Count > 0)
            {
                for (int i = wrappers.Count - 1; i >= 0; i--)
                {
                    var wrapper = wrappers[i];
                    var parent = wrapper.Parent;
                    if (parent == null) continue;

                    foreach (var child in wrapper.ChildElements.ToList())
                    {
                        child.Remove();
                        parent.InsertBefore(child, wrapper);
                    }
                    wrapper.Remove();
                }
                changed = true;
            }
            return changed;
        }

        private static bool RemoveProofAndPermissions(OpenXmlElement root)
        {
            var targets = root.Descendants().Where(e => e is ProofError || e is PermStart || e is PermEnd).ToList();

            if (targets.Count == 0) return false;

            foreach (var item in targets) item.Remove();
            return true;
        }

        private static bool IsRemovableTopLevelMarker(OpenXmlElement el, bool removeAllBookmarks, bool removeComments, bool removeFootnotes, bool removeEndnotes)
        {
            if (el is SectionProperties) return true;
            if (el is ProofError || el is PermStart || el is PermEnd) return true;
            if (el is MoveFromRangeStart || el is MoveFromRangeEnd || el is MoveToRangeStart || el is MoveToRangeEnd) return true;
            
            if (removeAllBookmarks && (el is BookmarkStart || el is BookmarkEnd)) return true;
            if (removeComments && (el is CommentRangeStart || el is CommentRangeEnd || el is CommentReference)) return true;
            if (removeFootnotes && el is FootnoteReference) return true;
            if (removeEndnotes && el is EndnoteReference) return true;

            return false;
        }

        private static bool CleanListBookmarks(List<OpenXmlElement> elements)
        {
            var allNodes = elements.SelectMany(e => new[] { e }.Concat(e.Descendants())).ToList();

            var starts = allNodes.OfType<BookmarkStart>().ToList();
            var ends = allNodes.OfType<BookmarkEnd>().ToList();
            if (starts.Count == 0 && ends.Count == 0) return false;

            var goBackIds = new HashSet<string>(
                starts.Where(b => string.Equals(b.Name?.Value, "_GoBack", StringComparison.OrdinalIgnoreCase))
                      .Select(b => b.Id?.Value)
                      .Where(id => id != null));

            var startIds = new HashSet<string>(starts.Select(b => b.Id?.Value).Where(id => id != null && !goBackIds.Contains(id)));
            var endIds = new HashSet<string>(ends.Select(b => b.Id?.Value).Where(id => id != null && !goBackIds.Contains(id)));

            var toRemove = new HashSet<OpenXmlElement>();
            foreach (var bs in starts)
            {
                string id = bs.Id?.Value;
                if (id == null || goBackIds.Contains(id) || !endIds.Contains(id))
                    toRemove.Add(bs);
            }
            foreach (var be in ends)
            {
                string id = be.Id?.Value;
                if (id == null || goBackIds.Contains(id) || !startIds.Contains(id))
                    toRemove.Add(be);
            }

            if (toRemove.Count == 0) return false;

            elements.RemoveAll(e => toRemove.Contains(e));
            foreach (var node in toRemove)
            {
                if (node.Parent != null) node.Remove();
            }
            return true;
        }

        private static bool CleanBookmarks(OpenXmlElement root, bool removeAllBookmarks)
        {
            bool changed = false;

            if (removeAllBookmarks)
            {
                var allBookmarks = root.Descendants().Where(e =>
                    e is BookmarkStart || e is BookmarkEnd).ToList();

                if (allBookmarks.Count > 0)
                {
                    foreach (var bm in allBookmarks) bm.Remove();
                    changed = true;
                }
                return changed;
            }

            var goBackIds = new HashSet<string>(
                root.Descendants<BookmarkStart>()
                    .Where(b => string.Equals(b.Name?.Value, "_GoBack", StringComparison.OrdinalIgnoreCase))
                    .Select(b => b.Id?.Value)
                    .Where(id => id != null));

            foreach (var bs in root.Descendants<BookmarkStart>().Where(b => b.Id?.Value != null && goBackIds.Contains(b.Id.Value)).ToList())
            {
                bs.Remove();
                changed = true;
            }
            foreach (var be in root.Descendants<BookmarkEnd>().Where(b => b.Id?.Value != null && goBackIds.Contains(b.Id.Value)).ToList())
            {
                be.Remove();
                changed = true;
            }

            var startIds = new HashSet<string>(root.Descendants<BookmarkStart>().Select(b => b.Id?.Value).Where(id => id != null));
            var endIds = new HashSet<string>(root.Descendants<BookmarkEnd>().Select(b => b.Id?.Value).Where(id => id != null));

            foreach (var bs in root.Descendants<BookmarkStart>().Where(b => b.Id?.Value == null || !endIds.Contains(b.Id.Value)).ToList())
            {
                bs.Remove();
                changed = true;
            }
            foreach (var be in root.Descendants<BookmarkEnd>().Where(b => b.Id?.Value == null || !startIds.Contains(b.Id.Value)).ToList())
            {
                be.Remove();
                changed = true;
            }

            return changed;
        }

        private static bool RemoveOrphanedReferences(OpenXmlElement root, bool removeComments, bool removeFootnotes, bool removeEndnotes)
        {
            var refs = root.Descendants().Where(e =>
                (removeComments && (e is CommentRangeStart || e is CommentRangeEnd || e is CommentReference)) ||
                (removeFootnotes && e is FootnoteReference) ||
                (removeEndnotes && e is EndnoteReference)).ToList();

            if (refs.Count == 0) return false;

            foreach (var r in refs) r.Remove();
            return true;
        }

        private static bool CleanSdtPlaceholders(OpenXmlElement root)
        {
            bool changed = false;
            var sdtPropsList = root.Descendants<SdtProperties>().ToList();
            if (root is SdtProperties rootProps) sdtPropsList.Add(rootProps);

            foreach (var props in sdtPropsList)
            {
                if (props.Elements<SdtPlaceholder>().Any() || props.Elements<ShowingPlaceholder>().Any())
                {
                    props.RemoveAllChildren<SdtPlaceholder>();
                    props.RemoveAllChildren<ShowingPlaceholder>();
                    changed = true;
                }
            }
            return changed;
        }

        #endregion
    }
}