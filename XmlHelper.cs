using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using IDCollectorAddIn.Properties;
using IDCollectorAddIn.SubForms;
using IDCollectorAddIn.SubFrameworks;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace IDCollectorAddIn
{
    internal class XmlHelper
    {
        private static readonly Regex IDPattern = new Regex(Resources.ID_pattern, RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex HetPattern = new Regex(@"^\s*[-–—\s]*HẾT[-–—\s]*$", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex CauPattern = new Regex(@"^[ \t]*câu[ \t]+\d+[ \t]*[:\.\)>]", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private readonly string IDTagSuffix = ";SubID:;dayused:;rating:;nangluc:;nguon:;";

        #region HÀM 1: CHUẨN HÓA FILE GỐC (BỌC CONTENT CONTROL CỤC BỘ CHO TYPE 4)

        /// <summary>
        /// Làm sạch toàn diện cấu trúc XML (smartTag, hyperlink, bookmark, Track Changes...) qua OpenXmlSanitizer
        /// và tự động bọc ContentControl (SdtRun) cho các câu Type 4 chưa có ID trực tiếp trên RAM.
        /// Đảm bảo 100% câu hỏi trong file gốc có SdtId hệ thống bất biến và độc bản.
        /// </summary>
        public bool StandardizeSourceFile(WordprocessingDocument doc)
        {
            if (doc?.MainDocumentPart?.Document?.Body == null) return false;

            try
            {
                bool sanitized = OpenXmlSanitizer.SanitizeDocument(doc, removeAllBookmarks: true);
                MainDocumentPart mainPart = doc.MainDocumentPart;
                Body body = mainPart.Document.Body;

                var existingSdtIds = new HashSet<int>(body.Descendants<SdtId>().Select(s => s.Val?.Value).Where(v => v.HasValue).Select(v => v.Value));
                bool isModified = false;
                var rnd = new Random(Guid.NewGuid().GetHashCode());

                // 1. Lấy các Paragraph cấp Body và cột 1 của Table cấp Body
                var pars = body.Elements<Paragraph>().Concat(body.Elements<Table>().SelectMany(tbl => tbl.Elements<TableRow>())
                        .Select(row => row.Elements<TableCell>().FirstOrDefault()).Where(cell => cell != null)
                        .SelectMany(cell => cell.Elements<Paragraph>())).ToList();

                foreach (var p in pars)
                {
                    if (string.IsNullOrEmpty(p.InnerText) || p.InnerText.Length < 5) continue;

                    // Bỏ qua nếu Paragraph đã có Content Control ID
                    bool hasIdSdt = p.Elements<SdtRun>().Any(s =>
                        string.Equals(s.SdtProperties?.GetFirstChild<SdtAlias>()?.Val?.Value, "ID", StringComparison.OrdinalIgnoreCase));
                    if (hasIdSdt) continue;

                    // Lấy các thẻ <w:t> thuộc nội dung chính (bỏ qua TextBox/Drawing/DeletedRun)
                    var texts = p.Descendants<Text>().Where(t => !string.IsNullOrEmpty(t.Text) && !t.Ancestors().TakeWhile(a => a != p)
                                .Any(a => a is Drawing || a is Picture || a is EmbeddedObject || a is DeletedRun || a is MoveFromRun)).ToList();
                    if (texts.Count == 0) continue;

                    string pText = string.Concat(texts.Select(t => t.Text));
                    Match match = CauPattern.Match(pText);
                    if (!match.Success) continue;

                    // 2. Dựng Content Control mới kế thừa định dạng từ Run đầu tiên của "Câu <n>:"
                    Run firstRun = texts[0].Ancestors<Run>().FirstOrDefault();
                    RunProperties baseRPr = firstRun?.RunProperties?.CloneNode(true) as RunProperties ?? new RunProperties();
                    baseRPr.RunStyle?.Remove();
                    baseRPr.RunPropertiesChange?.Remove();
                    if (baseRPr.Bold == null || (baseRPr.Bold.Val != null && !baseRPr.Bold.Val.Value))
                    {
                        baseRPr.Bold = new Bold();
                    }

                    int newSdtId;
                    do newSdtId = rnd.Next(10000000, int.MaxValue);
                    while (existingSdtIds.Contains(newSdtId));
                    existingSdtIds.Add(newSdtId);

                    string cleanLabelText = match.Value.TrimStart();
                    var newSdtRun = new SdtRun(
                        new SdtProperties((RunProperties)baseRPr.CloneNode(true),
                            new SdtAlias { Val = "ID" }, new Tag { Val = $"ID:{cleanLabelText}{IDTagSuffix}" },
                            new SdtId { Val = newSdtId },new SdtContentText()),
                        new SdtContentRun(new Run((RunProperties)baseRPr.CloneNode(true),
                            new Text(cleanLabelText) { Space = SpaceProcessingModeValues.Preserve }))
                    );

                    // Chèn Content Control ngay trước khối chứa "Câu <n>:" ở cấp con trực tiếp của <w:p>
                    OpenXmlElement anchor = texts[0].Ancestors().FirstOrDefault(a => a.Parent == p);
                    if (anchor != null) p.InsertBefore(newSdtRun, anchor);
                    else
                    {
                        var pPr = p.Elements<ParagraphProperties>().FirstOrDefault();
                        if (pPr != null) p.InsertAfter(newSdtRun, pPr);
                        else p.PrependChild(newSdtRun);
                    }
                   
                    // 3. Xóa chuỗi "Câu <n>:" gốc (nếu nằm trong Hyperlink thì đổi thành "link")
                    int remainingToCut = match.Length;
                    var processedHyperlinks = new HashSet<Hyperlink>();

                    foreach (var t in texts)
                    {
                        if (remainingToCut <= 0) break;

                        Hyperlink hl = t.Ancestors<Hyperlink>().FirstOrDefault(h => h.Ancestors().Contains(p));
                        bool needInsertLink = hl != null && processedHyperlinks.Add(hl);

                        // Trường hợp 1: Cắt cả thẻ <w:t> này (vì toàn bộ đều thuộc "Câu <n>:") - Đây là trường hợp Câu <n>: nằm trong 1 link
                        if (t.Text.Length <= remainingToCut)
                        {
                            remainingToCut -= t.Text.Length;
                            if (needInsertLink)
                            {
                                t.Text = "link";
                                t.Space = SpaceProcessingModeValues.Preserve;
                            }
                            else t.Remove();                            
                        }
                        // Trường hợp 2: Cắt phần đầu của thẻ <w:t>, giữ lại phần chữ phía sau - Trường hợp Câu <n>: (nội dung khác) nằm trong 1 link
                        else
                        {
                            t.Text = t.Text.Substring(remainingToCut);                           
                            t.Space = SpaceProcessingModeValues.Preserve;
                            remainingToCut = 0;
                        }
                    }

                    // 4. Chạy 1 lượt duy nhất dọn toàn bộ các thẻ bọc bị rỗng trong Paragraph
                    PruneEmptyElements(p);
                    isModified = true;
                }

                if (isModified || sanitized) mainPart.Document.Save();
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Lỗi hàm StandardizeSourceFile: {ex.Message}");
                return false;
            }
        }
        
        /// <summary>
        /// Duyệt từ dưới lên trong 1 lượt để xóa các thẻ không còn nội dung (Run, SdtRun, Hyperlink, InsertedRun, MoveToRun, smartTag),
        /// nhưng vẫn giữ nguyên các thẻ hợp lệ không có text như tab, br, drawing, bookmark...
        /// </summary>
        private static void PruneEmptyElements(OpenXmlElement container)
        {
            foreach (var child in container.ChildElements.ToList())
            {
                if (child is Run || string.Equals(child.LocalName, "r", StringComparison.Ordinal))
                {
                    // Xóa các thẻ <w:t> rỗng 0 ký tự (giữ nguyên khoảng trắng)
                    foreach (var t in child.ChildElements.OfType<Text>().Where(x => string.IsNullOrEmpty(x.Text)).ToList()) t.Remove();
                    
                    // Run rỗng khi không còn con nào khác ngoài <w:rPr>
                    if (!child.ChildElements.Any(c => !string.Equals(c.LocalName, "rPr", StringComparison.Ordinal))) child.Remove();                    
                }
                else 
                if (child is SdtRun sdt)
                {
                    var content = sdt.SdtContentRun;
                    if (content != null) PruneEmptyElements(content);          // 1. Dọn sạch ruột bên trong trước
                    if (content == null || !content.HasChildren) sdt.Remove(); // 2. Dọn xong mới kiểm tra xem vỏ có rỗng không                                               
                }
                else 
                if (child is Hyperlink || child is InsertedRun || child is MoveToRun || string.Equals(child.LocalName, "smartTag", StringComparison.Ordinal))
                {
                    PruneEmptyElements(child);  // Thẻ bọc rỗng khi không còn con nào ngoài thẻ thuộc tính (*Pr như smartTagPr)
                    if (!child.ChildElements.Any(c => !c.LocalName.EndsWith("Pr", StringComparison.Ordinal))) child.Remove();                    
                }
            }
        }

        #endregion

        #region HÀM 2: TRÍCH XUẤT CÂU HỎI TỪ CÁC FILE (SAX READER ĐA LUỒNG)

        public List<XmlProblem> ExtractSingleFileSAX(OpenedDocManager openedDoc, int fileIndex)
        {
            var resultList = new List<XmlProblem>();
            if (openedDoc == null) return resultList;

            WordprocessingDocument doc = openedDoc.GetOrOpenDocument(fileIndex);
            if (doc?.MainDocumentPart == null) return resultList;

            StandardizeSourceFile(doc);

            int childIndex = -1;
            int problemIndexInFile = 0;
            var processedSdtIds = new HashSet<string>();

            try
            {
                using (OpenXmlReader reader = OpenXmlReader.Create(doc.MainDocumentPart))
                {
                    while (reader.Read())
                    {
                        if (!reader.IsStartElement) continue;
                        if (reader.ElementType == typeof(Document) || reader.ElementType == typeof(Body) || reader.ElementType == typeof(Table) 
                            || reader.ElementType == typeof(TableRow) || reader.ElementType == typeof(TableCell))
                        {
                            childIndex++;
                            continue;
                        }

                        if (typeof(SdtElement).IsAssignableFrom(reader.ElementType))
                        {
                            SdtElement sdt = null;
                            try
                            {
                                sdt = (SdtElement)reader.LoadCurrentElement();
                            }
                            catch (System.Xml.XmlException xmlEx)
                            {
                                System.Diagnostics.Debug.WriteLine($"[File {fileIndex}] Lỗi XML tại SdtElement position {xmlEx.LinePosition}: {xmlEx.Message}");
                                break;
                            }

                            if (sdt != null)
                            {
                                ProcessSdtElement(sdt, fileIndex, ref problemIndexInFile, childIndex, resultList, processedSdtIds);
                            }
                            continue;
                        }

                        if (reader.ElementType == typeof(Paragraph))
                        {
                            Paragraph p = null;
                            try
                            {
                                p = (Paragraph)reader.LoadCurrentElement();
                            }
                            catch (System.Xml.XmlException xmlEx)
                            {
                                System.Diagnostics.Debug.WriteLine($"[File {fileIndex}] Phát hiện XML bị hỏng/cắt đứt tại vị trí {xmlEx.LinePosition}. Đã lưu {resultList.Count} câu hỏi trước đó và dừng đọc file này.");
                                break;
                            }

                            if (p != null)
                            {
                                foreach (var sdt in p.Descendants<SdtElement>().ToList())
                                {
                                    ProcessSdtElement(sdt, fileIndex, ref problemIndexInFile, childIndex, resultList, processedSdtIds);
                                }
                            }
                            continue;
                        }

                        reader.Skip();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[File {fileIndex}] Ngoại lệ không xác định khi đọc SAX: {ex.Message}");
            }

            return resultList;
        }

        private void ProcessSdtElement(SdtElement sdt, int fileIndex, ref int problemIndexInFile, int childIndex, List<XmlProblem> resultList, HashSet<string> processedSdtIds)
        {
            if (sdt == null) return;

            var allSdts = new List<SdtElement> { sdt };
            allSdts.AddRange(sdt.Descendants<SdtElement>());

            foreach (var element in allSdts)
            {
                var alias = element.SdtProperties?.GetFirstChild<SdtAlias>()?.Val?.Value;
                if (!string.Equals(alias, "ID", StringComparison.OrdinalIgnoreCase)) continue;

                string sdtId = element.SdtProperties?.GetFirstChild<SdtId>()?.Val?.Value.ToString() ?? string.Empty;
                if (!string.IsNullOrEmpty(sdtId) && !processedSdtIds.Add(sdtId)) continue;

                string tag = element.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value ?? string.Empty;
                string idText = element.InnerText?.Trim() ?? string.Empty;

                Match match = IDPattern.Match(idText);
                int type = match.Success ? GetTypeFromMatch(match) : -1;

                resultList.Add(new XmlProblem
                {
                    FileIndex = fileIndex,
                    _Tag = tag,
                    IdText = idText,
                    Type = type,
                    SdtId = sdtId,
                    IndexInFile = problemIndexInFile++,
                    ChildIndex = childIndex
                });
            }
        }

        public List<XmlProblem> ExtractProblemsFromFiles(OpenedDocManager openedDoc, ProgressForm progressForm = null)
        {
            var filePaths = openedDoc?.FilePaths;
            if (filePaths == null || filePaths.Count == 0) return new List<XmlProblem>();

            var combinedBag = new ConcurrentBag<XmlProblem>();
            int totalFiles = filePaths.Count;
            int processedCount = 0;

            progressForm?.UpdateProgress(0, totalFiles, "Bắt đầu đọc dữ liệu...");

            Parallel.For(0, totalFiles, i =>
            {
                var fileProblems = ExtractSingleFileSAX(openedDoc, i);
                foreach (var prob in fileProblems)
                {
                    combinedBag.Add(prob);
                }

                int current = Interlocked.Increment(ref processedCount);
                progressForm?.UpdateProgress(current, totalFiles, $"Đang đọc file {current}/{totalFiles}...");
            });

            return combinedBag.OrderBy(p => p.FileIndex).ThenBy(p => p.IndexInFile).ToList();
        }

        #endregion

        #region HÀM 3: XUẤT CÂU HỎI TỪ RAM RA FILE TẠM .DOCX (PHƯƠNG ÁN A)

        /// <summary>
        /// Trích xuất dải phần tử của 1 câu hỏi và ghi ra file .docx tạm độc lập chuẩn Schema. Định vị chính xác nhờ SdtId.
        /// </summary>
        public string ExportProblemToTempDocx(XmlProblem curProblem, List<XmlProblem> allProblems, OpenedDocManager openedDoc)
        {
            if (curProblem == null || openedDoc == null) return null;

            WordprocessingDocument sourceDoc = openedDoc.GetOrOpenDocument(curProblem.FileIndex);
            MainDocumentPart sourceMain = sourceDoc?.MainDocumentPart;
            Body sourceBody = sourceMain?.Document?.Body;
            if (sourceBody == null) return null;

            int curIndex = allProblems.IndexOf(curProblem);
            XmlProblem nextProblem = (curIndex >= 0) ? allProblems.Skip(curIndex + 1).FirstOrDefault(p => p.FileIndex == curProblem.FileIndex) : null;

            OpenXmlElement curTargetNode = GetTargetElementWithPriority(sourceBody, curProblem);
            if (curTargetNode == null) return null;

            OpenXmlElement nextTargetNode = (nextProblem != null) ? GetTargetElementWithPriority(sourceBody, nextProblem) : null;

            List<OpenXmlElement> elementsToCopy = new List<OpenXmlElement>();

            // Kiểm tra xem câu hiện tại có nằm trong Bảng không (hỗ trợ xuất các câu từ file nguồn cũ chưa tách bảng)
            Table curParentTable = curTargetNode.Ancestors<Table>().FirstOrDefault();

            if (curParentTable != null)
            {
                Table newTable = (Table)curParentTable.CloneNode(false);
                foreach (var child in curParentTable.ChildElements)
                {
                    if (child is TableProperties || child is TableGrid)
                        newTable.AppendChild(child.CloneNode(true));
                }

                TableRow startRow = curTargetNode.Ancestors<TableRow>().FirstOrDefault() ?? curTargetNode as TableRow;
                Table nextParentTable = nextTargetNode?.Ancestors<Table>().FirstOrDefault();
                bool nextInSameTable = (nextParentTable != null && nextParentTable == curParentTable);

                TableRow stopRow = nextInSameTable
                    ? (nextTargetNode.Ancestors<TableRow>().FirstOrDefault() ?? nextTargetNode as TableRow)
                    : null;

                bool collecting = false;
                foreach (var row in curParentTable.Elements<TableRow>())
                {
                    if (row == startRow) collecting = true;
                    if (stopRow != null && row == stopRow) break;

                    if (collecting)
                        newTable.AppendChild(row.CloneNode(true));
                }

                if (newTable.HasChildren)
                    elementsToCopy.Add(newTable);

                if (!nextInSameTable)
                {
                    OpenXmlElement topCurTable = GetTopLevelBodyChild(curParentTable, sourceBody);
                    OpenXmlElement topNext = (nextTargetNode != null) ? GetTopLevelBodyChild(nextTargetNode, sourceBody) : null;

                    var childList = sourceBody.ChildElements.ToList();
                    int startIndex = childList.IndexOf(topCurTable);
                    int stopIndex = (topNext != null) ? childList.IndexOf(topNext) : -1;

                    if (startIndex != -1)
                    {
                        for (int i = startIndex + 1; i < childList.Count; i++)
                        {
                            var child = childList[i];
                            if (child is SectionProperties) continue;
                            if (stopIndex != -1 && i >= stopIndex) break;
                            if (stopIndex == -1 && IsHetText(child)) break;
                            elementsToCopy.Add(child);
                        }
                    }
                }
            }
            else
            {
                OpenXmlElement topCur = GetTopLevelBodyChild(curTargetNode, sourceBody);
                OpenXmlElement topNext = (nextTargetNode != null) ? GetTopLevelBodyChild(nextTargetNode, sourceBody) : null;

                var childList = sourceBody.ChildElements.ToList();
                int startIndex = (topCur != null) ? childList.IndexOf(topCur) : -1;
                int stopIndex = (topNext != null) ? childList.IndexOf(topNext) : -1;

                if (startIndex != -1)
                {
                    for (int i = startIndex; i < childList.Count; i++)
                    {
                        var child = childList[i];
                        if (child is SectionProperties) continue;
                        if (stopIndex != -1 && i >= stopIndex) break;
                        if (stopIndex == -1 && i > startIndex && IsHetText(child)) break;
                        elementsToCopy.Add(child);
                    }
                }
            }

            if (elementsToCopy.Count == 0) return null;

            // Clone danh sách node và đưa qua trạm kiểm dịch OpenXmlSanitizer (dọn luôn thẻ biên cấp Body + placeholder + smartTag)
            
            var clonedElements = elementsToCopy.Select(e => e.CloneNode(true)).ToList();
            OpenXmlSanitizer.SanitizeElements(clonedElements, removeAllBookmarks: true);

            if (clonedElements.Count == 0) return null;

            string tempFilePath = Path.Combine(Path.GetTempPath(), $"Problem_{Guid.NewGuid():N}.docx");
            using (WordprocessingDocument destDoc = WordprocessingDocument.Create(tempFilePath, WordprocessingDocumentType.Document))
            {
                MainDocumentPart destMain = destDoc.AddMainDocumentPart();
                destMain.Document = new Document(new Body());

                // Đồng bộ đầy đủ Namespace và mc:Ignorable từ sourceMain sang destMain
                SyncNamespacesAndMcAttributes(sourceMain.Document, destMain.Document);

                if (sourceMain.Document.MCAttributes != null && destMain.Document.MCAttributes != null)
                {
                    destMain.Document.MCAttributes.PreserveAttributes = sourceMain.Document.MCAttributes.PreserveAttributes;
                    destMain.Document.MCAttributes.PreserveElements = sourceMain.Document.MCAttributes.PreserveElements;
                    destMain.Document.MCAttributes.ProcessContent = sourceMain.Document.MCAttributes.ProcessContent;
                }

                // Sao chép bảng Styles, Numbering và ThemePart (cho Drawing Canvas)
                if (sourceMain.StyleDefinitionsPart != null) destMain.AddPart(sourceMain.StyleDefinitionsPart);
                if (sourceMain.NumberingDefinitionsPart != null) destMain.AddPart(sourceMain.NumberingDefinitionsPart);
                if (sourceMain.ThemePart != null) destMain.AddPart(sourceMain.ThemePart);

                var rIdMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                foreach (var clonedNode in clonedElements)
                {
                    OpenXmlElement remappedNode = RemapRelationships(clonedNode, sourceMain, destMain, rIdMap);
                    destMain.Document.Body.AppendChild(remappedNode);
                }

                var lastParagraph = destMain.Document.Body.Elements<Paragraph>().LastOrDefault();
                if (lastParagraph != null && !lastParagraph.HasChildren)
                {
                    lastParagraph.Remove();
                }

                destMain.Document.Save();
            }

            return tempFilePath;
        }

        #endregion

        #region HÀM 4: CẬP NHẬT CÂU HỎI TỪ WORD VÀO RAM (TRY - VALIDATE - COMMIT / AUTO ROLLBACK)

        /// <summary>
        /// Cập nhật nội dung câu hỏi (cấp Body) từ file .docx tạm do Word.ExportFragment xuất ra vào RAM.
        /// Chạy trên bản sao sandboxDoc và kiểm định qua OpenXmlValidator:
        /// - Hợp lệ -> Hoán đổi nguyên tử vào OpenedDocManager và đồng bộ XmlProblem.
        /// - Lỗi Schema / Ngoại lệ -> Rollback tự động, giữ nguyên vẹn sourceDoc trên RAM.
        /// </summary>
        public bool UpdateBodyProblemFromFile(XmlProblem curProblem, List<XmlProblem> allProblems, OpenedDocManager openedDoc,
            string editedDocxPath, out string validationErrorMessage, bool ignorePreExistingErrors = false)
        {
            validationErrorMessage = string.Empty;
            if (curProblem == null || openedDoc == null || !File.Exists(editedDocxPath)) return false;

            WordprocessingDocument sourceDoc = openedDoc.GetOrOpenDocument(curProblem.FileIndex);
            if (sourceDoc?.MainDocumentPart?.Document?.Body == null) return false;

            // 1. Chụp Snapshot hoàn chỉnh của sourceDoc sang sandboxDoc độc lập trên RAM để sẵn sàng Rollback
            sourceDoc.MainDocumentPart.Document.Save();
            byte[] snapshotBytes;
            using (var snapshotMs = new MemoryStream())
            {
                using (var cloned = sourceDoc.Clone(snapshotMs))
                {
                    cloned.MainDocumentPart?.Document?.Save();
                }
                snapshotBytes = snapshotMs.ToArray();
            }

            var sandboxMs = new MemoryStream();
            sandboxMs.Write(snapshotBytes, 0, snapshotBytes.Length);
            sandboxMs.Position = 0;

            WordprocessingDocument sandboxDoc = null;
            bool committed = false;

            try
            {
                sandboxDoc = WordprocessingDocument.Open(sandboxMs, isEditable: true);
                MainDocumentPart sandboxMain = sandboxDoc.MainDocumentPart;
                Body sandboxBody = sandboxMain?.Document?.Body;
                if (sandboxBody == null) return false;

                // 2. Định vị câu hiện tại và câu kế tiếp trong sandboxBody qua SdtId bất biến
                int curIndex = allProblems.IndexOf(curProblem);
                XmlProblem nextProblem = (curIndex >= 0)
                    ? allProblems.Skip(curIndex + 1).FirstOrDefault(p => p.FileIndex == curProblem.FileIndex)
                    : null;

                OpenXmlElement curTargetNode = GetTargetElementWithPriority(sandboxBody, curProblem);
                // Theo quy định dự án: câu hỏi sau chuẩn hóa luôn nằm ở cấp Body, không nằm trong Table
                if (curTargetNode == null || curTargetNode.Ancestors<Table>().Any()) return false;

                OpenXmlElement nextTargetNode = (nextProblem != null)
                    ? GetTargetElementWithPriority(sandboxBody, nextProblem)
                    : null;

                OpenXmlElement topCur = GetTopLevelBodyChild(curTargetNode, sandboxBody);   // Lấy phần tử ở cấp Body chứa current ID
                OpenXmlElement topNext = (nextTargetNode != null) ? GetTopLevelBodyChild(nextTargetNode, sandboxBody) : null;

                var childList = sandboxBody.ChildElements.ToList();
                int startIndex = (topCur != null) ? childList.IndexOf(topCur) : -1;
                int stopIndex = (topNext != null) ? childList.IndexOf(topNext) : -1;
                if (startIndex == -1) return false;

                string pendingEditedIdText = null;
                var newElements = new List<OpenXmlElement>();

                // 3. Mở file tạm từ Word.ExportFragment và làm sạch qua OpenXmlSanitizer
                using (WordprocessingDocument tempDoc = WordprocessingDocument.Open(editedDocxPath, isEditable: false))
                {
                    MainDocumentPart tempMain = tempDoc.MainDocumentPart;
                    Body tempBody = tempMain?.Document?.Body;
                    if (tempBody == null) return false;

                    var candidateElements = tempBody.ChildElements
                        .Where(e => !(e is SectionProperties))
                        .Select(e => e.CloneNode(true))
                        .ToList();

                    // Dọn đoạn văn trống dư thừa ở cuối vùng chọn
                    while (candidateElements.Count > 0 &&
                           candidateElements[candidateElements.Count - 1] is Paragraph lastP &&
                           string.IsNullOrWhiteSpace(lastP.InnerText) &&
                           !lastP.Descendants<Drawing>().Any() &&
                           !lastP.Descendants<DocumentFormat.OpenXml.Vml.Shape>().Any() &&
                           !lastP.Descendants<EmbeddedObject>().Any())
                    {
                        candidateElements.RemoveAt(candidateElements.Count - 1);
                    }

                    if (candidateElements.Count == 0) return false;

                    // Dọn triệt để thẻ biên cấp Body (bookmarkStart/End...), smartTag, hyperlink, Track Changes, placeholder...
                    
                    OpenXmlSanitizer.SanitizeElements(candidateElements, removeAllBookmarks: true);

                    if (candidateElements.Count == 0) return false;

                    // Khôi phục SdtId bất biến trên XML (chưa đụng vào object curProblem để Rollback sạch nếu lỗi)
                    pendingEditedIdText = RestoreSdtInElements(candidateElements, curProblem);

                    // Đồng bộ Namespace và mc:Ignorable từ file tạm sang sandboxMain
                    SyncNamespacesAndMcAttributes(tempMain.Document, sandboxMain.Document);

                    // Tái ánh xạ rId cho Ảnh, MathType, đối tượng nhúng... vào sandboxMain
                    var rIdMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var el in candidateElements)
                    {
                        newElements.Add(RemapRelationships(el, tempMain, sandboxMain, rIdMap));
                    }
                }

                if (newElements.Count == 0) return false;

                // 4. Xóa các node cũ của câu hỏi này khỏi sandboxBody trước khi cấp lại ID duy nhất cho node mới
                var nodesToRemove = new List<OpenXmlElement>();
                for (int i = startIndex; i < childList.Count; i++)
                {
                    var child = childList[i];
                    if (child is SectionProperties) break;
                    if (stopIndex != -1 && i >= stopIndex) break;
                    if (stopIndex == -1 && i > startIndex && IsHetText(child)) break;
                    nodesToRemove.Add(child);
                }

                OpenXmlElement insertAnchor = topCur.PreviousSibling();
                foreach (var oldNode in nodesToRemove)
                    oldNode.Remove();

                // Tái cấp phát wp:docPr/@id và w14:paraId duy nhất so với phần còn lại của sandboxBody
                OpenXmlSanitizer.ReindexUniqueIds(newElements, sandboxBody);

                foreach (var elem in newElements)
                {
                    if (insertAnchor != null)
                        insertAnchor = sandboxBody.InsertAfter(elem, insertAnchor);
                    else
                        insertAnchor = sandboxBody.PrependChild(elem);
                }

                sandboxMain.Document.Save();

                // 5. CHỐT KIỂM ĐỊNH SCHEMA (VALIDATION GATE) - NẾU LỖI -> TỰ ĐỘNG ROLLBACK
                if (!OpenXmlSanitizer.ValidateBeforeCommit(sourceDoc, sandboxDoc, out var validationErrors, ignorePreExistingErrors: ignorePreExistingErrors))
                {
                    validationErrorMessage = OpenXmlSanitizer.FormatValidationErrors(validationErrors);
                    return false;
                }

                // 6. COMMIT NGUYÊN TỬ VÀO RAM
                if (!openedDoc.CommitValidatedDocument(curProblem.FileIndex, sandboxDoc)) return false;

                committed = true; // Đã chuyển quyền sở hữu sandboxDoc cho OpenedDocManager

                // 7. Đồng bộ lại metadata cho curProblem và cập nhật ChildIndex cho các câu cùng file
                if (!string.IsNullOrEmpty(pendingEditedIdText))
                {
                    curProblem.IdText = pendingEditedIdText;
                    Match m = IDPattern.Match(pendingEditedIdText);
                    if (m.Success) curProblem.Type = GetTypeFromMatch(m);
                    curProblem.updateTag("ID", pendingEditedIdText);
                }

                var updatedChildren = sandboxBody.ChildElements.ToList();
                foreach (var p in allProblems.Where(x => x.FileIndex == curProblem.FileIndex))
                {
                    var node = GetTargetElementWithPriority(sandboxBody, p);
                    if (node != null)
                    {
                        var topNode = GetTopLevelBodyChild(node, sandboxBody);
                        int idx = updatedChildren.IndexOf(topNode);
                        if (idx >= 0) p.ChildIndex = idx;
                    }
                }

                return true;
            }
            catch (Exception ex)
            {
                validationErrorMessage = $"Lỗi ngoại lệ khi cập nhật XML (đã Rollback): {ex.Message}";
                return false;
            }
            finally
            {
                // Rollback tự động: hủy bản nháp nếu không Commit thành công
                if (!committed)
                {
                    sandboxDoc?.Dispose();
                    sandboxMs?.Dispose();
                }
            }
        }

        /// <summary>
        /// Khôi phục SdtId bất biến theo đúng thứ tự XSD trên mảnh XML mới (không sửa trực tiếp object curProblem).
        /// </summary>
        private string RestoreSdtInElements(List<OpenXmlElement> elements, XmlProblem problem)
        {
            var sdt = elements.SelectMany(e => e.Descendants<SdtElement>().Concat(new[] { e as SdtElement }))
                .FirstOrDefault(s => s != null && string.Equals(
                    s.SdtProperties?.GetFirstChild<SdtAlias>()?.Val?.Value, "ID", StringComparison.OrdinalIgnoreCase));

            if (sdt != null)
            {
                if (int.TryParse(problem.SdtId, out int originalSdtId) && sdt.SdtProperties != null)
                {
                    var sdtIdElem = sdt.SdtProperties.GetFirstChild<SdtId>();
                    if (sdtIdElem != null)
                    {
                        sdtIdElem.Val = originalSdtId;
                    }
                    else
                    {
                        var newSdtId = new SdtId { Val = originalSdtId };
                        OpenXmlElement anchor = (OpenXmlElement)sdt.SdtProperties.GetFirstChild<Tag>()
                                             ?? (OpenXmlElement)sdt.SdtProperties.GetFirstChild<SdtAlias>()
                                             ?? (OpenXmlElement)sdt.SdtProperties.GetFirstChild<RunProperties>();

                        if (anchor != null) sdt.SdtProperties.InsertAfter(newSdtId, anchor);
                        else sdt.SdtProperties.PrependChild(newSdtId);
                    }
                }

                string editedIdText = sdt.InnerText?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(editedIdText))
                {
                    var tagElem = sdt.SdtProperties?.GetFirstChild<Tag>();
                    if (tagElem != null && !string.IsNullOrEmpty(problem.Tag))
                    {
                        tagElem.Val = Regex.Replace(
                            problem.Tag,
                            @"\bID[ \t]*:[ \t]*([^;]*)",
                            $"ID:{editedIdText}",
                            RegexOptions.IgnoreCase);
                    }
                }

                return editedIdText;
            }

            // Phòng hộ: tái tạo SdtRun nếu người dùng lỡ tay xóa mất khung ContentControl khi sửa trên Word
            if (int.TryParse(problem.SdtId, out int fallbackSdtId))
            {
                Paragraph firstPar = elements.OfType<Paragraph>().FirstOrDefault()
                                     ?? elements.SelectMany(e => e.Descendants<Paragraph>()).FirstOrDefault();
                if (firstPar != null)
                {
                    SdtRun restoredSdt = new SdtRun(
                        new SdtProperties(
                            new SdtAlias { Val = "ID" },
                            new Tag { Val = problem.Tag },
                            new SdtId { Val = fallbackSdtId }
                        ),
                        new SdtContentRun(new Run(new RunProperties(new Bold()), new Text(problem.IdText) { Space = SpaceProcessingModeValues.Preserve }))
                    );

                    var pPr = firstPar.Elements<ParagraphProperties>().FirstOrDefault();
                    if (pPr != null) firstPar.InsertAfter(restoredSdt, pPr);
                    else firstPar.PrependChild(restoredSdt);
                }
            }

            return null;
        }

        #endregion

        #region ĐỒNG BỘ NAMESPACE & TÁI ÁNH XẠ TÀI NGUYÊN (rId)

        /// <summary>
        /// Đồng bộ đầy đủ khai báo Namespace (cả trên thẻ gốc lẫn thẻ con) và mc:Ignorable sang Document đích.
        /// </summary>
        private void SyncNamespacesAndMcAttributes(Document tempDocElem, Document destDocElem)
        {
            if (tempDocElem == null || destDocElem == null) return;

            var existingNs = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var ns in destDocElem.NamespaceDeclarations)
                existingNs[ns.Key] = ns.Value;

            var allTempNamespaces = tempDocElem.NamespaceDeclarations.Concat(tempDocElem.Descendants().SelectMany(e => e.NamespaceDeclarations));

            foreach (var ns in allTempNamespaces)
            {
                if (!existingNs.ContainsKey(ns.Key))
                {
                    destDocElem.AddNamespaceDeclaration(ns.Key, ns.Value);
                    existingNs[ns.Key] = ns.Value;
                }
            }

            if (!existingNs.ContainsKey("mc"))
            {
                destDocElem.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
                existingNs["mc"] = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            }

            var ignorableSet = new HashSet<string>(StringComparer.Ordinal);
            if (!string.IsNullOrWhiteSpace(destDocElem.MCAttributes?.Ignorable?.Value))
            {
                foreach (var token in destDocElem.MCAttributes.Ignorable.Value.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                    if (existingNs.ContainsKey(token)) ignorableSet.Add(token);
            }
            if (!string.IsNullOrWhiteSpace(tempDocElem.MCAttributes?.Ignorable?.Value))
            {
                foreach (var token in tempDocElem.MCAttributes.Ignorable.Value.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                    if (existingNs.ContainsKey(token)) ignorableSet.Add(token);
            }

            if (ignorableSet.Count > 0)
            {
                if (destDocElem.MCAttributes == null)
                    destDocElem.MCAttributes = new MarkupCompatibilityAttributes();
                destDocElem.MCAttributes.Ignorable = string.Join(" ", ignorableSet);
            }
        }

        /// <summary>
        /// Sao chép các part tài nguyên nhúng (Ảnh, MathType, đối tượng nhúng...) sang MainDocumentPart đích và cấp rId mới.
        /// </summary>
        private OpenXmlElement RemapRelationships(OpenXmlElement cloned, MainDocumentPart tempMain, MainDocumentPart destMain, Dictionary<string, string> rIdMap)
        {
            const string relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

            foreach (var elem in cloned.Descendants().Concat(new[] { cloned }))
            {
                foreach (var attr in elem.GetAttributes().ToList())
                {
                    if (attr.NamespaceUri != relNs || string.IsNullOrEmpty(attr.Value))
                        continue;

                    string oldRId = attr.Value;
                    if (!rIdMap.TryGetValue(oldRId, out string newRId))
                    {
                        var partPair = tempMain.Parts.FirstOrDefault(p => p.RelationshipId == oldRId);
                        OpenXmlPart part = partPair.OpenXmlPart;

                        if (part != null)
                        {
                            // Bỏ qua các singleton part cấp tài liệu để tránh trùng lặp gây lỗi Schema
                            if (part is StyleDefinitionsPart || part is StylesWithEffectsPart ||
                                part is ThemePart || part is NumberingDefinitionsPart ||
                                part is FontTablePart || part is WebSettingsPart ||
                                part is DocumentSettingsPart || part is FootnotesPart ||
                                part is EndnotesPart || part is WordprocessingCommentsPart)
                            {
                                continue;
                            }

                            OpenXmlPart addedPart = destMain.AddPart(part);
                            newRId = destMain.GetIdOfPart(addedPart);
                        }
                        else
                        {
                            var extRel = tempMain.ExternalRelationships.FirstOrDefault(r => r.Id == oldRId);
                            if (extRel != null)
                                newRId = destMain.AddExternalRelationship(extRel.RelationshipType, extRel.Uri).Id;
                        }

                        if (!string.IsNullOrEmpty(newRId))
                            rIdMap[oldRId] = newRId;
                    }

                    if (!string.IsNullOrEmpty(newRId))
                        elem.SetAttribute(new OpenXmlAttribute(attr.Prefix, attr.LocalName, attr.NamespaceUri, newRId));
                }
            }
            return cloned;
        }

        #endregion

        #region HÀM BỔ TRỢ (HELPER METHODS)

        /// <summary>
        /// Đi ngược cây OpenXML để tìm phần tử con cấp cao nhất nằm trực tiếp dưới Body.
        /// </summary>
        private OpenXmlElement GetTopLevelBodyChild(OpenXmlElement node, Body body)
        {
            while (node != null && node.Parent != body)
            {
                node = node.Parent;
            }
            return node;
        }

        /// <summary>
        /// Định vị chính xác phần tử OpenXmlElement của câu hỏi theo thứ tự ưu tiên: SdtId -> ChildIndex
        /// </summary>
        private OpenXmlElement GetTargetElementWithPriority(Body sourceBody, XmlProblem problem)
        {
            if (sourceBody == null || problem == null) return null;

            // LỚP 1: TÌM CHÍNH XÁC THEO SdtId BẤT BIẾN
            if (!string.IsNullOrEmpty(problem.SdtId))
            {
                var matchedSdt = sourceBody.Descendants<SdtElement>()
                    .FirstOrDefault(s =>
                        string.Equals(s.SdtProperties?.GetFirstChild<SdtAlias>()?.Val?.Value, "ID", StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(s.SdtProperties?.GetFirstChild<SdtId>()?.Val?.Value.ToString(), problem.SdtId, StringComparison.Ordinal));

                if (matchedSdt != null) return matchedSdt;
            }

            // LỚP 2 (DỰ PHÒNG): THEO ChildIndex
            var children = sourceBody.ChildElements;
            if (problem.ChildIndex >= 0 && problem.ChildIndex < children.Count)
            {
                return children[problem.ChildIndex];
            }

            return null;
        }

        private bool IsHetText(OpenXmlElement element)
        {
            if (element == null) return false;
            string text = element.InnerText?.Trim();
            return !string.IsNullOrEmpty(text) && HetPattern.IsMatch(text);
        }

        /// <summary>
        /// Xác định loại câu hỏi (0: TN, 1: ĐS, 2: TLN, 3: TL, 4: Câu gốc).
        /// LƯU Ý: Đối chiếu lại hàm này với phiên bản gốc của bạn (đoạn cuối bài dán trước bị cắt ngang) cho khớp Resources.ID_pattern.
        /// </summary>
        private int GetTypeFromMatch(Match match)
        {
            if (match == null || !match.Success) return -1;
            string val = match.Value;
            if (val.IndexOf("#ĐS", StringComparison.OrdinalIgnoreCase) >= 0) return 1;
            if (val.IndexOf("#TLN", StringComparison.OrdinalIgnoreCase) >= 0) return 2;
            if (val.IndexOf("#TL", StringComparison.OrdinalIgnoreCase) >= 0) return 3;
            if (CauPattern.IsMatch(val)) return 4;
            return 0;
        }

        #endregion
    }
}