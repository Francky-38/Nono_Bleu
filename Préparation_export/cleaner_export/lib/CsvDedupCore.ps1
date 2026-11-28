#Requires -Version 5.1

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not ('Nono.XlsxMemoryIO' -as [type])) {
    $xlsxMemorySource = @'
using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace Nono {
    public static class XlsxMemoryIO {
        public const string Version = "mem-v14";
        public static List<string[]> ReadFirstSheet(byte[] xlsxBytes, int columnCount) {
            return ReadFirstSheet(xlsxBytes, columnCount, false);
        }

        public static List<string[]> ReadFirstSheet(byte[] xlsxBytes, int columnCount, bool preferFormula) {
            if (xlsxBytes == null || xlsxBytes.Length == 0) {
                throw new ArgumentException("Fichier Excel vide.");
            }
            using (var ms = new MemoryStream(xlsxBytes, false))
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Read, true)) {
                var shared = ReadSharedStrings(zip);
                var sheetPath = GetFirstSheetPath(zip);
                return ReadSheet(zip, sheetPath, shared, columnCount, preferFormula);
            }
        }

        public static List<string[]> ReadNamedSheet(byte[] xlsxBytes, string sheetName, int columnCount) {
            if (xlsxBytes == null || xlsxBytes.Length == 0) {
                throw new ArgumentException("Fichier Excel vide.");
            }
            if (string.IsNullOrWhiteSpace(sheetName)) {
                throw new ArgumentException("Nom d'onglet vide.");
            }
            using (var ms = new MemoryStream(xlsxBytes, false))
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Read, true)) {
                var shared = ReadSharedStrings(zip);
                var sheetPath = GetNamedSheetPath(zip, sheetName);
                if (string.IsNullOrEmpty(sheetPath)) {
                    throw new InvalidOperationException("Onglet introuvable : " + sheetName);
                }
                return ReadSheet(zip, sheetPath, shared, columnCount, false);
            }
        }

        public static byte[] WriteFirstSheet(IEnumerable rows, int columnCount) {
            var sharedMap = new Dictionary<string, int>();
            var sharedList = new List<string>();
            var sheet = new StringBuilder(256 * 1024);
            sheet.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sheet.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheetData>");

            int rowNum = 0;
            foreach (object rowObj in rows) {
                if (rowObj == null) { continue; }
                string[] fields = ToFields(rowObj, columnCount);
                bool blank = true;
                for (int i = 0; i < columnCount; i++) {
                    if (!string.IsNullOrWhiteSpace(fields[i])) { blank = false; break; }
                }
                if (blank) { continue; }

                rowNum++;
                sheet.Append("<row r=\"").Append(rowNum).Append("\">");
                for (int c = 0; c < columnCount; c++) {
                    string value = fields[c];
                    if (string.IsNullOrEmpty(value)) { continue; }
                    if (IsHyperlinkFormula(value)) {
                        string formulaBody = ToOpenXmlHyperlinkFormulaBody(value[0] == '=' ? value.Substring(1) : value);
                        string cached = GetHyperlinkCachedText(formulaBody);
                        sheet.Append("<c r=\"").Append(ColName(c + 1)).Append(rowNum).Append("\" t=\"str\"><f>")
                            .Append(XmlEscape(formulaBody))
                            .Append("</f><v>")
                            .Append(XmlEscape(cached))
                            .Append("</v></c>");
                        continue;
                    }
                    if (IsExcelNumberText(value)) {
                        sheet.Append("<c r=\"").Append(ColName(c + 1)).Append(rowNum).Append("\"><v>")
                            .Append(value)
                            .Append("</v></c>");
                        continue;
                    }
                    int idx;
                    if (!sharedMap.TryGetValue(value, out idx)) {
                        idx = sharedList.Count;
                        sharedList.Add(value);
                        sharedMap[value] = idx;
                    }
                    sheet.Append("<c r=\"").Append(ColName(c + 1)).Append(rowNum).Append("\" t=\"s\"><v>").Append(idx).Append("</v></c>");
                }
                sheet.Append("</row>");
            }
            sheet.Append("</sheetData></worksheet>");

            var sst = new StringBuilder();
            sst.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sst.Append("<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"").Append(sharedList.Count).Append("\" uniqueCount=\"").Append(sharedList.Count).Append("\">");
            for (int i = 0; i < sharedList.Count; i++) {
                sst.Append("<si><t xml:space=\"preserve\">").Append(XmlEscape(sharedList[i])).Append("</t></si>");
            }
            sst.Append("</sst>");

            using (var ms = new MemoryStream()) {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true)) {
                    WriteZipText(zip, "[Content_Types].xml", ContentTypes);
                    WriteZipText(zip, "_rels/.rels", RootRels);
                    WriteZipText(zip, "xl/workbook.xml", WorkbookXml);
                    WriteZipText(zip, "xl/_rels/workbook.xml.rels", WorkbookRels);
                    WriteZipText(zip, "xl/worksheets/sheet1.xml", sheet.ToString());
                    WriteZipText(zip, "xl/sharedStrings.xml", sst.ToString());
                    WriteZipText(zip, "xl/styles.xml", StylesXml);
                }
                return ms.ToArray();
            }
        }

        public static byte[] WriteNamedSheet(string sheetName, IEnumerable rows, int columnCount) {
            if (string.IsNullOrWhiteSpace(sheetName)) { sheetName = "Sheet1"; }
            var sharedMap = new Dictionary<string, int>();
            var sharedList = new List<string>();
            string sheet = BuildWorksheetXml(rows, columnCount, sharedMap, sharedList);
            var sst = new StringBuilder();
            sst.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sst.Append("<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"").Append(sharedList.Count).Append("\" uniqueCount=\"").Append(sharedList.Count).Append("\">");
            for (int i = 0; i < sharedList.Count; i++) {
                sst.Append("<si><t xml:space=\"preserve\">").Append(XmlEscape(sharedList[i])).Append("</t></si>");
            }
            sst.Append("</sst>");
            string workbookXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>"
                + "<sheet name=\"" + XmlEscape(sheetName) + "\" sheetId=\"1\" r:id=\"rId1\"/>"
                + "</sheets></workbook>";
            using (var ms = new MemoryStream()) {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true)) {
                    WriteZipText(zip, "[Content_Types].xml", ContentTypes);
                    WriteZipText(zip, "_rels/.rels", RootRels);
                    WriteZipText(zip, "xl/workbook.xml", workbookXml);
                    WriteZipText(zip, "xl/_rels/workbook.xml.rels", WorkbookRels);
                    WriteZipText(zip, "xl/worksheets/sheet1.xml", sheet);
                    WriteZipText(zip, "xl/sharedStrings.xml", sst.ToString());
                    WriteZipText(zip, "xl/styles.xml", StylesXml);
                }
                return ms.ToArray();
            }
        }

        public static byte[] WriteTwoSheets(string firstName, IEnumerable firstRows, int firstColumnCount, string secondName, IEnumerable secondRows, int secondColumnCount) {
            var sharedMap = new Dictionary<string, int>();
            var sharedList = new List<string>();
            string sheet1 = BuildWorksheetXml(firstRows, firstColumnCount, sharedMap, sharedList);
            string sheet2 = BuildWorksheetXml(secondRows, secondColumnCount, sharedMap, sharedList);

            var sst = new StringBuilder();
            sst.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sst.Append("<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"").Append(sharedList.Count).Append("\" uniqueCount=\"").Append(sharedList.Count).Append("\">");
            for (int i = 0; i < sharedList.Count; i++) {
                sst.Append("<si><t xml:space=\"preserve\">").Append(XmlEscape(sharedList[i])).Append("</t></si>");
            }
            sst.Append("</sst>");

            string workbookXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>"
                + "<sheet name=\"" + XmlEscape(firstName) + "\" sheetId=\"1\" r:id=\"rId1\"/>"
                + "<sheet name=\"" + XmlEscape(secondName) + "\" sheetId=\"2\" r:id=\"rId4\"/>"
                + "</sheets></workbook>";
            string workbookRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                + "<Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/>"
                + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>"
                + "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
                + "</Relationships>";
            string contentTypes = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                + "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
                + "<Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
                + "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>"
                + "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>"
                + "</Types>";

            using (var ms = new MemoryStream()) {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true)) {
                    WriteZipText(zip, "[Content_Types].xml", contentTypes);
                    WriteZipText(zip, "_rels/.rels", RootRels);
                    WriteZipText(zip, "xl/workbook.xml", workbookXml);
                    WriteZipText(zip, "xl/_rels/workbook.xml.rels", workbookRels);
                    WriteZipText(zip, "xl/worksheets/sheet1.xml", sheet1);
                    WriteZipText(zip, "xl/worksheets/sheet2.xml", sheet2);
                    WriteZipText(zip, "xl/sharedStrings.xml", sst.ToString());
                    WriteZipText(zip, "xl/styles.xml", StylesXml);
                }
                return ms.ToArray();
            }
        }

        static string BuildWorksheetXml(IEnumerable rows, int columnCount, Dictionary<string, int> sharedMap, List<string> sharedList) {
            var sheet = new StringBuilder(64 * 1024);
            sheet.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sheet.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheetData>");
            int rowNum = 0;
            if (rows != null) {
                foreach (object rowObj in rows) {
                    if (rowObj == null) { continue; }
                    string[] fields = ToFields(rowObj, columnCount);
                    bool blank = true;
                    for (int i = 0; i < columnCount; i++) {
                        if (!string.IsNullOrWhiteSpace(fields[i])) { blank = false; break; }
                    }
                    if (blank) { continue; }
                    rowNum++;
                    sheet.Append("<row r=\"").Append(rowNum).Append("\">");
                    for (int c = 0; c < columnCount; c++) {
                        string value = fields[c];
                        if (string.IsNullOrEmpty(value)) { continue; }
                        if (IsHyperlinkFormula(value)) {
                            string formulaBody = ToOpenXmlHyperlinkFormulaBody(value[0] == '=' ? value.Substring(1) : value);
                            string cached = GetHyperlinkCachedText(formulaBody);
                            sheet.Append("<c r=\"").Append(ColName(c + 1)).Append(rowNum).Append("\" t=\"str\"><f>")
                                .Append(XmlEscape(formulaBody))
                                .Append("</f><v>")
                                .Append(XmlEscape(cached))
                                .Append("</v></c>");
                            continue;
                        }
                        if (IsExcelNumberText(value)) {
                            sheet.Append("<c r=\"").Append(ColName(c + 1)).Append(rowNum).Append("\"><v>")
                                .Append(value)
                                .Append("</v></c>");
                            continue;
                        }
                        int idx;
                        if (!sharedMap.TryGetValue(value, out idx)) {
                            idx = sharedList.Count;
                            sharedList.Add(value);
                            sharedMap[value] = idx;
                        }
                        sheet.Append("<c r=\"").Append(ColName(c + 1)).Append(rowNum).Append("\" t=\"s\"><v>").Append(idx).Append("</v></c>");
                    }
                    sheet.Append("</row>");
                }
            }
            sheet.Append("</sheetData></worksheet>");
            return sheet.ToString();
        }

        static string[] ToFields(object rowObj, int columnCount) {
            var result = new string[columnCount];
            var arr = rowObj as string[];
            if (arr != null) {
                int n = Math.Min(columnCount, arr.Length);
                for (int i = 0; i < n; i++) { result[i] = arr[i] ?? ""; }
                for (int i = n; i < columnCount; i++) { result[i] = ""; }
                return result;
            }
            var list = rowObj as IList;
            if (list != null) {
                int n = Math.Min(columnCount, list.Count);
                for (int i = 0; i < n; i++) { result[i] = list[i] == null ? "" : Convert.ToString(list[i]); }
                for (int i = n; i < columnCount; i++) { result[i] = ""; }
                return result;
            }
            result[0] = Convert.ToString(rowObj) ?? "";
            for (int i = 1; i < columnCount; i++) { result[i] = ""; }
            return result;
        }

        static List<string> ReadSharedStrings(ZipArchive zip) {
            var list = new List<string>();
            var entry = zip.GetEntry("xl/sharedStrings.xml");
            if (entry == null) { return list; }
            string xml;
            using (var stream = entry.Open())
            using (var sr = new StreamReader(stream, Encoding.UTF8, true)) {
                xml = sr.ReadToEnd();
            }
            int pos = 0;
            while (true) {
                int siStart = xml.IndexOf("<si", pos, StringComparison.Ordinal);
                if (siStart < 0) { break; }
                int siTagEnd = xml.IndexOf('>', siStart);
                if (siTagEnd < 0) { break; }
                if (xml[siStart + 3] != '>' && xml[siStart + 3] != ' ' && xml[siStart + 3] != '/') {
                    pos = siStart + 3;
                    continue;
                }
                int siEnd = xml.IndexOf("</si>", siTagEnd, StringComparison.Ordinal);
                if (siEnd < 0) { break; }
                string inner = xml.Substring(siTagEnd + 1, siEnd - siTagEnd - 1);
                var sb = new StringBuilder();
                int tPos = 0;
                while (true) {
                    int tStart = inner.IndexOf("<t", tPos, StringComparison.Ordinal);
                    if (tStart < 0) { break; }
                    int tTagEnd = inner.IndexOf('>', tStart);
                    if (tTagEnd < 0) { break; }
                    char afterT = inner[tStart + 2];
                    if (afterT != '>' && afterT != ' ' && afterT != '/') {
                        tPos = tStart + 2;
                        continue;
                    }
                    if (inner[tTagEnd - 1] == '/') {
                        tPos = tTagEnd + 1;
                        continue;
                    }
                    int tClose = inner.IndexOf("</t>", tTagEnd, StringComparison.Ordinal);
                    if (tClose < 0) { break; }
                    sb.Append(inner.Substring(tTagEnd + 1, tClose - tTagEnd - 1));
                    tPos = tClose + 4;
                }
                list.Add(sb.ToString());
                pos = siEnd + 5;
            }
            return list;
        }

        static string GetFirstSheetPath(ZipArchive zip) {
            string relId = null;
            var wb = zip.GetEntry("xl/workbook.xml");
            if (wb == null) { throw new InvalidOperationException("xl/workbook.xml introuvable."); }
            using (var stream = wb.Open())
            using (var reader = XmlReader.Create(stream, ReaderSettings())) {
                while (reader.Read()) {
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "sheet") {
                        relId = reader.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                        if (string.IsNullOrEmpty(relId)) { relId = reader.GetAttribute("id"); }
                        if (string.IsNullOrEmpty(relId)) { relId = reader.GetAttribute("r:id"); }
                        break;
                    }
                }
            }
            if (string.IsNullOrEmpty(relId)) { return "xl/worksheets/sheet1.xml"; }

            var rels = zip.GetEntry("xl/_rels/workbook.xml.rels");
            if (rels == null) { return "xl/worksheets/sheet1.xml"; }
            using (var stream = rels.Open())
            using (var reader = XmlReader.Create(stream, ReaderSettings())) {
                while (reader.Read()) {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship") { continue; }
                    if (reader.GetAttribute("Id") != relId) { continue; }
                    string target = reader.GetAttribute("Target") ?? "worksheets/sheet1.xml";
                    target = target.Replace('\\', '/').TrimStart('/');
                    if (target.StartsWith("xl/")) { return target; }
                    return "xl/" + target.TrimStart('.');
                }
            }
            return "xl/worksheets/sheet1.xml";
        }

        static string GetNamedSheetPath(ZipArchive zip, string sheetName) {
            string relId = null;
            var wb = zip.GetEntry("xl/workbook.xml");
            if (wb == null) { throw new InvalidOperationException("xl/workbook.xml introuvable."); }
            using (var stream = wb.Open())
            using (var reader = XmlReader.Create(stream, ReaderSettings())) {
                while (reader.Read()) {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "sheet") { continue; }
                    string name = reader.GetAttribute("name") ?? "";
                    if (!string.Equals(name, sheetName, StringComparison.OrdinalIgnoreCase)) { continue; }
                    relId = reader.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                    if (string.IsNullOrEmpty(relId)) { relId = reader.GetAttribute("id"); }
                    if (string.IsNullOrEmpty(relId)) { relId = reader.GetAttribute("r:id"); }
                    break;
                }
            }
            if (string.IsNullOrEmpty(relId)) { return null; }
            var rels = zip.GetEntry("xl/_rels/workbook.xml.rels");
            if (rels == null) { return null; }
            using (var stream = rels.Open())
            using (var reader = XmlReader.Create(stream, ReaderSettings())) {
                while (reader.Read()) {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship") { continue; }
                    if (reader.GetAttribute("Id") != relId) { continue; }
                    string target = reader.GetAttribute("Target") ?? "";
                    target = target.Replace('\\', '/').TrimStart('/');
                    if (target.StartsWith("xl/")) { return target; }
                    return "xl/" + target.TrimStart('.');
                }
            }
            return null;
        }

        static List<string[]> ReadSheet(ZipArchive zip, string sheetPath, List<string> shared, int columnCount, bool preferFormula) {
            var rows = new List<string[]>();
            var entry = zip.GetEntry(sheetPath);
            if (entry == null) { throw new InvalidOperationException("Feuille introuvable : " + sheetPath); }
            string xml;
            using (var stream = entry.Open())
            using (var sr = new StreamReader(stream, Encoding.UTF8, true)) {
                xml = sr.ReadToEnd();
            }

            var sharedFormulas = new Dictionary<int, string>();
            var hyperlinks = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (preferFormula) {
                LoadSheetHyperlinks(zip, sheetPath, xml, hyperlinks);
            }

            int pos = 0;
            while (true) {
                int rowStart = xml.IndexOf("<row", pos, StringComparison.Ordinal);
                if (rowStart < 0) { break; }
                int rowTagEnd = xml.IndexOf('>', rowStart);
                if (rowTagEnd < 0) { break; }
                int rowEnd = xml.IndexOf("</row>", rowTagEnd, StringComparison.Ordinal);
                if (rowEnd < 0) { break; }
                string rowXml = xml.Substring(rowTagEnd + 1, rowEnd - rowTagEnd - 1);
                var fields = NewEmptyRow(columnCount);
                int cPos = 0;
                while (true) {
                    int cStart = rowXml.IndexOf("<c", cPos, StringComparison.Ordinal);
                    if (cStart < 0) { break; }
                    int cTagEnd = rowXml.IndexOf('>', cStart);
                    if (cTagEnd < 0) { break; }
                    string openTag = rowXml.Substring(cStart, cTagEnd - cStart + 1);
                    string cellRef = GetXmlAttribute(openTag, "r");
                    string cellType = GetXmlAttribute(openTag, "t");
                    int col = ColIndex(cellRef);
                    string inner;
                    if (openTag.EndsWith("/>")) {
                        inner = "";
                        cPos = cTagEnd + 1;
                    }
                    else {
                        int cClose = rowXml.IndexOf("</c>", cTagEnd, StringComparison.Ordinal);
                        if (cClose < 0) { break; }
                        inner = rowXml.Substring(cTagEnd + 1, cClose - cTagEnd - 1);
                        cPos = cClose + 4;
                    }
                    if (col >= 1 && col <= columnCount) {
                        string value = "";
                        if (preferFormula) {
                            string formula = GetCellFormula(inner, sharedFormulas);
                            if (!string.IsNullOrEmpty(formula)) {
                                value = formula[0] == '=' ? formula : ("=" + formula);
                            }
                            else if (!string.IsNullOrEmpty(cellRef) && hyperlinks.ContainsKey(cellRef)) {
                                value = hyperlinks[cellRef];
                            }
                            else {
                                value = DecodeCellInner(inner, cellType, shared, false);
                            }
                        }
                        else {
                            value = DecodeCellInner(inner, cellType, shared, false);
                        }
                        fields[col - 1] = value == null ? "" : value.Trim();
                    }
                }
                AddIfNotBlank(rows, fields);
                pos = rowEnd + 6;
            }
            return rows;
        }

        static string GetCellFormula(string inner, Dictionary<int, string> sharedFormulas) {
            if (string.IsNullOrEmpty(inner)) { return ""; }
            int start = inner.IndexOf("<f", StringComparison.OrdinalIgnoreCase);
            if (start < 0) { return ""; }
            int gt = inner.IndexOf('>', start);
            if (gt < 0) { return ""; }
            string openTag = inner.Substring(start, gt - start + 1);
            string body = "";
            if (inner[gt - 1] != '/') {
                int end = inner.IndexOf("</f", gt + 1, StringComparison.OrdinalIgnoreCase);
                if (end > gt) {
                    body = XmlUnescape(inner.Substring(gt + 1, end - gt - 1)).Trim();
                }
            }
            string siStr = GetXmlAttribute(openTag, "si");
            int si;
            bool hasSi = int.TryParse(siStr, out si);
            if (!string.IsNullOrEmpty(body)) {
                if (hasSi) { sharedFormulas[si] = body; }
                return body;
            }
            if (hasSi && sharedFormulas.ContainsKey(si)) {
                return sharedFormulas[si];
            }
            return "";
        }

        static void LoadSheetHyperlinks(ZipArchive zip, string sheetPath, string sheetXml, Dictionary<string, string> map) {
            var rels = ReadSheetRelationships(zip, sheetPath);
            int pos = 0;
            while (true) {
                int i = sheetXml.IndexOf("<hyperlink ", pos, StringComparison.Ordinal);
                if (i < 0) { break; }
                int end = sheetXml.IndexOf('>', i);
                if (end < 0) { break; }
                string tag = sheetXml.Substring(i, end - i + 1);
                string cellRef = GetXmlAttribute(tag, "ref");
                string rid = GetXmlAttribute(tag, "r:id");
                if (string.IsNullOrEmpty(rid)) { rid = GetXmlAttribute(tag, "id"); }
                string location = GetXmlAttribute(tag, "location");
                string target = "";
                if (!string.IsNullOrEmpty(rid) && rels.ContainsKey(rid)) {
                    target = rels[rid];
                }
                else if (!string.IsNullOrEmpty(location)) {
                    target = location;
                }
                target = DecodeHyperlinkTarget(target);
                if (!string.IsNullOrEmpty(cellRef) && !string.IsNullOrEmpty(target) && cellRef.IndexOf(':') < 0) {
                    map[cellRef] = target;
                }
                pos = end + 1;
            }
        }

        static Dictionary<string, string> ReadSheetRelationships(ZipArchive zip, string sheetPath) {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrEmpty(sheetPath)) { return map; }
            string normalized = sheetPath.Replace('\\', '/');
            int slash = normalized.LastIndexOf('/');
            if (slash < 0) { return map; }
            string relsPath = normalized.Substring(0, slash) + "/_rels/" + normalized.Substring(slash + 1) + ".rels";
            var entry = zip.GetEntry(relsPath);
            if (entry == null) { return map; }
            string xml;
            using (var stream = entry.Open())
            using (var sr = new StreamReader(stream, Encoding.UTF8, true)) {
                xml = sr.ReadToEnd();
            }
            int pos = 0;
            while (true) {
                int i = xml.IndexOf("<Relationship ", pos, StringComparison.Ordinal);
                if (i < 0) { break; }
                int end = xml.IndexOf('>', i);
                if (end < 0) { break; }
                string tag = xml.Substring(i, end - i + 1);
                string id = GetXmlAttribute(tag, "Id");
                string target = GetXmlAttribute(tag, "Target");
                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target)) {
                    map[id] = XmlUnescape(target);
                }
                pos = end + 1;
            }
            return map;
        }

        static string DecodeHyperlinkTarget(string target) {
            if (string.IsNullOrEmpty(target)) { return ""; }
            target = XmlUnescape(target).Trim();
            if (target.StartsWith("file:///", StringComparison.OrdinalIgnoreCase)) {
                string rest = target.Substring(8);
                try { rest = Uri.UnescapeDataString(rest); } catch { }
                return rest.Replace('/', '\\');
            }
            if (target.StartsWith("file:", StringComparison.OrdinalIgnoreCase)) {
                try { return new Uri(target).LocalPath; } catch { }
            }
            return target;
        }

        static string GetXmlAttribute(string openTag, string name) {
            string pattern = name + "=\"";
            int i = openTag.IndexOf(pattern, StringComparison.Ordinal);
            if (i < 0) {
                pattern = name + "='";
                i = openTag.IndexOf(pattern, StringComparison.Ordinal);
                if (i < 0) { return ""; }
            }
            int start = i + pattern.Length;
            int end = openTag.IndexOf(openTag[start - 1], start);
            if (end < 0) { return ""; }
            return openTag.Substring(start, end - start);
        }

        static string DecodeCellInner(string inner, string cellType, List<string> shared, bool preferFormula) {
            if (string.IsNullOrEmpty(inner)) { return ""; }
            if (preferFormula) {
                string formula = XmlUnescape(ExtractTagText(inner, "f"));
                if (!string.IsNullOrEmpty(formula)) {
                    formula = formula.Trim();
                    if (formula.Length > 0 && formula[0] != '=') {
                        formula = "=" + formula;
                    }
                    return formula;
                }
            }
            string v = ExtractTagText(inner, "v");
            string t = ExtractTagText(inner, "t");
            if (cellType == "s") {
                int idx;
                if (!string.IsNullOrEmpty(v) && int.TryParse(v, out idx) && idx >= 0 && idx < shared.Count) {
                    return shared[idx];
                }
                return "";
            }
            if (cellType == "inlineStr" || cellType == "str") {
                if (!string.IsNullOrEmpty(t)) { return t; }
                return v ?? "";
            }
            if (cellType == "b") {
                return v == "1" ? "TRUE" : "FALSE";
            }
            if (!string.IsNullOrEmpty(v)) { return v; }
            return t ?? "";
        }

        static string ExtractTagText(string xml, string tag) {
            string open = "<" + tag;
            int start = xml.IndexOf(open, StringComparison.OrdinalIgnoreCase);
            if (start < 0) { return ""; }
            int gt = xml.IndexOf('>', start);
            if (gt < 0) { return ""; }
            if (gt > start && xml[gt - 1] == '/') { return ""; }
            int end = xml.IndexOf("</" + tag, gt + 1, StringComparison.OrdinalIgnoreCase);
            if (end < 0) { return ""; }
            return xml.Substring(gt + 1, end - gt - 1);
        }

        static void AddIfNotBlank(List<string[]> rows, string[] fields) {
            if (fields == null) { return; }
            for (int i = 0; i < fields.Length; i++) {
                if (!string.IsNullOrWhiteSpace(fields[i])) {
                    rows.Add(fields);
                    return;
                }
            }
        }

        static string[] NewEmptyRow(int columnCount) {
            var fields = new string[columnCount];
            for (int i = 0; i < columnCount; i++) { fields[i] = ""; }
            return fields;
        }

        static int ColIndex(string cellRef) {
            int n = 0;
            if (string.IsNullOrEmpty(cellRef)) { return 0; }
            for (int i = 0; i < cellRef.Length; i++) {
                char ch = cellRef[i];
                if (ch >= 'A' && ch <= 'Z') { n = n * 26 + (ch - 'A' + 1); }
                else if (ch >= 'a' && ch <= 'z') { n = n * 26 + (ch - 'a' + 1); }
                else { break; }
            }
            return n;
        }

        static string ColName(int index) {
            var sb = new StringBuilder();
            int n = index;
            while (n > 0) {
                n--;
                sb.Insert(0, (char)('A' + (n % 26)));
                n /= 26;
            }
            return sb.ToString();
        }

        static XmlReaderSettings ReaderSettings() {
            return new XmlReaderSettings {
                IgnoreComments = true,
                IgnoreWhitespace = false,
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null
            };
        }

        static void WriteZipText(ZipArchive zip, string path, string content) {
            var entry = zip.CreateEntry(path, CompressionLevel.Fastest);
            using (var stream = entry.Open())
            using (var writer = new StreamWriter(stream, new UTF8Encoding(false))) {
                writer.Write(content);
            }
        }

        static string GetHyperlinkCachedText(string formulaBody) {
            if (string.IsNullOrEmpty(formulaBody)) { return ""; }
            var quotes = new List<string>();
            for (int i = 0; i < formulaBody.Length; i++) {
                if (formulaBody[i] != '"') { continue; }
                i++;
                var sb = new StringBuilder();
                while (i < formulaBody.Length) {
                    if (formulaBody[i] == '"') {
                        if (i + 1 < formulaBody.Length && formulaBody[i + 1] == '"') {
                            sb.Append('"');
                            i += 2;
                            continue;
                        }
                        break;
                    }
                    sb.Append(formulaBody[i]);
                    i++;
                }
                quotes.Add(sb.ToString());
            }
            if (quotes.Count >= 2 && !string.IsNullOrEmpty(quotes[1])) {
                return quotes[1];
            }
            if (quotes.Count >= 1 && !string.IsNullOrEmpty(quotes[0])) {
                return quotes[0];
            }
            return formulaBody;
        }

        static bool IsExcelNumberText(string value) {
            if (string.IsNullOrEmpty(value)) { return false; }
            int i = 0;
            int n = value.Length;
            if (value[0] == '-') {
                i = 1;
                if (i >= n) { return false; }
            }
            int intDigits = 0;
            if (value[i] == '0') {
                intDigits = 1;
                i++;
                if (i < n && value[i] >= '0' && value[i] <= '9') { return false; }
            }
            else if (value[i] >= '1' && value[i] <= '9') {
                while (i < n && value[i] >= '0' && value[i] <= '9') {
                    intDigits++;
                    i++;
                }
            }
            else {
                return false;
            }
            if (intDigits > 15) { return false; }
            if (i < n && value[i] == '.') {
                i++;
                int frac = 0;
                while (i < n && value[i] >= '0' && value[i] <= '9') {
                    frac++;
                    i++;
                }
                if (frac == 0) { return false; }
            }
            if (i < n && (value[i] == 'e' || value[i] == 'E')) {
                i++;
                if (i < n && (value[i] == '+' || value[i] == '-')) { i++; }
                int exp = 0;
                while (i < n && value[i] >= '0' && value[i] <= '9') {
                    exp++;
                    i++;
                }
                if (exp == 0) { return false; }
            }
            return i == n;
        }

        static string ToOpenXmlHyperlinkFormulaBody(string formulaBody) {
            if (string.IsNullOrEmpty(formulaBody)) { return formulaBody; }
            int i = 0;
            while (i < formulaBody.Length && (formulaBody[i] == ' ' || formulaBody[i] == '\t')) { i++; }
            string rest = formulaBody.Substring(i);
            string name;
            int afterName;
            if (rest.StartsWith("LIEN_HYPERTEXTE", StringComparison.OrdinalIgnoreCase)) {
                name = "HYPERLINK";
                afterName = i + 15;
            }
            else if (rest.StartsWith("HYPERLINK", StringComparison.OrdinalIgnoreCase)) {
                name = "HYPERLINK";
                afterName = i + 9;
            }
            else {
                return formulaBody;
            }
            while (afterName < formulaBody.Length && (formulaBody[afterName] == ' ' || formulaBody[afterName] == '\t')) { afterName++; }
            if (afterName >= formulaBody.Length || formulaBody[afterName] != '(') { return formulaBody; }
            var sb = new StringBuilder();
            sb.Append(name);
            bool inQuote = false;
            for (int k = afterName; k < formulaBody.Length; k++) {
                char ch = formulaBody[k];
                if (ch == '"') {
                    sb.Append(ch);
                    if (inQuote && k + 1 < formulaBody.Length && formulaBody[k + 1] == '"') {
                        sb.Append('"');
                        k++;
                    }
                    else {
                        inQuote = !inQuote;
                    }
                    continue;
                }
                if (!inQuote && ch == ';') {
                    sb.Append(',');
                    continue;
                }
                sb.Append(ch);
            }
            return sb.ToString();
        }

        static bool IsHyperlinkFormula(string value) {
            if (string.IsNullOrEmpty(value) || value[0] != '=') { return false; }
            int i = 1;
            while (i < value.Length && (value[i] == ' ' || value[i] == '\t')) { i++; }
            if (i >= value.Length) { return false; }
            string rest = value.Substring(i);
            return rest.StartsWith("HYPERLINK", StringComparison.OrdinalIgnoreCase)
                || rest.StartsWith("LIEN_HYPERTEXTE", StringComparison.OrdinalIgnoreCase);
        }

        static string XmlEscape(string value) {
            if (string.IsNullOrEmpty(value)) { return ""; }
            return System.Security.SecurityElement.Escape(value) ?? "";
        }

        static string XmlUnescape(string value) {
            if (string.IsNullOrEmpty(value)) { return ""; }
            return value.Replace("&quot;", "\"").Replace("&apos;", "'").Replace("&lt;", "<").Replace("&gt;", ">").Replace("&amp;", "&");
        }

        const string ContentTypes = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>";
        const string RootRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>";
        const string WorkbookXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>";
        const string WorkbookRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/><Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>";
        const string StylesXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf/></cellStyleXfs><cellXfs count=\"1\"><xf/></cellXfs></styleSheet>";
    }
}
'@
    Add-Type -TypeDefinition $xlsxMemorySource -ReferencedAssemblies @('System.IO.Compression.dll', 'System.IO.Compression.FileSystem.dll', 'System.Xml.dll', 'System.dll')
}

function Test-BlankCsvField {
    param([string]$Value)

    if ($null -eq $Value) {
        return $true
    }

    return [string]::IsNullOrEmpty($Value.Trim())
}

function Get-CsvRowKey {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string[]]$Fields
    )

    if ($Fields.Count -lt 19) {
        throw "Ligne invalide : seulement $($Fields.Count) colonne(s), 19 attendues minimum."
    }

    return ($Fields[0..18] -join [char]0x1F)
}

function Split-DelimitedCsvLine {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Line,

        [Parameter(Mandatory = $true)]
        [char]$Delimiter
    )

    $fields = New-Object System.Collections.Generic.List[string]
    $sb = New-Object System.Text.StringBuilder
    $inQuotes = $false
    $len = $Line.Length

    for ($i = 0; $i -lt $len; $i++) {
        $ch = $Line[$i]
        if ($ch -eq '"') {
            if ($inQuotes -and ($i + 1) -lt $len -and $Line[$i + 1] -eq '"') {
                [void]$sb.Append('"')
                $i++
            }
            else {
                $inQuotes = -not $inQuotes
            }
        }
        elseif ($ch -eq $Delimiter -and -not $inQuotes) {
            [void]$fields.Add($sb.ToString())
            [void]$sb.Clear()
        }
        else {
            [void]$sb.Append($ch)
        }
    }

    [void]$fields.Add($sb.ToString())
    return , $fields.ToArray()
}

function Join-DelimitedCsvLine {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Fields,

        [Parameter(Mandatory = $true)]
        [char]$Delimiter
    )

    $parts = foreach ($field in $Fields) {
        $value = if ($null -eq $field) { '' } else { [string]$field }
        if ($value.Contains([string]$Delimiter) -or $value.Contains('"') -or $value.Contains("`r") -or $value.Contains("`n")) {
            '"' + ($value -replace '"', '""') + '"'
        }
        else {
            $value
        }
    }

    return ($parts -join $Delimiter)
}

function Normalize-CsvFields {
    param(
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        [string[]]$Fields,
        [int]$ExpectedColumnCount = 20
    )

    $normalized = New-Object string[] $ExpectedColumnCount
    for ($i = 0; $i -lt $ExpectedColumnCount; $i++) {
        if ($i -lt $Fields.Count -and $null -ne $Fields[$i]) {
            $normalized[$i] = ([string]$Fields[$i]).Trim()
        }
        else {
            $normalized[$i] = ''
        }
    }
    Write-Output -NoEnumerate $normalized
}

function ConvertTo-ExcelColumnName {
    param([Parameter(Mandatory = $true)][int]$Index)

    if ($Index -lt 1) {
        throw "Index de colonne invalide : $Index"
    }

    $name = ''
    $n = $Index
    while ($n -gt 0) {
        $n--
        $name = [char](65 + ($n % 26)) + $name
        $n = [math]::Floor($n / 26)
    }
    return $name
}

function ConvertFrom-ExcelColumnName {
    param([Parameter(Mandatory = $true)][string]$Name)

    $n = 0
    foreach ($ch in $Name.ToUpperInvariant().ToCharArray()) {
        if ($ch -lt 'A' -or $ch -gt 'Z') {
            throw "Nom de colonne Excel invalide : $Name"
        }
        $n = ($n * 26) + ([int][char]$ch - 64)
    }
    return $n
}

function Get-XmlAttr {
    param(
        $Node,
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if ($null -eq $Node) {
        return ''
    }

    if ($Node -is [System.Xml.XmlElement]) {
        foreach ($attr in $Node.Attributes) {
            if ($attr.LocalName -eq $Name -or $attr.Name -eq $Name) {
                return [string]$attr.Value
            }
        }
        return ''
    }

    return ''
}

function Get-XmlChildInnerText {
    param(
        $Node,
        [Parameter(Mandatory = $true)]
        [string]$LocalName
    )

    if ($null -eq $Node) {
        return ''
    }

    $child = $Node.SelectSingleNode("*[local-name()='$LocalName']")
    if ($null -eq $child) {
        return ''
    }
    return [string]$child.InnerText
}

function Escape-XmlText {
    param([AllowNull()][string]$Value)

    if ($null -eq $Value) {
        return ''
    }

    return [System.Security.SecurityElement]::Escape($Value)
}

function Read-ZipEntryText {
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.Compression.ZipArchive]$Zip,

        [Parameter(Mandatory = $true)]
        [string]$EntryPath
    )

    $normalized = ($EntryPath -replace '\\', '/').TrimStart('/')
    $entry = $Zip.GetEntry($normalized)
    if ($null -eq $entry) {
        $entry = $Zip.Entries | Where-Object { $_.FullName -eq $normalized } | Select-Object -First 1
    }
    if ($null -eq $entry) {
        return $null
    }

    $stream = $entry.Open()
    try {
        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8, $true)
        try {
            return $reader.ReadToEnd()
        }
        finally {
            $reader.Dispose()
        }
    }
    finally {
        $stream.Dispose()
    }
}

function Get-XlsxSharedStrings {
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.Compression.ZipArchive]$Zip
    )

    $xmlText = Read-ZipEntryText -Zip $Zip -EntryPath 'xl/sharedStrings.xml'
    if ([string]::IsNullOrEmpty($xmlText)) {
        return @()
    }

    [xml]$doc = $xmlText
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($si in @($doc.SelectNodes("//*[local-name()='si']"))) {
        $parts = @($si.SelectNodes(".//*[local-name()='t']"))
        if ($parts.Count -eq 0) {
            [void]$list.Add('')
        }
        else {
            $chunks = foreach ($part in $parts) {
                if ($null -ne $part.InnerText) { [string]$part.InnerText } else { '' }
            }
            [void]$list.Add(($chunks -join ''))
        }
    }
    Write-Output -NoEnumerate $list.ToArray()
}

function Get-XlsxFirstSheetPath {
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.Compression.ZipArchive]$Zip
    )

    $workbookXml = Read-ZipEntryText -Zip $Zip -EntryPath 'xl/workbook.xml'
    if ([string]::IsNullOrEmpty($workbookXml)) {
        throw 'Classeur OpenXML invalide : xl/workbook.xml introuvable.'
    }

    [xml]$wb = $workbookXml
    $firstSheet = $wb.SelectSingleNode("//*[local-name()='sheets']/*[local-name()='sheet'][1]")
    if ($null -eq $firstSheet) {
        throw 'Aucune feuille trouvee dans le classeur.'
    }

    $relId = Get-XmlAttr -Node $firstSheet -Name 'id'
    if ([string]::IsNullOrEmpty($relId)) {
        $relId = [string]$firstSheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    }

    $relsXml = Read-ZipEntryText -Zip $Zip -EntryPath 'xl/_rels/workbook.xml.rels'
    if ([string]::IsNullOrEmpty($relsXml)) {
        return 'xl/worksheets/sheet1.xml'
    }

    [xml]$rels = $relsXml
    $relNode = $null
    foreach ($node in @($rels.SelectNodes("//*[local-name()='Relationship']"))) {
        if ((Get-XmlAttr -Node $node -Name 'Id') -eq $relId) {
            $relNode = $node
            break
        }
    }
    if ($null -eq $relNode) {
        return 'xl/worksheets/sheet1.xml'
    }

    $target = Get-XmlAttr -Node $relNode -Name 'Target'
    $target = ($target -replace '\\', '/')
    if ($target.StartsWith('/')) {
        return $target.TrimStart('/')
    }
    if ($target.StartsWith('xl/')) {
        return $target
    }
    return 'xl/' + $target.TrimStart('./')
}

function Get-XlsxCellText {
    param(
        $Cell,
        [AllowEmptyString()]
        [AllowEmptyCollection()]
        [string[]]$SharedStrings
    )

    if ($null -eq $Cell) {
        return ''
    }

    $type = Get-XmlAttr -Node $Cell -Name 't'
    if ($type -eq 's') {
        $idxText = Get-XmlChildInnerText -Node $Cell -LocalName 'v'
        if ([string]::IsNullOrEmpty($idxText)) {
            return ''
        }
        $idx = [int]$idxText
        if ($idx -ge 0 -and $idx -lt $SharedStrings.Count) {
            return [string]$SharedStrings[$idx]
        }
        return ''
    }

    if ($type -eq 'inlineStr') {
        $parts = @($Cell.SelectNodes(".//*[local-name()='t']"))
        if ($parts.Count -eq 0) {
            return ''
        }
        $chunks = foreach ($part in $parts) {
            if ($null -ne $part.InnerText) { [string]$part.InnerText } else { '' }
        }
        return ($chunks -join '')
    }

    if ($type -eq 'b') {
        $v = Get-XmlChildInnerText -Node $Cell -LocalName 'v'
        if ($v -eq '1') { return 'TRUE' }
        return 'FALSE'
    }

    return (Get-XmlChildInnerText -Node $Cell -LocalName 'v')
}

function Invoke-CleanupProgress {
    param(
        [scriptblock]$Callback,
        [string]$Message
    )

    if ($null -eq $Callback -or [string]::IsNullOrWhiteSpace($Message)) {
        return
    }

    & $Callback $Message
}

function Import-XlsxWorkbookToMemory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [int]$ExpectedColumnCount = 20,

        [switch]$PreferFormula,

        [scriptblock]$ProgressCallback
    )

    $fileInfo = Get-Item -LiteralPath $Path
    $sizeBytes = [double]$fileInfo.Length
    $sizeKo = [int]([Math]::Round($sizeBytes / 1024.0))
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Chargement en memoire : {0} Ko..." -f $sizeKo)
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Lecture OpenXML en memoire...'
    $rows = [Nono.XlsxMemoryIO]::ReadFirstSheet($bytes, [int]$ExpectedColumnCount, [bool]$PreferFormula)
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Feuille chargee : {0} ligne(s)." -f $rows.Count)
    return $rows
}

function Export-XlsxWorkbookFromMemory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.IEnumerable]$Rows,

        [int]$ExpectedColumnCount = 20,

        [scriptblock]$ProgressCallback
    )

    $directory = Split-Path -Parent $Path
    if (-not [string]::IsNullOrEmpty($directory) -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }

    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Ecriture Excel en memoire...'
    $bytes = [Nono.XlsxMemoryIO]::WriteFirstSheet($Rows, [int]$ExpectedColumnCount)
    if (Test-Path -LiteralPath $Path) {
        Remove-Item -LiteralPath $Path -Force
    }
    [System.IO.File]::WriteAllBytes($Path, $bytes)
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Fichier ecrit ({0} Ko)." -f ([int]([Math]::Round(([double]$bytes.Length) / 1024.0))))
}

function Invoke-CsvRowsDuplicateCleanup {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.IList]$DataRows,

        [scriptblock]$ProgressCallback
    )

    $warnings = New-Object System.Collections.Generic.List[string]
    $messages = New-Object System.Collections.Generic.List[string]
    $groups = @{}

    Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Nettoyage des doublons en memoire...'
    foreach ($row in $DataRows) {
        $key = $row.Key
        if (-not $groups.ContainsKey($key)) {
            $groups[$key] = New-Object System.Collections.Generic.List[object]
        }
        [void]$groups[$key].Add($row)
    }

    $linesToRemove = New-Object System.Collections.Generic.HashSet[int]
    foreach ($key in $groups.Keys) {
        $group = $groups[$key]
        if ($group.Count -le 1) {
            continue
        }

        $blankRows = New-Object System.Collections.Generic.List[object]
        $filledRows = New-Object System.Collections.Generic.List[object]
        foreach ($row in $group) {
            if ($row.Col20Blank) {
                [void]$blankRows.Add($row)
            }
            else {
                [void]$filledRows.Add($row)
            }
        }

        if ($blankRows.Count -eq 0) {
            $lineNumbers = ($group | ForEach-Object { $_.LineNumber } | Sort-Object) -join ', '
            [void]$warnings.Add("Doublon détecté (lignes $lineNumbers) : aucune 20e colonne vide, aucune suppression.")
            continue
        }

        if ($filledRows.Count -eq 0) {
            $lineNumbers = ($group | ForEach-Object { $_.LineNumber } | Sort-Object) -join ', '
            [void]$warnings.Add("Doublon détecté (lignes $lineNumbers) : toutes les 20e colonnes sont vides, aucune suppression.")
            continue
        }

        foreach ($row in $blankRows) {
            [void]$linesToRemove.Add([int]$row.LineNumber)
        }
    }

    $removedLines = @($linesToRemove | Sort-Object)
    $keptRows = New-Object System.Collections.Generic.List[object]
    foreach ($row in $DataRows) {
        if (-not $linesToRemove.Contains([int]$row.LineNumber)) {
            [void]$keptRows.Add($row)
        }
    }

    if ($removedLines.Count -eq 0) {
        [void]$messages.Add('Aucune ligne à supprimer.')
    }
    else {
        [void]$messages.Add("$($removedLines.Count) ligne(s) à supprimer (n° CSV) : $($removedLines -join ', ')")
    }

    return [PSCustomObject]@{
        KeptRows     = $keptRows
        RemovedLines = $removedLines
        Warnings     = $warnings
        Messages     = $messages
    }
}

function Convert-XlsxFileToCsv {
    param(
        [Parameter(Mandatory = $true)]
        [string]$XlsxPath,

        [Parameter(Mandatory = $true)]
        [string]$CsvPath,

        [int]$ExpectedColumnCount = 20,

        [char]$Delimiter = ';',

        [scriptblock]$ProgressCallback
    )

    if (Test-Path -LiteralPath $CsvPath) {
        Remove-Item -LiteralPath $CsvPath -Force
    }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($XlsxPath)
    try {
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Ouverture du classeur...'
        $shared = Get-XlsxSharedStrings -Zip $zip
        if ($null -eq $shared) {
            $shared = [string[]]@()
        }
        elseif ($shared -isnot [string[]]) {
            $shared = [string[]]@($shared)
        }
        Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Chaines partagees : {0}" -f $shared.Count)
        $sheetPath = Get-XlsxFirstSheetPath -Zip $zip
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Lecture de la 1re feuille...'
        $sheetXml = Read-ZipEntryText -Zip $zip -EntryPath $sheetPath
        if ([string]::IsNullOrEmpty($sheetXml)) {
            throw "Feuille introuvable dans le classeur : $sheetPath"
        }

        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Analyse XML de la feuille...'
        [xml]$sheet = $sheetXml

        $lines = New-Object System.Collections.Generic.List[string]
        $rows = @($sheet.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']"))
        if ($rows.Count -eq 0) {
            Write-CsvFileLines -Path $CsvPath -Lines @() -Encoding ([System.Text.UTF8Encoding]::new($true))
            return
        }

        $rowCount = $rows.Count
        $processed = 0
        $lastReport = [datetime]::MinValue
        $reportEvery = [Math]::Max(100, [int][Math]::Ceiling($rowCount / 20.0))
        Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Conversion Excel -> CSV : {0} ligne(s) a lire..." -f $rowCount)

        foreach ($row in $rows) {
            $processed++
            $now = Get-Date
            if (($processed -eq 1) -or ($processed -eq $rowCount) -or (($processed % $reportEvery) -eq 0) -or (($now - $lastReport).TotalMilliseconds -ge 400)) {
                Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Lecture Excel : {0}/{1} lignes..." -f $processed, $rowCount)
                $lastReport = $now
            }
            $fields = New-Object string[] $ExpectedColumnCount
            for ($i = 0; $i -lt $ExpectedColumnCount; $i++) {
                $fields[$i] = ''
            }

            foreach ($cell in @($row.SelectNodes("*[local-name()='c']"))) {
                $ref = Get-XmlAttr -Node $cell -Name 'r'
                if ([string]::IsNullOrEmpty($ref)) {
                    continue
                }
                $match = [regex]::Match($ref, '^([A-Za-z]+)')
                if (-not $match.Success) {
                    continue
                }
                $colIndex = ConvertFrom-ExcelColumnName -Name $match.Groups[1].Value
                if ($colIndex -lt 1 -or $colIndex -gt $ExpectedColumnCount) {
                    continue
                }
                $fields[$colIndex - 1] = (Get-XlsxCellText -Cell $cell -SharedStrings $shared).Trim()
            }

            $allBlank = $true
            foreach ($f in $fields) {
                if (-not [string]::IsNullOrWhiteSpace($f)) {
                    $allBlank = $false
                    break
                }
            }
            if ($allBlank) {
                continue
            }

            [void]$lines.Add((Join-DelimitedCsvLine -Fields ([string[]]$fields) -Delimiter $Delimiter))
        }

        Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Ecriture CSV temporaire ({0} ligne(s))..." -f $lines.Count)
        Write-CsvFileLines -Path $CsvPath -Lines $lines.ToArray() -Encoding ([System.Text.UTF8Encoding]::new($true))
    }
    finally {
        $zip.Dispose()
    }
}

function Convert-CsvFileToXlsx {
    param(
        [Parameter(Mandatory = $true)]
        [string]$CsvPath,

        [Parameter(Mandatory = $true)]
        [string]$XlsxPath,

        [Parameter(Mandatory = $true)]
        [char]$Delimiter,

        [int]$ExpectedColumnCount = 20,

        [scriptblock]$ProgressCallback
    )

    $csvRead = Read-CsvFileLines -Path $CsvPath
    $rawLines = @($csvRead.Lines)
    while ($rawLines.Count -gt 0 -and [string]::IsNullOrEmpty($rawLines[$rawLines.Count - 1])) {
        if ($rawLines.Count -eq 1) {
            $rawLines = @()
        }
        else {
            $rawLines = $rawLines[0..($rawLines.Count - 2)]
        }
    }

    $sharedMap = New-Object 'System.Collections.Generic.Dictionary[string,int]'
    $sharedList = New-Object System.Collections.Generic.List[string]

    function Get-SharedIndex([string]$Text) {
        if ($sharedMap.ContainsKey($Text)) {
            return $sharedMap[$Text]
        }
        $idx = $sharedList.Count
        [void]$sharedList.Add($Text)
        $sharedMap[$Text] = $idx
        return $idx
    }

    $sheetRowsXml = New-Object System.Text.StringBuilder
    $rowNum = 0
    $lineCount = $rawLines.Count
    $processed = 0
    $lastReport = [datetime]::MinValue
    $reportEvery = [Math]::Max(100, [int][Math]::Ceiling([Math]::Max(1, $lineCount) / 20.0))
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Construction Excel : {0} ligne(s) CSV..." -f $lineCount)
    foreach ($line in $rawLines) {
        $processed++
        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }
        $now = Get-Date
        if (($processed -eq 1) -or ($processed -eq $lineCount) -or (($processed % $reportEvery) -eq 0) -or (($now - $lastReport).TotalMilliseconds -ge 400)) {
            Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Ecriture Excel : {0}/{1} lignes..." -f $processed, $lineCount)
            $lastReport = $now
        }
        $rowNum++
        $fields = Normalize-CsvFields -Fields (Split-DelimitedCsvLine -Line $line -Delimiter $Delimiter) -ExpectedColumnCount $ExpectedColumnCount
        [void]$sheetRowsXml.Append("<row r=`"$rowNum`">")
        for ($c = 0; $c -lt $ExpectedColumnCount; $c++) {
            $value = $fields[$c]
            $colName = ConvertTo-ExcelColumnName -Index ($c + 1)
            $cellRef = "$colName$rowNum"
            if ([string]::IsNullOrEmpty($value)) {
                continue
            }
            $idx = Get-SharedIndex $value
            [void]$sheetRowsXml.Append("<c r=`"$cellRef`" t=`"s`"><v>$idx</v></c>")
        }
        [void]$sheetRowsXml.Append('</row>')
    }

    $sharedXml = New-Object System.Text.StringBuilder
    [void]$sharedXml.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sharedXml.Append("<sst xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`" count=`"$($sharedList.Count)`" uniqueCount=`"$($sharedList.Count)`">")
    foreach ($text in $sharedList) {
        $escaped = Escape-XmlText -Value $text
        [void]$sharedXml.Append("<si><t xml:space=`"preserve`">$escaped</t></si>")
    }
    [void]$sharedXml.Append('</sst>')

    $sheetXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>$($sheetRowsXml.ToString())</sheetData>
</worksheet>
"@

    $workbookXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
'@

    $workbookRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
'@

    $rootRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@

    $contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>
'@

    $stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>
'@

    $directory = Split-Path -Parent $XlsxPath
    if (-not [string]::IsNullOrEmpty($directory) -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }
    if (Test-Path -LiteralPath $XlsxPath) {
        Remove-Item -LiteralPath $XlsxPath -Force
    }

    $utf8NoBom = New-Object System.Text.UTF8Encoding $false
    $zip = [System.IO.Compression.ZipFile]::Open($XlsxPath, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        function Add-ZipTextEntry([string]$PathInZip, [string]$Content) {
            $entry = $zip.CreateEntry($PathInZip, [System.IO.Compression.CompressionLevel]::Optimal)
            $stream = $entry.Open()
            try {
                $writer = New-Object System.IO.StreamWriter($stream, $utf8NoBom)
                try {
                    $writer.Write($Content)
                }
                finally {
                    $writer.Dispose()
                }
            }
            finally {
                $stream.Dispose()
            }
        }

        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Assemblage du fichier .xlsx...'
        Add-ZipTextEntry '[Content_Types].xml' $contentTypes
        Add-ZipTextEntry '_rels/.rels' $rootRels
        Add-ZipTextEntry 'xl/workbook.xml' $workbookXml
        Add-ZipTextEntry 'xl/_rels/workbook.xml.rels' $workbookRels
        Add-ZipTextEntry 'xl/worksheets/sheet1.xml' $sheetXml
        Add-ZipTextEntry 'xl/sharedStrings.xml' $sharedXml.ToString()
        Add-ZipTextEntry 'xl/styles.xml' $stylesXml
    }
    finally {
        $zip.Dispose()
    }
}

function Test-Utf16LePayload {
    param([byte[]]$Bytes, [int]$Offset = 0)

    if ($null -eq $Bytes) {
        return $false
    }
    $len = $Bytes.Length - $Offset
    if ($len -lt 4 -or ($len % 2) -ne 0) {
        return $false
    }

    $limit = [Math]::Min($Bytes.Length, $Offset + 200)
    $pairs = 0
    $nulls = 0
    for ($i = $Offset + 1; $i -lt $limit; $i += 2) {
        $pairs++
        if ($Bytes[$i] -eq 0) {
            $nulls++
        }
    }
    return ($pairs -ge 10 -and ($nulls / $pairs) -gt 0.6)
}

function Read-CsvFileLines {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $bytes = [System.IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        $text = [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
        return [PSCustomObject]@{
            Lines    = @($text -split "`r`n|`n|`r", [System.StringSplitOptions]::None)
            Encoding = [System.Text.Encoding]::Unicode
        }
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        $text = [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2)
        return [PSCustomObject]@{
            Lines    = @($text -split "`r`n|`n|`r", [System.StringSplitOptions]::None)
            Encoding = [System.Text.Encoding]::BigEndianUnicode
        }
    }
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        $text = [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
        return [PSCustomObject]@{
            Lines    = @($text -split "`r`n|`n|`r", [System.StringSplitOptions]::None)
            Encoding = [System.Text.UTF8Encoding]::new($true)
        }
    }
    if (Test-Utf16LePayload -Bytes $bytes -Offset 0) {
        $text = [System.Text.Encoding]::Unicode.GetString($bytes)
        return [PSCustomObject]@{
            Lines    = @($text -split "`r`n|`n|`r", [System.StringSplitOptions]::None)
            Encoding = [System.Text.Encoding]::Unicode
        }
    }

    $utf8 = New-Object System.Text.UTF8Encoding $false, $true
    try {
        $text = $utf8.GetString($bytes)
        return [PSCustomObject]@{
            Lines    = @($text -split "`r`n|`n|`r", [System.StringSplitOptions]::None)
            Encoding = [System.Text.UTF8Encoding]::new($true)
        }
    }
    catch {
        $ansi = [System.Text.Encoding]::Default
        $text = $ansi.GetString($bytes)
        return [PSCustomObject]@{
            Lines    = @($text -split "`r`n|`n|`r", [System.StringSplitOptions]::None)
            Encoding = $ansi
        }
    }
}

function Write-CsvFileLines {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$Lines,

        [Parameter(Mandatory = $true)]
        [System.Text.Encoding]$Encoding
    )

    $content = ($Lines -join "`r`n")
    if ($Lines.Count -gt 0) {
        $content += "`r`n"
    }
    [System.IO.File]::WriteAllText($Path, $content, $Encoding)
}

function Invoke-CsvDuplicateCleanup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InputPath,

        [string]$OutputPath,

        [bool]$HasHeader = $true,

        [switch]$PreviewOnly,

        [scriptblock]$ProgressCallback
    )

    $warnings = New-Object System.Collections.Generic.List[string]
    $messages = New-Object System.Collections.Generic.List[string]

    if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
        throw "Fichier introuvable : $InputPath"
    }

    $resolvedInput = (Resolve-Path -LiteralPath $InputPath).Path
    $extension = [System.IO.Path]::GetExtension($resolvedInput).ToLowerInvariant()
    if ($extension -notin @('.xlsx', '.xlsm')) {
        throw "Format non supporté ($extension). Utilisez un fichier .xlsx (OpenXML). Les .xls anciens ne sont pas supportés sans Excel."
    }

    $resolvedOutput = if ([string]::IsNullOrWhiteSpace($OutputPath)) {
        $resolvedInput
    }
    else {
        $out = [System.IO.Path]::GetFullPath($OutputPath)
        if ([System.IO.Path]::GetExtension($out) -notin @('.xlsx', '.xlsm')) {
            $out = [System.IO.Path]::ChangeExtension($out, '.xlsx')
        }
        $out
    }

    [void]$messages.Add('Lecture Excel en memoire (OpenXML)...')
    $allRows = Import-XlsxWorkbookToMemory -Path $resolvedInput -ExpectedColumnCount 20 -ProgressCallback $ProgressCallback
    if ($allRows.Count -eq 0) {
        [void]$warnings.Add('Aucune ligne trouvée.')
        return [PSCustomObject]@{
            Success          = $false
            InputPath        = $resolvedInput
            OutputPath       = $resolvedOutput
            BackupPath       = $null
            LinesRemoved     = @()
            RemovedLineCount = 0
            InputLineCount   = 0
            OutputLineCount  = 0
            Warnings         = $warnings.ToArray()
            Messages         = $messages.ToArray()
            PreviewOnly      = [bool]$PreviewOnly
        }
    }

    $headerFields = $null
    $dataStartIndex = 0
    if ($HasHeader) {
        $headerRaw = $allRows[0]
        $headerFields = Normalize-CsvFields -Fields $headerRaw -ExpectedColumnCount 20
        $dataStartIndex = 1
    }

    $dataRows = New-Object System.Collections.Generic.List[object]
    for ($i = $dataStartIndex; $i -lt $allRows.Count; $i++) {
        $rowRaw = $allRows[$i]
        $fields = Normalize-CsvFields -Fields $rowRaw -ExpectedColumnCount 20
        [void]$dataRows.Add([PSCustomObject]@{
            LineNumber = $i + 1
            Fields     = $fields
            Key        = Get-CsvRowKey -Fields $fields
            Col20Blank = Test-BlankCsvField -Value $fields[19]
        })
    }

    $inputLineCount = if ($HasHeader) { $dataRows.Count + 1 } else { $dataRows.Count }
    if ($dataRows.Count -eq 0) {
        [void]$warnings.Add('Aucune ligne de données trouvée.')
        return [PSCustomObject]@{
            Success          = $false
            InputPath        = $resolvedInput
            OutputPath       = $resolvedOutput
            BackupPath       = $null
            LinesRemoved     = @()
            RemovedLineCount = 0
            InputLineCount   = $inputLineCount
            OutputLineCount  = $inputLineCount
            Warnings         = $warnings.ToArray()
            Messages         = $messages.ToArray()
            PreviewOnly      = [bool]$PreviewOnly
        }
    }

    $cleanup = Invoke-CsvRowsDuplicateCleanup -DataRows $dataRows -ProgressCallback $ProgressCallback
    foreach ($warning in $cleanup.Warnings) { [void]$warnings.Add($warning) }
    foreach ($message in $cleanup.Messages) { [void]$messages.Add($message) }

    $removedLines = @($cleanup.RemovedLines)
    $keptRows = $cleanup.KeptRows
    $outputLineCount = if ($HasHeader) { $keptRows.Count + 1 } else { $keptRows.Count }

    if ($removedLines.Count -eq 0) {
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Aucune ligne à supprimer.'
        return [PSCustomObject]@{
            Success          = $true
            InputPath        = $resolvedInput
            OutputPath       = $resolvedOutput
            BackupPath       = $null
            LinesRemoved     = @()
            RemovedLineCount = 0
            InputLineCount   = $inputLineCount
            OutputLineCount  = $inputLineCount
            Warnings         = $warnings.ToArray()
            Messages         = $messages.ToArray()
            PreviewOnly      = [bool]$PreviewOnly
        }
    }

    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("{0} ligne(s) a supprimer." -f $removedLines.Count)

    if ($PreviewOnly) {
        [void]$messages.Add('Aperçu uniquement : aucun fichier modifié.')
        Invoke-CleanupProgress -Callback $ProgressCallback -Message 'Apercu uniquement : aucun fichier modifie.'
        return [PSCustomObject]@{
            Success          = $true
            InputPath        = $resolvedInput
            OutputPath       = $resolvedOutput
            BackupPath       = $null
            LinesRemoved     = $removedLines
            RemovedLineCount = $removedLines.Count
            InputLineCount   = $inputLineCount
            OutputLineCount  = $outputLineCount
            Warnings         = $warnings.ToArray()
            Messages         = $messages.ToArray()
            PreviewOnly      = $true
        }
    }

    $outputGrid = New-Object System.Collections.Generic.List[object]
    if ($HasHeader -and $null -ne $headerFields) {
        [void]$outputGrid.Add($headerFields)
    }
    foreach ($row in $keptRows) {
        [void]$outputGrid.Add($row.Fields)
    }

    $backupPath = $null
    $replaceInPlace = ($resolvedOutput -eq $resolvedInput)
    if ($replaceInPlace) {
        $backupPath = "$resolvedInput.bak"
        Copy-Item -LiteralPath $resolvedInput -Destination $backupPath -Force
        [void]$messages.Add("Sauvegarde créée : $backupPath")
        Invoke-CleanupProgress -Callback $ProgressCallback -Message "Sauvegarde creee : $backupPath"
    }

    Export-XlsxWorkbookFromMemory -Path $resolvedOutput -Rows $outputGrid -ExpectedColumnCount 20 -ProgressCallback $ProgressCallback
    [void]$messages.Add("Fichier écrit : $resolvedOutput ($($keptRows.Count) ligne(s) de données)")
    Invoke-CleanupProgress -Callback $ProgressCallback -Message ("Fichier ecrit : {0} ({1} ligne(s) de donnees)" -f $resolvedOutput, $keptRows.Count)

    return [PSCustomObject]@{
        Success          = $true
        InputPath        = $resolvedInput
        OutputPath       = $resolvedOutput
        BackupPath       = $backupPath
        LinesRemoved     = $removedLines
        RemovedLineCount = $removedLines.Count
        InputLineCount   = $inputLineCount
        OutputLineCount  = $outputLineCount
        Warnings         = $warnings.ToArray()
        Messages         = $messages.ToArray()
        PreviewOnly      = $false
    }
}
