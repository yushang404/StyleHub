using System;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace StyleHub.Core
{
    /// <summary>
    /// 离线生成干净的最小化 OpenXML DOTX 模板，完全不接触或修改 Normal.dotm。
    /// </summary>
    public static class DotxTemplateHelper
    {
        private const string ContentTypesXml =
@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Override PartName=""/word/document.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml""/>
  <Override PartName=""/word/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml""/>
</Types>";

        private const string RootRelsXml =
@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""word/document.xml""/>
</Relationships>";

        private const string DocumentRelsXml =
@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>
</Relationships>";

        private const string DocumentXml =
@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:body>
    <w:p/>
    <w:sectPr/>
  </w:body>
</w:document>";

        private const string StylesXml =
@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii=""Calibri"" w:eastAsia=""宋体"" w:hAnsi=""Calibri"" w:cs=""Times New Roman""/>
        <w:sz w:val=""21""/>
        <w:szCs w:val=""21""/>
        <w:lang w:val=""en-US"" w:eastAsia=""zh-CN"" w:bidi=""ar-SA""/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault/>
  </w:docDefaults>
  <w:style w:type=""paragraph"" w:default=""1"" w:styleId=""Normal"">
    <w:name w:val=""Normal""/>
    <w:qFormat/>
  </w:style>
  <w:style w:type=""character"" w:default=""1"" w:styleId=""DefaultParagraphFont"">
    <w:name w:val=""Default Paragraph Font""/>
    <w:uiPriority w:val=""1""/>
    <w:semiHidden/>
    <w:unhideWhenUsed/>
  </w:style>
</w:styles>";

        public static void CreateEmptyDotx(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentNullException("filePath");

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }

            using (var fs = new FileStream(filePath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create, false, Encoding.UTF8))
            {
                AddEntry(zip, "[Content_Types].xml", ContentTypesXml);
                AddEntry(zip, "_rels/.rels", RootRelsXml);
                AddEntry(zip, "word/_rels/document.xml.rels", DocumentRelsXml);
                AddEntry(zip, "word/document.xml", DocumentXml);
                AddEntry(zip, "word/styles.xml", StylesXml);
            }
        }

        private static void AddEntry(ZipArchive zip, string entryName, string content)
        {
            var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            {
                writer.Write(content);
            }
        }
    }
}
