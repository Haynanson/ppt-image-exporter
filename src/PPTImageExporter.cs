using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Xml.Linq;

namespace PPTImageExporter
{
    public enum ext_ConnectMode
    {
        ext_cm_AfterStartup = 0,
        ext_cm_Startup = 1,
        ext_cm_External = 2,
        ext_cm_CommandLine = 3,
        ext_cm_Solution = 4,
        ext_cm_UISetup = 5
    }

    public enum ext_DisconnectMode
    {
        ext_dm_HostShutdown = 0,
        ext_dm_UserClosed = 1,
        ext_dm_UISetupComplete = 2,
        ext_dm_SolutionClosed = 3
    }

    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        void OnConnection(
            [In, MarshalAs(UnmanagedType.IDispatch)] object Application,
            [In] ext_ConnectMode ConnectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnDisconnection(
            [In] ext_DisconnectMode RemoveMode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnAddInsUpdate(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnStartupComplete(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnBeginShutdown(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string RibbonID);
    }

    public sealed class ResolutionOption
    {
        public string Name;
        public int MaxEdgePx;

        public ResolutionOption(string name, int maxEdgePx)
        {
            Name = name;
            MaxEdgePx = maxEdgePx;
        }
    }

    public enum ExportScopeMode
    {
        AllSlides = 0,
        SelectedSlides = 1,
        CustomRange = 2
    }

    [ComVisible(true)]
    [Guid("B9E3D721-5A4C-48F2-8D1E-9F2B7C6A3E02")]
    [ProgId("PPTImageExporter.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private dynamic _pptApp;
        private object _ribbon;

        public static readonly ResolutionOption[] ResolutionOptions = new[]
        {
            new ResolutionOption("4K (3840px)", 3840),
            new ResolutionOption("3.2K (3200px)", 3200),
            new ResolutionOption("2.5K (2560px)", 2560),
            new ResolutionOption("2K (2048px)", 2048),
            new ResolutionOption("1080P (1920px)", 1920)
        };

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            _pptApp = Application;
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            _pptApp = null;
            _ribbon = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string RibbonID)
        {
            return @"<?xml version=""1.0"" encoding=""UTF-8""?>
<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""OnRibbonLoad"">
  <ribbon>
    <tabs>
      <tab id=""tabImgPptExport"" label=""图片型PPT"">
        <group id=""grpImgPptExport"" label=""输出组"">
          <splitButton id=""splitImgPptExport"" size=""large"">
            <button id=""btnImgPptDialog""
                    label=""图片型PPT""
                    imageMso=""PictureChange""
                    onAction=""OnOpenExportDialog""
                    screentip=""导出为图片型 PPT""
                    supertip=""将整份或指定页面无损导出为高清图片型 PPT，支持 1080P / 2K / 2.5K / 3.2K / 4K 分辨率。"" />
            <menu id=""mnuImgPptQuick"" itemSize=""normal"">
              <button id=""btnQuick4K""
                      label=""全部页面 · 4K (3840px)""
                      imageMso=""PictureEffectsGlowGallery""
                      onAction=""OnQuickAll4K"" />
              <button id=""btnQuick32K""
                      label=""全部页面 · 3.2K (3200px)""
                      imageMso=""PictureEffectsGlowGallery""
                      onAction=""OnQuickAll32K"" />
              <button id=""btnQuick25K""
                      label=""全部页面 · 2.5K (2560px)""
                      imageMso=""PictureCorrectionsMenu""
                      onAction=""OnQuickAll25K"" />
              <button id=""btnQuick2K""
                      label=""全部页面 · 2K (2048px)""
                      imageMso=""PictureCorrectionsMenu""
                      onAction=""OnQuickAll2K"" />
              <button id=""btnQuick1080""
                      label=""全部页面 · 1080P (1920px)""
                      imageMso=""PictureCompress""
                      onAction=""OnQuickAll1080"" />
              <menuSeparator id=""sepScope"" />
              <button id=""btnExportSelected""
                      label=""仅导出当前选中页...""
                      imageMso=""SlideNewGallery""
                      onAction=""OnOpenSelectedDialog"" />
              <button id=""btnExportRange""
                      label=""按页码范围导出...""
                      imageMso=""Numbering""
                      onAction=""OnOpenRangeDialog"" />
            </menu>
          </splitButton>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnRibbonLoad(object ribbonUI)
        {
            _ribbon = ribbonUI;
        }

        public void OnOpenExportDialog(object control)
        {
            ShowDialogAndExport(ExportScopeMode.AllSlides);
        }

        public void OnOpenSelectedDialog(object control)
        {
            ShowDialogAndExport(ExportScopeMode.SelectedSlides);
        }

        public void OnOpenRangeDialog(object control)
        {
            ShowDialogAndExport(ExportScopeMode.CustomRange);
        }

        public void OnQuickAll4K(object control) { QuickExportAll(3840); }
        public void OnQuickAll32K(object control) { QuickExportAll(3200); }
        public void OnQuickAll25K(object control) { QuickExportAll(2560); }
        public void OnQuickAll2K(object control) { QuickExportAll(2048); }
        public void OnQuickAll1080(object control) { QuickExportAll(1920); }

        private IWin32Window GetOwnerWindow()
        {
            try
            {
                if (_pptApp != null)
                {
                    IntPtr hwnd = new IntPtr((int)_pptApp.HWND);
                    if (hwnd != IntPtr.Zero)
                        return new WindowWrapper(hwnd);
                }
            }
            catch { }
            return null;
        }

        private bool TryGetActivePresentation(IWin32Window owner, out dynamic pres, out int totalSlides)
        {
            pres = null;
            totalSlides = 0;
            if (_pptApp == null)
            {
                MessageBox.Show(owner, "请先打开一个 PPT 文件。", "图片型 PPT", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            int presCount = 0;
            try { presCount = (int)_pptApp.Presentations.Count; } catch { }
            if (presCount <= 0)
            {
                MessageBox.Show(owner, "请先打开一个 PPT 文件。", "图片型 PPT", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            pres = _pptApp.ActivePresentation;
            totalSlides = (int)pres.Slides.Count;
            if (totalSlides <= 0)
            {
                MessageBox.Show(owner, "当前 PPT 没有任何幻灯片页面。", "图片型 PPT", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            return true;
        }

        private List<int> GetSelectedSlideIndices(int totalSlides)
        {
            var result = new List<int>();
            try
            {
                dynamic win = _pptApp.ActiveWindow;
                try
                {
                    dynamic slideRange = win.Selection.SlideRange;
                    int cnt = (int)slideRange.Count;
                    for (int i = 1; i <= cnt; i++)
                    {
                        int idx = (int)slideRange[i].SlideIndex;
                        if (idx >= 1 && idx <= totalSlides && !result.Contains(idx))
                            result.Add(idx);
                    }
                    result.Sort();
                }
                catch { }

                if (result.Count == 0)
                {
                    try
                    {
                        int cur = (int)win.View.Slide.SlideIndex;
                        if (cur >= 1 && cur <= totalSlides)
                            result.Add(cur);
                    }
                    catch { }
                }
            }
            catch { }
            return result;
        }

        private void ShowDialogAndExport(ExportScopeMode initialScope)
        {
            IWin32Window owner = GetOwnerWindow();
            try
            {
                dynamic pres;
                int totalSlides;
                if (!TryGetActivePresentation(owner, out pres, out totalSlides))
                    return;

                double slideWpt = (double)pres.PageSetup.SlideWidth;
                double slideHpt = (double)pres.PageSetup.SlideHeight;
                List<int> selectedIndices = GetSelectedSlideIndices(totalSlides);
                int savedRes = LoadPreferredResolution();

                using (var dlg = new ExportOptionsForm(totalSlides, selectedIndices, slideWpt, slideHpt, initialScope, savedRes))
                {
                    if (dlg.ShowDialog(owner) != DialogResult.OK)
                        return;

                    SavePreferredResolution(dlg.SelectedMaxEdgePx);
                    RunExport(owner, pres, dlg.TargetSlideIndices, dlg.SelectedMaxEdgePx, dlg.IsFullPresentation);
                }
            }
            catch (Exception ex)
            {
                LogError(ex);
                MessageBox.Show(owner, "导出失败：\n" + ex.Message, "图片型 PPT", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void QuickExportAll(int maxEdgePx)
        {
            IWin32Window owner = GetOwnerWindow();
            try
            {
                dynamic pres;
                int totalSlides;
                if (!TryGetActivePresentation(owner, out pres, out totalSlides))
                    return;

                SavePreferredResolution(maxEdgePx);
                var all = Enumerable.Range(1, totalSlides).ToList();
                RunExport(owner, pres, all, maxEdgePx, true);
            }
            catch (Exception ex)
            {
                LogError(ex);
                MessageBox.Show(owner, "导出失败：\n" + ex.Message, "图片型 PPT", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void RunExport(IWin32Window owner, dynamic pres, List<int> slideIndices, int maxEdgePx, bool isFullPresentation)
        {
            string origFullPath = "";
            string origDir = "";
            string origName = "演示文稿";
            try { origFullPath = (string)pres.FullName; } catch { }
            try { origDir = (string)pres.Path; } catch { }
            try { origName = (string)pres.Name; } catch { }

            string defaultDir = !string.IsNullOrEmpty(origDir) && Directory.Exists(origDir)
                ? origDir
                : Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            string baseName = Path.GetFileNameWithoutExtension(origName);
            if (string.IsNullOrWhiteSpace(baseName)) baseName = "演示文稿";

            string pageTag = "";
            if (!isFullPresentation)
            {
                pageTag = slideIndices.Count == 1
                    ? string.Format("_第{0}页", slideIndices[0])
                    : string.Format("_选定{0}页", slideIndices.Count);
            }
            string defaultFileName = baseName + pageTag + "_图片版.pptx";

            string outPath = null;
            while (true)
            {
                using (SaveFileDialog sfd = new SaveFileDialog())
                {
                    sfd.Title = "另存为图片型 PPT";
                    sfd.Filter = "PowerPoint 演示文稿 (*.pptx)|*.pptx";
                    sfd.InitialDirectory = defaultDir;
                    sfd.FileName = defaultFileName;
                    sfd.OverwritePrompt = true;
                    sfd.AddExtension = true;

                    if (sfd.ShowDialog(owner) != DialogResult.OK)
                        return;

                    string chosen = Path.GetFullPath(sfd.FileName);
                    if (!string.IsNullOrEmpty(origFullPath) && File.Exists(origFullPath) &&
                        string.Equals(chosen, Path.GetFullPath(origFullPath), StringComparison.OrdinalIgnoreCase))
                    {
                        MessageBox.Show(
                            owner,
                            "不能直接覆盖当前正在打开的源文件，请使用其他文件名保存。",
                            "提示",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                        continue;
                    }

                    outPath = chosen;
                    break;
                }
            }

            double slideWpt = (double)pres.PageSetup.SlideWidth;
            double slideHpt = (double)pres.PageSetup.SlideHeight;
            long slideCx = (long)Math.Round(slideWpt * 12700.0);
            long slideCy = (long)Math.Round(slideHpt * 12700.0);

            int targetW, targetH;
            ComputePixelSize(slideWpt, slideHpt, maxEdgePx, out targetW, out targetH);

            string tempDir = Path.Combine(Path.GetTempPath(), "PPTImgExp_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);

            using (var progress = new ProgressForm(slideIndices.Count, targetW, targetH))
            {
                progress.Show(owner);
                Application.DoEvents();

                try
                {
                    var exported = new List<SlideImageInfo>(slideIndices.Count);
                    int actualW = targetW, actualH = targetH;

                    for (int idxPos = 0; idxPos < slideIndices.Count; idxPos++)
                    {
                        int slideNum = slideIndices[idxPos];
                        progress.UpdateStatus(
                            idxPos + 1,
                            string.Format("正在导出第 {0} 页（共 {1} / {2} 页 · {3}×{4}）...", slideNum, idxPos + 1, slideIndices.Count, targetW, targetH));
                        Application.DoEvents();

                        string pngPath = Path.Combine(tempDir, string.Format("slide_{0:D4}.png", idxPos + 1));
                        dynamic slide = pres.Slides[slideNum];
                        bool isHidden = false;
                        try { isHidden = ((int)slide.SlideShowTransition.Hidden == -1); } catch { }

                        slide.Export(pngPath, "PNG", targetW, targetH);

                        if (idxPos == 0)
                        {
                            try
                            {
                                using (Image img = Image.FromFile(pngPath))
                                {
                                    actualW = img.Width;
                                    actualH = img.Height;
                                }
                            }
                            catch { }
                        }

                        exported.Add(new SlideImageInfo { ImagePath = pngPath, IsHidden = isHidden });
                    }

                    progress.UpdateStatus(slideIndices.Count, "正在封装图片型 PPTX...");
                    Application.DoEvents();

                    string tempOutPptx = Path.Combine(tempDir, "output_tmp.pptx");
                    PptxBuilder.BuildImagePptx(exported, slideCx, slideCy, tempOutPptx);

                    if (File.Exists(outPath))
                        File.Delete(outPath);
                    File.Move(tempOutPptx, outPath);

                    progress.Close();

                    double fileSizeMb = new FileInfo(outPath).Length / (1024.0 * 1024.0);
                    string doneMsg = string.Format(
                        "导出完成！\n\n" +
                        "保存路径：{0}\n" +
                        "导出页数：{1} 页\n" +
                        "分辨率：{2} × {3}（无损 PNG）\n" +
                        "文件大小：{4:F2} MB\n\n" +
                        "是否打开文件所在文件夹？",
                        outPath, slideIndices.Count, actualW, actualH, fileSizeMb);

                    if (MessageBox.Show(owner, doneMsg, "导出完成", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    {
                        Process.Start("explorer.exe", "/select,\"" + outPath + "\"");
                    }
                }
                finally
                {
                    try { progress.Close(); } catch { }
                    try
                    {
                        if (Directory.Exists(tempDir))
                            Directory.Delete(tempDir, true);
                    }
                    catch { }
                }
            }
        }

        public static void ComputePixelSize(double slideWpt, double slideHpt, int maxEdgePx, out int w, out int h)
        {
            if (slideWpt >= slideHpt)
            {
                w = maxEdgePx;
                h = (int)Math.Round(maxEdgePx * (slideHpt / slideWpt));
            }
            else
            {
                h = maxEdgePx;
                w = (int)Math.Round(maxEdgePx * (slideWpt / slideHpt));
            }
        }

        public static bool TryParsePageRange(string raw, int maxPage, out List<int> pages, out string error)
        {
            pages = new List<int>();
            error = null;
            if (string.IsNullOrWhiteSpace(raw))
            {
                error = "请输入要导出的页码，例如：1, 3, 5-8";
                return false;
            }

            string normalized = raw
                .Replace('，', ',')
                .Replace('、', ',')
                .Replace(';', ',')
                .Replace('；', ',')
                .Replace('～', '-')
                .Replace('~', '-')
                .Replace('—', '-')
                .Replace('–', '-');

            string[] tokens = normalized.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string rawToken in tokens)
            {
                string tok = rawToken.Trim();
                if (tok.Length == 0) continue;

                int dashIdx = tok.IndexOf('-');
                if (dashIdx >= 0)
                {
                    string[] parts = tok.Split('-');
                    int start, end;
                    if (parts.Length != 2 || !int.TryParse(parts[0].Trim(), out start) || !int.TryParse(parts[1].Trim(), out end))
                    {
                        error = string.Format("页码区间格式无效：“{0}”。示例：3-7", tok);
                        return false;
                    }
                    if (start < 1 || end < 1 || start > maxPage || end > maxPage)
                    {
                        error = string.Format("页码超出范围（当前共 {0} 页）：“{1}”", maxPage, tok);
                        return false;
                    }
                    if (start <= end)
                    {
                        for (int p = start; p <= end; p++)
                            if (!pages.Contains(p)) pages.Add(p);
                    }
                    else
                    {
                        for (int p = start; p >= end; p--)
                            if (!pages.Contains(p)) pages.Add(p);
                    }
                }
                else
                {
                    int num;
                    if (!int.TryParse(tok, out num))
                    {
                        error = string.Format("无法识别的页码：“{0}”。示例：1, 3, 5-8", tok);
                        return false;
                    }
                    if (num < 1 || num > maxPage)
                    {
                        error = string.Format("页码 {0} 超出范围（当前共 {1} 页）", num, maxPage);
                        return false;
                    }
                    if (!pages.Contains(num))
                        pages.Add(num);
                }
            }

            if (pages.Count == 0)
            {
                error = "未解析到有效页码，例如：1, 3, 5-8";
                return false;
            }
            return true;
        }

        private static string GetSettingsPath()
        {
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PPTImageExporter");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "settings.ini");
        }

        private static int LoadPreferredResolution()
        {
            try
            {
                string path = GetSettingsPath();
                if (File.Exists(path))
                {
                    int val;
                    if (int.TryParse(File.ReadAllText(path).Trim(), out val) &&
                        ResolutionOptions.Any(r => r.MaxEdgePx == val))
                        return val;
                }
            }
            catch { }
            return 3840;
        }

        private static void SavePreferredResolution(int maxEdgePx)
        {
            try { File.WriteAllText(GetSettingsPath(), maxEdgePx.ToString(), Encoding.UTF8); }
            catch { }
        }

        private static void LogError(Exception ex)
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PPTImageExporter");
                Directory.CreateDirectory(dir);
                File.AppendAllText(
                    Path.Combine(dir, "error.log"),
                    string.Format("[{0:yyyy-MM-dd HH:mm:ss}] {1}\r\n\r\n", DateTime.Now, ex),
                    Encoding.UTF8);
            }
            catch { }
        }
    }

    public class SlideImageInfo
    {
        public string ImagePath;
        public bool IsHidden;
    }

    public static class PptxBuilder
    {
        private static readonly XNamespace NsCT = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly XNamespace NsRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace NsP = "http://schemas.openxmlformats.org/presentationml/2006/main";
        private static readonly XNamespace NsA = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace NsR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        public static void BuildImagePptx(IList<SlideImageInfo> slides, long slideCx, long slideCy, string outputPath)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream tplStream = asm.GetManifestResourceStream("PPTImageExporter.template_blank.pptx"))
            {
                if (tplStream == null)
                    throw new InvalidOperationException("缺少内置空白 PPTX 模板资源。");

                using (FileStream outFs = new FileStream(outputPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                {
                    tplStream.CopyTo(outFs);
                }
            }

            using (ZipArchive zip = ZipFile.Open(outputPath, ZipArchiveMode.Update))
            {
                XDocument ctDoc = ReadXml(zip, "[Content_Types].xml");
                XDocument presDoc = ReadXml(zip, "ppt/presentation.xml");
                XDocument presRelsDoc = ReadXml(zip, "ppt/_rels/presentation.xml.rels");

                bool hasPngDefault = ctDoc.Root.Elements(NsCT + "Default")
                    .Any(e => string.Equals((string)e.Attribute("Extension"), "png", StringComparison.OrdinalIgnoreCase));
                if (!hasPngDefault)
                {
                    ctDoc.Root.AddFirst(new XElement(NsCT + "Default",
                        new XAttribute("Extension", "png"),
                        new XAttribute("ContentType", "image/png")));
                }

                int maxRid = 0;
                foreach (XElement rel in presRelsDoc.Root.Elements(NsRel + "Relationship"))
                {
                    string id = (string)rel.Attribute("Id");
                    int num;
                    if (!string.IsNullOrEmpty(id) && id.StartsWith("rId") && int.TryParse(id.Substring(3), out num))
                    {
                        if (num > maxRid) maxRid = num;
                    }
                }

                presDoc.Root.SetAttributeValue("autoCompressPictures", "0");
                XElement sldSz = presDoc.Root.Element(NsP + "sldSz");
                if (sldSz != null)
                {
                    sldSz.SetAttributeValue("cx", slideCx.ToString());
                    sldSz.SetAttributeValue("cy", slideCy.ToString());
                    XAttribute typeAttr = sldSz.Attribute("type");
                    if (typeAttr != null) typeAttr.Remove();
                }

                XElement sldIdLst = presDoc.Root.Element(NsP + "sldIdLst");
                if (sldIdLst == null)
                {
                    sldIdLst = new XElement(NsP + "sldIdLst");
                    XElement masterLst = presDoc.Root.Element(NsP + "sldMasterIdLst");
                    if (masterLst != null)
                        masterLst.AddAfterSelf(sldIdLst);
                    else
                        presDoc.Root.AddFirst(sldIdLst);
                }
                else
                {
                    sldIdLst.RemoveNodes();
                }

                for (int i = 0; i < slides.Count; i++)
                {
                    int idx = i + 1;
                    SlideImageInfo info = slides[i];
                    string rId = "rId" + (++maxRid);

                    string mediaEntryName = string.Format("ppt/media/image{0}.png", idx);
                    ZipArchiveEntry mediaEntry = zip.CreateEntry(mediaEntryName, CompressionLevel.NoCompression);
                    using (Stream entryStream = mediaEntry.Open())
                    using (FileStream pngFs = new FileStream(info.ImagePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                    {
                        pngFs.CopyTo(entryStream);
                    }

                    XElement sldRoot = new XElement(NsP + "sld",
                        new XAttribute(XNamespace.Xmlns + "a", NsA.NamespaceName),
                        new XAttribute(XNamespace.Xmlns + "r", NsR.NamespaceName),
                        new XAttribute(XNamespace.Xmlns + "p", NsP.NamespaceName));
                    if (info.IsHidden)
                        sldRoot.SetAttributeValue("show", "0");

                    sldRoot.Add(
                        new XElement(NsP + "cSld",
                            new XElement(NsP + "spTree",
                                new XElement(NsP + "nvGrpSpPr",
                                    new XElement(NsP + "cNvPr", new XAttribute("id", "1"), new XAttribute("name", "")),
                                    new XElement(NsP + "cNvGrpSpPr"),
                                    new XElement(NsP + "nvPr")),
                                new XElement(NsP + "grpSpPr"),
                                new XElement(NsP + "pic",
                                    new XElement(NsP + "nvPicPr",
                                        new XElement(NsP + "cNvPr",
                                            new XAttribute("id", "2"),
                                            new XAttribute("name", "SlideImage " + idx),
                                            new XAttribute("descr", string.Format("image{0}.png", idx))),
                                        new XElement(NsP + "cNvPicPr",
                                            new XElement(NsA + "picLocks", new XAttribute("noChangeAspect", "1"))),
                                        new XElement(NsP + "nvPr")),
                                    new XElement(NsP + "blipFill",
                                        new XElement(NsA + "blip", new XAttribute(NsR + "embed", "rId2")),
                                        new XElement(NsA + "stretch", new XElement(NsA + "fillRect"))),
                                    new XElement(NsP + "spPr",
                                        new XElement(NsA + "xfrm",
                                            new XElement(NsA + "off", new XAttribute("x", "0"), new XAttribute("y", "0")),
                                            new XElement(NsA + "ext", new XAttribute("cx", slideCx.ToString()), new XAttribute("cy", slideCy.ToString()))),
                                        new XElement(NsA + "prstGeom", new XAttribute("prst", "rect"), new XElement(NsA + "avLst")),
                                        new XElement(NsA + "ln", new XElement(NsA + "noFill")),
                                        new XElement(NsA + "effectLst"))))),
                        new XElement(NsP + "clrMapOvr", new XElement(NsA + "masterClrMapping")));

                    WriteXml(zip, string.Format("ppt/slides/slide{0}.xml", idx), new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), sldRoot));

                    XDocument slideRels = new XDocument(
                        new XDeclaration("1.0", "UTF-8", "yes"),
                        new XElement(NsRel + "Relationships",
                            new XElement(NsRel + "Relationship",
                                new XAttribute("Id", "rId1"),
                                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"),
                                new XAttribute("Target", "../slideLayouts/slideLayout7.xml")),
                            new XElement(NsRel + "Relationship",
                                new XAttribute("Id", "rId2"),
                                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"),
                                new XAttribute("Target", string.Format("../media/image{0}.png", idx)))));

                    WriteXml(zip, string.Format("ppt/slides/_rels/slide{0}.xml.rels", idx), slideRels);

                    ctDoc.Root.Add(new XElement(NsCT + "Override",
                        new XAttribute("PartName", string.Format("/ppt/slides/slide{0}.xml", idx)),
                        new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")));

                    presRelsDoc.Root.Add(new XElement(NsRel + "Relationship",
                        new XAttribute("Id", rId),
                        new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"),
                        new XAttribute("Target", string.Format("slides/slide{0}.xml", idx))));

                    sldIdLst.Add(new XElement(NsP + "sldId",
                        new XAttribute("id", (255 + idx).ToString()),
                        new XAttribute(NsR + "id", rId)));
                }

                WriteXml(zip, "[Content_Types].xml", ctDoc);
                WriteXml(zip, "ppt/presentation.xml", presDoc);
                WriteXml(zip, "ppt/_rels/presentation.xml.rels", presRelsDoc);
            }
        }

        private static XDocument ReadXml(ZipArchive zip, string entryName)
        {
            ZipArchiveEntry entry = zip.GetEntry(entryName);
            if (entry == null)
                throw new InvalidOperationException("模板中缺少项：" + entryName);
            using (Stream s = entry.Open())
            {
                return XDocument.Load(s);
            }
        }

        private static void WriteXml(ZipArchive zip, string entryName, XDocument doc)
        {
            ZipArchiveEntry existing = zip.GetEntry(entryName);
            if (existing != null) existing.Delete();
            ZipArchiveEntry entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (Stream s = entry.Open())
            using (StreamWriter sw = new StreamWriter(s, new UTF8Encoding(false)))
            {
                doc.Save(sw, SaveOptions.DisableFormatting);
            }
        }
    }

    internal class WindowWrapper : IWin32Window
    {
        public IntPtr Handle { get; private set; }
        public WindowWrapper(IntPtr handle) { Handle = handle; }
    }

    internal class ExportOptionsForm : Form
    {
        private readonly int _totalSlides;
        private readonly List<int> _selectedSlides;
        private readonly double _slideWpt;
        private readonly double _slideHpt;
        private readonly float _dpiScale;

        private readonly RadioButton _rbAll;
        private readonly RadioButton _rbSelected;
        private readonly RadioButton _rbRange;
        private readonly TextBox _txtRange;
        private readonly ComboBox _cmbResolution;
        private readonly Label _lblPixelPreview;

        public List<int> TargetSlideIndices { get; private set; }
        public int SelectedMaxEdgePx { get; private set; }
        public bool IsFullPresentation { get; private set; }

        private int S(int px)
        {
            return (int)Math.Round(px * _dpiScale);
        }

        public ExportOptionsForm(int totalSlides, List<int> selectedSlides, double slideWpt, double slideHpt, ExportScopeMode initialScope, int defaultMaxEdgePx)
        {
            _totalSlides = totalSlides;
            _selectedSlides = selectedSlides ?? new List<int>();
            _slideWpt = slideWpt;
            _slideHpt = slideHpt;

            AutoScaleMode = AutoScaleMode.None;
            using (Graphics g = CreateGraphics())
            {
                _dpiScale = Math.Max(1.0f, g.DpiX / 96.0f);
            }

            Text = "导出为图片型 PPT";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Microsoft YaHei UI", 9.5f);
            BackColor = Color.White;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(S(16));

            TableLayoutPanel rootLayout = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 3,
                Dock = DockStyle.Fill,
                Margin = new Padding(0)
            };
            rootLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            // --- Group 1: Export Scope ---
            GroupBox grpScope = new GroupBox
            {
                Text = "导出范围",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                MinimumSize = new Size(S(420), 0),
                Padding = new Padding(S(12), S(8), S(12), S(10)),
                Margin = new Padding(0, 0, 0, S(12))
            };

            TableLayoutPanel scopeLayout = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 4,
                Dock = DockStyle.Fill
            };
            scopeLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            _rbAll = new RadioButton
            {
                Text = string.Format("全部幻灯片（共 {0} 页）", totalSlides),
                AutoSize = true,
                Margin = new Padding(S(2), S(4), S(2), S(6))
            };

            string selSummary = FormatPageSummary(_selectedSlides);
            _rbSelected = new RadioButton
            {
                Text = _selectedSlides.Count > 0
                    ? string.Format("当前选中页（已选 {0} 页：{1}）", _selectedSlides.Count, selSummary)
                    : "当前选中页（未检测到选中页面）",
                AutoSize = true,
                Enabled = _selectedSlides.Count > 0,
                Margin = new Padding(S(2), S(2), S(2), S(6))
            };

            TableLayoutPanel rangeRow = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, S(2), 0, S(4))
            };
            rangeRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            rangeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            _rbRange = new RadioButton
            {
                Text = "指定页码：",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(S(2), S(4), S(6), S(2))
            };

            _txtRange = new TextBox
            {
                Dock = DockStyle.Fill,
                MinimumSize = new Size(S(200), 0),
                Text = _selectedSlides.Count > 0 ? selSummary : "1",
                Margin = new Padding(0, S(2), 0, S(2))
            };
            _txtRange.Enter += (s, e) => { _rbRange.Checked = true; };

            rangeRow.Controls.Add(_rbRange, 0, 0);
            rangeRow.Controls.Add(_txtRange, 1, 0);

            Label lblHint = new Label
            {
                Text = "支持单页、逗号与区间，例如：1, 3, 5-8",
                AutoSize = true,
                ForeColor = Color.FromArgb(115, 115, 115),
                Font = new Font("Microsoft YaHei UI", 8.5f),
                Margin = new Padding(S(20), S(2), S(2), S(2))
            };

            scopeLayout.Controls.Add(_rbAll, 0, 0);
            scopeLayout.Controls.Add(_rbSelected, 0, 1);
            scopeLayout.Controls.Add(rangeRow, 0, 2);
            scopeLayout.Controls.Add(lblHint, 0, 3);
            grpScope.Controls.Add(scopeLayout);

            // --- Group 2: Resolution ---
            GroupBox grpRes = new GroupBox
            {
                Text = "导出分辨率（无损 PNG）",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                MinimumSize = new Size(S(420), 0),
                Padding = new Padding(S(12), S(10), S(12), S(12)),
                Margin = new Padding(0, 0, 0, S(14))
            };

            TableLayoutPanel resLayout = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Dock = DockStyle.Fill
            };
            resLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            resLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            _cmbResolution = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = S(190),
                Anchor = AnchorStyles.Left,
                Margin = new Padding(S(2), S(2), S(14), S(2))
            };
            int selectedIdx = 0;
            for (int i = 0; i < Connect.ResolutionOptions.Length; i++)
            {
                _cmbResolution.Items.Add(Connect.ResolutionOptions[i].Name);
                if (Connect.ResolutionOptions[i].MaxEdgePx == defaultMaxEdgePx)
                    selectedIdx = i;
            }
            _cmbResolution.SelectedIndex = selectedIdx;

            _lblPixelPreview = new Label
            {
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = Color.FromArgb(75, 75, 75),
                Margin = new Padding(0, S(4), S(2), S(2))
            };
            _cmbResolution.SelectedIndexChanged += (s, e) => UpdatePixelPreview();
            UpdatePixelPreview();

            resLayout.Controls.Add(_cmbResolution, 0, 0);
            resLayout.Controls.Add(_lblPixelPreview, 1, 0);
            grpRes.Controls.Add(resLayout);

            // --- Row 3: Action Buttons ---
            FlowLayoutPanel btnPanel = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                WrapContents = false,
                Margin = new Padding(0)
            };

            Button btnCancel = new Button
            {
                Text = "取消",
                Size = new Size(S(88), S(34)),
                DialogResult = DialogResult.Cancel,
                Margin = new Padding(S(10), 0, 0, 0)
            };

            Button btnOk = new Button
            {
                Text = "开始导出",
                Size = new Size(S(104), S(34)),
                BackColor = Color.FromArgb(0, 120, 212),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0)
            };
            btnOk.FlatAppearance.BorderSize = 0;
            btnOk.Click += OnConfirmClick;

            btnPanel.Controls.Add(btnCancel);
            btnPanel.Controls.Add(btnOk);

            rootLayout.Controls.Add(grpScope, 0, 0);
            rootLayout.Controls.Add(grpRes, 0, 1);
            rootLayout.Controls.Add(btnPanel, 0, 2);
            Controls.Add(rootLayout);

            AcceptButton = btnOk;
            CancelButton = btnCancel;

            if (initialScope == ExportScopeMode.SelectedSlides && _selectedSlides.Count > 0)
                _rbSelected.Checked = true;
            else if (initialScope == ExportScopeMode.CustomRange)
                _rbRange.Checked = true;
            else
                _rbAll.Checked = true;

            Shown += (s, e) =>
            {
                if (_rbRange.Checked)
                {
                    _txtRange.Focus();
                    _txtRange.SelectAll();
                }
            };
        }

        private void UpdatePixelPreview()
        {
            int idx = _cmbResolution.SelectedIndex;
            if (idx < 0 || idx >= Connect.ResolutionOptions.Length) return;
            int w, h;
            Connect.ComputePixelSize(_slideWpt, _slideHpt, Connect.ResolutionOptions[idx].MaxEdgePx, out w, out h);
            _lblPixelPreview.Text = string.Format("输出：{0} × {1}", w, h);
        }

        private void OnConfirmClick(object sender, EventArgs e)
        {
            int resIdx = _cmbResolution.SelectedIndex;
            SelectedMaxEdgePx = Connect.ResolutionOptions[resIdx >= 0 ? resIdx : 0].MaxEdgePx;

            if (_rbAll.Checked)
            {
                TargetSlideIndices = Enumerable.Range(1, _totalSlides).ToList();
                IsFullPresentation = true;
            }
            else if (_rbSelected.Checked)
            {
                if (_selectedSlides.Count == 0)
                {
                    MessageBox.Show(this, "未检测到选中的幻灯片。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                TargetSlideIndices = new List<int>(_selectedSlides);
                IsFullPresentation = (_selectedSlides.Count == _totalSlides);
            }
            else
            {
                List<int> parsed;
                string err;
                if (!Connect.TryParsePageRange(_txtRange.Text, _totalSlides, out parsed, out err))
                {
                    MessageBox.Show(this, err, "页码格式错误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _txtRange.Focus();
                    _txtRange.SelectAll();
                    return;
                }
                TargetSlideIndices = parsed;
                IsFullPresentation = (parsed.Count == _totalSlides && Enumerable.Range(1, _totalSlides).SequenceEqual(parsed));
            }

            DialogResult = DialogResult.OK;
            Close();
        }

        private static string FormatPageSummary(List<int> pages)
        {
            if (pages == null || pages.Count == 0) return "";
            var ranges = new List<string>();
            int start = pages[0], prev = pages[0];
            for (int i = 1; i < pages.Count; i++)
            {
                if (pages[i] == prev + 1)
                {
                    prev = pages[i];
                }
                else
                {
                    ranges.Add(start == prev ? start.ToString() : start + "-" + prev);
                    start = prev = pages[i];
                }
            }
            ranges.Add(start == prev ? start.ToString() : start + "-" + prev);
            string joined = string.Join(", ", ranges);
            return joined.Length > 26 ? joined.Substring(0, 23) + "..." : joined;
        }
    }

    internal class ProgressForm : Form
    {
        private readonly float _dpiScale;
        private readonly Label _lblTitle;
        private readonly Label _lblStatus;
        private readonly ProgressBar _bar;

        private int S(int px)
        {
            return (int)Math.Round(px * _dpiScale);
        }

        public ProgressForm(int totalSlides, int w, int h)
        {
            AutoScaleMode = AutoScaleMode.None;
            using (Graphics g = CreateGraphics())
            {
                _dpiScale = Math.Max(1.0f, g.DpiX / 96.0f);
            }

            Text = "正在导出图片型 PPT";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ControlBox = false;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Microsoft YaHei UI", 9.5f);
            BackColor = Color.White;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(S(20), S(16), S(20), S(16));

            TableLayoutPanel layout = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 3,
                Dock = DockStyle.Fill,
                MinimumSize = new Size(S(420), 0)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            _lblTitle = new Label
            {
                Text = string.Format("正在无损导出（{0} × {1}），请稍候...", w, h),
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 30, 30),
                Margin = new Padding(0, 0, 0, S(10))
            };

            _bar = new ProgressBar
            {
                Dock = DockStyle.Fill,
                Height = S(22),
                Minimum = 0,
                Maximum = Math.Max(1, totalSlides),
                Value = 0,
                Style = ProgressBarStyle.Continuous,
                Margin = new Padding(0, 0, 0, S(10))
            };

            _lblStatus = new Label
            {
                Text = "正在初始化...",
                AutoSize = true,
                ForeColor = Color.FromArgb(90, 90, 90),
                Margin = new Padding(0)
            };

            layout.Controls.Add(_lblTitle, 0, 0);
            layout.Controls.Add(_bar, 0, 1);
            layout.Controls.Add(_lblStatus, 0, 2);
            Controls.Add(layout);
        }

        public void UpdateStatus(int current, string text)
        {
            if (current >= _bar.Minimum && current <= _bar.Maximum)
                _bar.Value = current;
            _lblStatus.Text = text;
            _lblStatus.Refresh();
            _bar.Refresh();
        }
    }
}
