using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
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
        public string ShortName;
        public string Name;
        public int MaxEdgePx;

        public ResolutionOption(string shortName, string name, int maxEdgePx)
        {
            ShortName = shortName;
            Name = name;
            MaxEdgePx = maxEdgePx;
        }
    }

    public sealed class ImageFormatOption
    {
        public string Key;
        public string Label;
        public string Extension;
        public string ContentType;
        public string Description;

        public ImageFormatOption(string key, string label, string extension, string contentType, string description)
        {
            Key = key;
            Label = label;
            Extension = extension;
            ContentType = contentType;
            Description = description;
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
            new ResolutionOption("1080P", "1080P (1920px)", 1920),
            new ResolutionOption("2K",    "2K (2048px)",    2048),
            new ResolutionOption("2.5K",  "2.5K (2560px)",  2560),
            new ResolutionOption("3.2K",  "3.2K (3200px)",  3200),
            new ResolutionOption("4K",    "4K (3840px)",    3840)
        };

        public static readonly ImageFormatOption[] FormatOptions = new[]
        {
            new ImageFormatOption("PNG",  "PNG",  "png", "image/png",  "无损压缩 · 文字与矢量线条最锐利（推荐）"),
            new ImageFormatOption("JPG",  "JPG",  "jpg", "image/jpeg", "高画质 95% · 兼顾清晰度与体积，适合快速分享"),
            new ImageFormatOption("TIFF", "TIFF", "tif", "image/tiff", "印刷级 LZW 无损 · 适合专业归档与高清打印"),
            new ImageFormatOption("BMP",  "BMP",  "bmp", "image/bmp",  "无压缩位图 · 零编码损耗（文件体积较大）")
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
                    supertip=""将整份或指定页面导出为高清图片型 PPT，支持 PNG / JPG / TIFF / BMP 与 1080P ~ 4K 分辨率。"" />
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

                int savedRes;
                string savedFmt;
                LoadSettings(out savedRes, out savedFmt);

                using (var dlg = new ExportOptionsForm(totalSlides, selectedIndices, slideWpt, slideHpt, initialScope, savedRes, savedFmt))
                {
                    if (dlg.ShowDialog(owner) != DialogResult.OK)
                        return;

                    SaveSettings(dlg.SelectedMaxEdgePx, dlg.SelectedFormat.Key);
                    RunExport(owner, pres, dlg.TargetSlideIndices, dlg.SelectedMaxEdgePx, dlg.SelectedFormat, dlg.IsFullPresentation);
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

                int dummyRes;
                string savedFmtKey;
                LoadSettings(out dummyRes, out savedFmtKey);
                ImageFormatOption fmt = GetFormatOption(savedFmtKey);

                SaveSettings(maxEdgePx, fmt.Key);
                var all = Enumerable.Range(1, totalSlides).ToList();
                RunExport(owner, pres, all, maxEdgePx, fmt, true);
            }
            catch (Exception ex)
            {
                LogError(ex);
                MessageBox.Show(owner, "导出失败：\n" + ex.Message, "图片型 PPT", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void RunExport(IWin32Window owner, dynamic pres, List<int> slideIndices, int maxEdgePx, ImageFormatOption formatOption, bool isFullPresentation)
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

            using (var progress = new ProgressForm(slideIndices.Count, targetW, targetH, formatOption.Label))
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
                            string.Format("正在渲染第 {0} 页（{1} / {2} · {3}）...", slideNum, idxPos + 1, slideIndices.Count, formatOption.Label));
                        Application.DoEvents();

                        string rawPngPath = Path.Combine(tempDir, string.Format("raw_{0:D4}.png", idxPos + 1));
                        string finalImgPath = Path.Combine(tempDir, string.Format("slide_{0:D4}.{1}", idxPos + 1, formatOption.Extension));

                        dynamic slide = pres.Slides[slideNum];
                        bool isHidden = false;
                        try { isHidden = ((int)slide.SlideShowTransition.Hidden == -1); } catch { }

                        // Always export lossless PNG from PowerPoint first, then transcode cleanly if needed
                        slide.Export(rawPngPath, "PNG", targetW, targetH);

                        if (idxPos == 0)
                        {
                            try
                            {
                                using (Image img = Image.FromFile(rawPngPath))
                                {
                                    actualW = img.Width;
                                    actualH = img.Height;
                                }
                            }
                            catch { }
                        }

                        if (formatOption.Key == "PNG")
                        {
                            finalImgPath = rawPngPath;
                        }
                        else
                        {
                            ConvertImageFormat(rawPngPath, finalImgPath, formatOption.Key);
                            try { File.Delete(rawPngPath); } catch { }
                        }

                        exported.Add(new SlideImageInfo { ImagePath = finalImgPath, IsHidden = isHidden });
                    }

                    progress.UpdateStatus(slideIndices.Count, "正在封装图片型 PPTX...");
                    Application.DoEvents();

                    string tempOutPptx = Path.Combine(tempDir, "output_tmp.pptx");
                    PptxBuilder.BuildImagePptx(exported, slideCx, slideCy, formatOption, tempOutPptx);

                    if (File.Exists(outPath))
                        File.Delete(outPath);
                    File.Move(tempOutPptx, outPath);

                    progress.Close();

                    double fileSizeMb = new FileInfo(outPath).Length / (1024.0 * 1024.0);
                    string doneMsg = string.Format(
                        "导出完成！\n\n" +
                        "保存路径：{0}\n" +
                        "导出页数：{1} 页\n" +
                        "分辨率与格式：{2} × {3}（{4}）\n" +
                        "文件大小：{5:F2} MB\n\n" +
                        "是否打开文件所在文件夹？",
                        outPath, slideIndices.Count, actualW, actualH, formatOption.Label, fileSizeMb);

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

        public static void ConvertImageFormat(string srcPngPath, string dstPath, string formatKey)
        {
            using (Image src = Image.FromFile(srcPngPath))
            {
                if (formatKey == "JPG")
                {
                    ImageCodecInfo jpgCodec = ImageCodecInfo.GetImageEncoders()
                        .FirstOrDefault(c => c.FormatID == ImageFormat.Jpeg.Guid);
                    if (jpgCodec != null)
                    {
                        using (EncoderParameters ep = new EncoderParameters(1))
                        {
                            ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 95L);
                            src.Save(dstPath, jpgCodec, ep);
                        }
                    }
                    else
                    {
                        src.Save(dstPath, ImageFormat.Jpeg);
                    }
                }
                else if (formatKey == "TIFF")
                {
                    ImageCodecInfo tifCodec = ImageCodecInfo.GetImageEncoders()
                        .FirstOrDefault(c => c.FormatID == ImageFormat.Tiff.Guid);
                    if (tifCodec != null)
                    {
                        using (EncoderParameters ep = new EncoderParameters(1))
                        {
                            ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Compression, (long)EncoderValue.CompressionLZW);
                            src.Save(dstPath, tifCodec, ep);
                        }
                    }
                    else
                    {
                        src.Save(dstPath, ImageFormat.Tiff);
                    }
                }
                else if (formatKey == "BMP")
                {
                    src.Save(dstPath, ImageFormat.Bmp);
                }
                else
                {
                    File.Copy(srcPngPath, dstPath, true);
                }
            }
        }

        public static ImageFormatOption GetFormatOption(string key)
        {
            if (!string.IsNullOrEmpty(key))
            {
                foreach (var opt in FormatOptions)
                {
                    if (string.Equals(opt.Key, key, StringComparison.OrdinalIgnoreCase))
                        return opt;
                }
            }
            return FormatOptions[0];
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

        private static void LoadSettings(out int maxEdgePx, out string formatKey)
        {
            maxEdgePx = 3840;
            formatKey = "PNG";
            try
            {
                string path = GetSettingsPath();
                if (!File.Exists(path)) return;
                string[] lines = File.ReadAllLines(path, Encoding.UTF8);
                foreach (string rawLine in lines)
                {
                    string line = rawLine.Trim();
                    if (line.Length == 0) continue;
                    int eq = line.IndexOf('=');
                    if (eq > 0)
                    {
                        string k = line.Substring(0, eq).Trim();
                        string v = line.Substring(eq + 1).Trim();
                        int val;
                        if (k == "resolution" && int.TryParse(v, out val) && ResolutionOptions.Any(r => r.MaxEdgePx == val))
                            maxEdgePx = val;
                        else if (k == "format" && FormatOptions.Any(f => string.Equals(f.Key, v, StringComparison.OrdinalIgnoreCase)))
                            formatKey = v.ToUpperInvariant();
                    }
                    else
                    {
                        int legacy;
                        if (int.TryParse(line, out legacy) && ResolutionOptions.Any(r => r.MaxEdgePx == legacy))
                            maxEdgePx = legacy;
                    }
                }
            }
            catch { }
        }

        private static void SaveSettings(int maxEdgePx, string formatKey)
        {
            try
            {
                string content = string.Format("resolution={0}\r\nformat={1}\r\n", maxEdgePx, formatKey);
                File.WriteAllText(GetSettingsPath(), content, Encoding.UTF8);
            }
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

        public static void BuildImagePptx(IList<SlideImageInfo> slides, long slideCx, long slideCy, ImageFormatOption formatOption, string outputPath)
        {
            if (formatOption == null) formatOption = Connect.FormatOptions[0];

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

                bool hasExtDefault = ctDoc.Root.Elements(NsCT + "Default")
                    .Any(e => string.Equals((string)e.Attribute("Extension"), formatOption.Extension, StringComparison.OrdinalIgnoreCase));
                if (!hasExtDefault)
                {
                    ctDoc.Root.AddFirst(new XElement(NsCT + "Default",
                        new XAttribute("Extension", formatOption.Extension),
                        new XAttribute("ContentType", formatOption.ContentType)));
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

                CompressionLevel zipLevel = (formatOption.Key == "BMP") ? CompressionLevel.Fastest : CompressionLevel.NoCompression;

                for (int i = 0; i < slides.Count; i++)
                {
                    int idx = i + 1;
                    SlideImageInfo info = slides[i];
                    string rId = "rId" + (++maxRid);

                    string mediaFileName = string.Format("image{0}.{1}", idx, formatOption.Extension);
                    string mediaEntryName = "ppt/media/" + mediaFileName;
                    ZipArchiveEntry mediaEntry = zip.CreateEntry(mediaEntryName, zipLevel);
                    using (Stream entryStream = mediaEntry.Open())
                    using (FileStream imgFs = new FileStream(info.ImagePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                    {
                        imgFs.CopyTo(entryStream);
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
                                            new XAttribute("descr", mediaFileName)),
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
                                new XAttribute("Target", "../media/" + mediaFileName))));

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

    // ==================== Modern Fluent UI Helpers ====================

    internal static class FluentStyle
    {
        public static readonly Color PageBg       = Color.FromArgb(245, 246, 248);
        public static readonly Color CardBg       = Color.White;
        public static readonly Color CardBorder   = Color.FromArgb(226, 230, 236);
        public static readonly Color Accent       = Color.FromArgb(0, 103, 192);
        public static readonly Color AccentHover  = Color.FromArgb(0, 89, 168);
        public static readonly Color AccentSoft   = Color.FromArgb(236, 244, 253);
        public static readonly Color AccentBorder = Color.FromArgb(0, 120, 212);
        public static readonly Color TextPrimary  = Color.FromArgb(24, 27, 32);
        public static readonly Color TextMuted    = Color.FromArgb(107, 114, 128);
        public static readonly Color PillBg       = Color.FromArgb(248, 249, 251);
        public static readonly Color PillHover    = Color.FromArgb(238, 241, 246);
        public static readonly Color PillBorder   = Color.FromArgb(214, 219, 226);
        public static readonly Color DisabledText = Color.FromArgb(165, 171, 180);

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        public static void ApplyWin11Chrome(IntPtr hwnd)
        {
            try
            {
                // Rounded corners (Win11)
                int cornerPref = 2; // DWMWCP_ROUND
                DwmSetWindowAttribute(hwnd, 33, ref cornerPref, sizeof(int));
                // Match titlebar background to PageBg (COLORREF = 0x00BBGGRR)
                int captionColor = (PageBg.B << 16) | (PageBg.G << 8) | PageBg.R;
                DwmSetWindowAttribute(hwnd, 35, ref captionColor, sizeof(int));
            }
            catch { }
        }

        public static GraphicsPath CreateRoundedRect(RectangleF rect, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float d = radius * 2f;
            if (d <= 0.5f)
            {
                path.AddRectangle(rect);
                return path;
            }
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    internal class RoundedCardPanel : Panel
    {
        public int CornerRadius { get; set; }
        public Color BorderColor { get; set; }
        public Color FillColor { get; set; }

        public RoundedCardPanel()
        {
            CornerRadius = 10;
            BorderColor = FluentStyle.CardBorder;
            FillColor = FluentStyle.CardBg;
            BackColor = FluentStyle.PageBg;
            DoubleBuffered = true;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF rect = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
            using (GraphicsPath path = FluentStyle.CreateRoundedRect(rect, CornerRadius))
            using (SolidBrush br = new SolidBrush(FillColor))
            using (Pen pen = new Pen(BorderColor, 1f))
            {
                e.Graphics.FillPath(br, path);
                e.Graphics.DrawPath(pen, path);
            }
        }
    }

    internal class RoundedTextBoxHost : Panel
    {
        public TextBox InnerBox { get; private set; }
        private bool _focused;
        private readonly float _scale;

        public RoundedTextBoxHost(float dpiScale)
        {
            _scale = dpiScale;
            BackColor = Color.White;
            DoubleBuffered = true;
            int padX = (int)Math.Round(10 * dpiScale);
            int padY = (int)Math.Round(6 * dpiScale);
            Padding = new Padding(padX, padY, padX, padY);

            InnerBox = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                ForeColor = FluentStyle.TextPrimary,
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 9.5f)
            };
            InnerBox.GotFocus += (s, e) => { _focused = true; Invalidate(); };
            InnerBox.LostFocus += (s, e) => { _focused = false; Invalidate(); };
            Controls.Add(InnerBox);
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF rect = new RectangleF(1f, 1f, Width - 2.5f, Height - 2.5f);
            float radius = 6f * _scale;
            using (GraphicsPath path = FluentStyle.CreateRoundedRect(rect, radius))
            using (SolidBrush br = new SolidBrush(Color.White))
            using (Pen pen = new Pen(_focused ? FluentStyle.AccentBorder : FluentStyle.PillBorder, _focused ? Math.Max(1.5f, 1.2f * _scale) : 1f))
            {
                e.Graphics.FillPath(br, path);
                e.Graphics.DrawPath(pen, path);
            }
        }
    }

    internal class FluentPillButton : Control
    {
        private bool _selected;
        private bool _hovered;
        private readonly float _scale;

        public bool Selected
        {
            get { return _selected; }
            set { if (_selected != value) { _selected = value; Invalidate(); } }
        }

        public bool IsPrimaryAction { get; set; }
        public bool IsSecondaryAction { get; set; }

        public FluentPillButton(float dpiScale)
        {
            _scale = dpiScale;
            Cursor = Cursors.Hand;
            DoubleBuffered = true;
            Font = new Font("Microsoft YaHei UI", 9.2f);
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
        }

        protected override void OnMouseEnter(EventArgs e) { _hovered = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hovered = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Space || e.KeyCode == Keys.Enter)
            {
                OnClick(EventArgs.Empty);
                e.Handled = true;
            }
            base.OnKeyDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;

            Color bg, border, fg;
            if (!Enabled)
            {
                bg = FluentStyle.PillBg;
                border = FluentStyle.CardBorder;
                fg = FluentStyle.DisabledText;
            }
            else if (IsPrimaryAction)
            {
                bg = _hovered ? FluentStyle.AccentHover : FluentStyle.Accent;
                border = bg;
                fg = Color.White;
            }
            else if (IsSecondaryAction)
            {
                bg = _hovered ? FluentStyle.PillHover : Color.White;
                border = FluentStyle.PillBorder;
                fg = FluentStyle.TextPrimary;
            }
            else if (_selected)
            {
                bg = FluentStyle.Accent;
                border = FluentStyle.Accent;
                fg = Color.White;
            }
            else
            {
                bg = _hovered ? FluentStyle.PillHover : FluentStyle.PillBg;
                border = _hovered ? FluentStyle.AccentBorder : FluentStyle.PillBorder;
                fg = FluentStyle.TextPrimary;
            }

            RectangleF rect = new RectangleF(1f, 1f, Width - 2.5f, Height - 2.5f);
            float radius = 7f * _scale;
            using (GraphicsPath path = FluentStyle.CreateRoundedRect(rect, radius))
            using (SolidBrush br = new SolidBrush(bg))
            using (Pen pen = new Pen(border, 1f))
            {
                g.FillPath(br, path);
                g.DrawPath(pen, path);
            }

            TextFormatFlags flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;
            TextRenderer.DrawText(g, Text, Font, new Rectangle(0, 0, Width, Height), fg, flags);
        }
    }

    internal class FluentRadioOption : Control
    {
        private bool _checked;
        private bool _hovered;
        private readonly float _scale;

        public bool Checked
        {
            get { return _checked; }
            set { if (_checked != value) { _checked = value; Invalidate(); } }
        }

        public string Subtitle { get; set; }

        public FluentRadioOption(float dpiScale)
        {
            _scale = dpiScale;
            Cursor = Cursors.Hand;
            DoubleBuffered = true;
            Font = new Font("Microsoft YaHei UI", 9.5f);
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
        }

        protected override void OnMouseEnter(EventArgs e) { _hovered = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hovered = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnClick(EventArgs e)
        {
            if (Enabled) base.OnClick(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;

            Color bg = !Enabled ? FluentStyle.PillBg : (_checked ? FluentStyle.AccentSoft : (_hovered ? FluentStyle.PillHover : Color.White));
            Color border = !Enabled ? FluentStyle.CardBorder : (_checked ? FluentStyle.AccentBorder : (_hovered ? FluentStyle.PillBorder : FluentStyle.CardBorder));
            Color fg = !Enabled ? FluentStyle.DisabledText : FluentStyle.TextPrimary;

            RectangleF rect = new RectangleF(1f, 1f, Width - 2.5f, Height - 2.5f);
            float radius = 7f * _scale;
            using (GraphicsPath path = FluentStyle.CreateRoundedRect(rect, radius))
            using (SolidBrush br = new SolidBrush(bg))
            using (Pen pen = new Pen(border, _checked ? Math.Max(1.4f, 1.1f * _scale) : 1f))
            {
                g.FillPath(br, path);
                g.DrawPath(pen, path);
            }

            // Radio circle
            float circleSize = 15f * _scale;
            float cx = 12f * _scale;
            float cy = (Height - circleSize) / 2f;
            RectangleF outerCircle = new RectangleF(cx, cy, circleSize, circleSize);
            if (_checked && Enabled)
            {
                using (SolidBrush br = new SolidBrush(FluentStyle.Accent))
                    g.FillEllipse(br, outerCircle);
                float innerSize = 6f * _scale;
                RectangleF innerCircle = new RectangleF(
                    cx + (circleSize - innerSize) / 2f,
                    cy + (circleSize - innerSize) / 2f,
                    innerSize, innerSize);
                using (SolidBrush br = new SolidBrush(Color.White))
                    g.FillEllipse(br, innerCircle);
            }
            else
            {
                using (SolidBrush br = new SolidBrush(Color.White))
                    g.FillEllipse(br, outerCircle);
                using (Pen pen = new Pen(Enabled ? FluentStyle.PillBorder : FluentStyle.CardBorder, Math.Max(1.3f, 1.1f * _scale)))
                    g.DrawEllipse(pen, outerCircle);
            }

            int textX = (int)Math.Round(cx + circleSize + 10 * _scale);
            Rectangle textRect = new Rectangle(textX, 0, Width - textX - (int)Math.Round(10 * _scale), Height);
            TextFormatFlags flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix;
            TextRenderer.DrawText(g, Text, Font, textRect, fg, flags);
        }
    }

    internal class FluentProgressBar : Control
    {
        private int _maximum = 100;
        private int _value = 0;

        public int Maximum
        {
            get { return _maximum; }
            set { _maximum = Math.Max(1, value); Invalidate(); }
        }

        public int Value
        {
            get { return _value; }
            set { _value = Math.Max(0, Math.Min(_maximum, value)); Invalidate(); }
        }

        public FluentProgressBar()
        {
            DoubleBuffered = true;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float r = Height / 2f;
            RectangleF track = new RectangleF(0, 0, Width - 1f, Height - 1f);
            using (GraphicsPath trackPath = FluentStyle.CreateRoundedRect(track, r))
            using (SolidBrush trackBr = new SolidBrush(Color.FromArgb(229, 233, 240)))
            {
                g.FillPath(trackBr, trackPath);
            }

            float ratio = (float)_value / _maximum;
            float fillW = Math.Max(Height, (Width - 1f) * ratio);
            if (_value > 0)
            {
                RectangleF fill = new RectangleF(0, 0, Math.Min(Width - 1f, fillW), Height - 1f);
                using (GraphicsPath fillPath = FluentStyle.CreateRoundedRect(fill, r))
                using (LinearGradientBrush fillBr = new LinearGradientBrush(
                    fill,
                    Color.FromArgb(0, 120, 212),
                    Color.FromArgb(0, 96, 184),
                    LinearGradientMode.Horizontal))
                {
                    g.FillPath(fillBr, fillPath);
                }
            }
        }
    }

    // ==================== Modern Export Options Dialog ====================

    internal class ExportOptionsForm : Form
    {
        private readonly int _totalSlides;
        private readonly List<int> _selectedSlides;
        private readonly double _slideWpt;
        private readonly double _slideHpt;
        private readonly float _dpiScale;

        private readonly FluentRadioOption _optAll;
        private readonly FluentRadioOption _optSelected;
        private readonly FluentRadioOption _optRange;
        private readonly RoundedTextBoxHost _txtRangeHost;
        private readonly List<FluentPillButton> _resButtons = new List<FluentPillButton>();
        private readonly List<FluentPillButton> _fmtButtons = new List<FluentPillButton>();
        private readonly Label _lblPixelBadge;
        private readonly Label _lblFormatDesc;

        private ExportScopeMode _scopeMode;
        private int _selectedResIndex;
        private int _selectedFmtIndex;

        public List<int> TargetSlideIndices { get; private set; }
        public int SelectedMaxEdgePx { get; private set; }
        public ImageFormatOption SelectedFormat { get; private set; }
        public bool IsFullPresentation { get; private set; }

        private int S(int px)
        {
            return (int)Math.Round(px * _dpiScale);
        }

        public ExportOptionsForm(int totalSlides, List<int> selectedSlides, double slideWpt, double slideHpt, ExportScopeMode initialScope, int defaultMaxEdgePx, string defaultFormatKey)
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

            Text = "图片型 PPT";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Microsoft YaHei UI", 9.5f);
            BackColor = FluentStyle.PageBg;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(S(18), S(14), S(18), S(16));

            int contentW = S(460);

            TableLayoutPanel root = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 5,
                Dock = DockStyle.Fill,
                BackColor = FluentStyle.PageBg,
                Margin = new Padding(0)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, contentW));

            // --- Header ---
            TableLayoutPanel headerPanel = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                Dock = DockStyle.Fill,
                BackColor = FluentStyle.PageBg,
                Margin = new Padding(S(2), 0, S(2), S(12))
            };
            headerPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            Label lblHeader = new Label
            {
                Text = "导出为图片型 PPT",
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 13f, FontStyle.Bold),
                ForeColor = FluentStyle.TextPrimary,
                Margin = new Padding(0, 0, 0, S(2))
            };
            string ratioStr = FormatAspectRatio(slideWpt, slideHpt);
            Label lblSub = new Label
            {
                Text = string.Format("当前演示文稿共 {0} 页 · 画布比例 {1}", totalSlides, ratioStr),
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 8.8f),
                ForeColor = FluentStyle.TextMuted,
                Margin = new Padding(0)
            };
            headerPanel.Controls.Add(lblHeader, 0, 0);
            headerPanel.Controls.Add(lblSub, 0, 1);

            // --- Card 1: Export Scope ---
            RoundedCardPanel cardScope = new RoundedCardPanel
            {
                CornerRadius = S(10),
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(S(14), S(12), S(14), S(12)),
                Margin = new Padding(0, 0, 0, S(12))
            };

            TableLayoutPanel scopeGrid = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 6,
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(0)
            };
            scopeGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            Label lblScopeTitle = MakeSectionTitle("导出范围");
            int optH = S(34);

            _optAll = new FluentRadioOption(_dpiScale)
            {
                Text = string.Format("全部幻灯片（共 {0} 页）", totalSlides),
                Height = optH,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, S(6), 0, S(5))
            };
            _optAll.Click += (s, e) => SetScope(ExportScopeMode.AllSlides);

            string selSummary = FormatPageSummary(_selectedSlides);
            _optSelected = new FluentRadioOption(_dpiScale)
            {
                Text = _selectedSlides.Count > 0
                    ? string.Format("当前选中页（已选 {0} 页：{1}）", _selectedSlides.Count, selSummary)
                    : "当前选中页（未检测到选中页面）",
                Height = optH,
                Dock = DockStyle.Fill,
                Enabled = _selectedSlides.Count > 0,
                Margin = new Padding(0, 0, 0, S(5))
            };
            _optSelected.Click += (s, e) => SetScope(ExportScopeMode.SelectedSlides);

            _optRange = new FluentRadioOption(_dpiScale)
            {
                Text = "指定页码范围",
                Height = optH,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, S(6))
            };
            _optRange.Click += (s, e) =>
            {
                SetScope(ExportScopeMode.CustomRange);
                _txtRangeHost.InnerBox.Focus();
                _txtRangeHost.InnerBox.SelectAll();
            };

            _txtRangeHost = new RoundedTextBoxHost(_dpiScale)
            {
                Height = S(34),
                Dock = DockStyle.Fill,
                Margin = new Padding(S(2), 0, S(2), S(4))
            };
            _txtRangeHost.InnerBox.Text = _selectedSlides.Count > 0 ? selSummary : "1";
            _txtRangeHost.InnerBox.Enter += (s, e) => SetScope(ExportScopeMode.CustomRange);

            Label lblRangeHint = new Label
            {
                Text = "支持单页、逗号与区间，例如：1, 3, 5-8",
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 8.3f),
                ForeColor = FluentStyle.TextMuted,
                Margin = new Padding(S(4), 0, 0, 0)
            };

            scopeGrid.Controls.Add(lblScopeTitle, 0, 0);
            scopeGrid.Controls.Add(_optAll, 0, 1);
            scopeGrid.Controls.Add(_optSelected, 0, 2);
            scopeGrid.Controls.Add(_optRange, 0, 3);
            scopeGrid.Controls.Add(_txtRangeHost, 0, 4);
            scopeGrid.Controls.Add(lblRangeHint, 0, 5);
            cardScope.Controls.Add(scopeGrid);

            // --- Card 2: Resolution ---
            RoundedCardPanel cardRes = new RoundedCardPanel
            {
                CornerRadius = S(10),
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(S(14), S(12), S(14), S(12)),
                Margin = new Padding(0, 0, 0, S(12))
            };

            TableLayoutPanel resGrid = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(0)
            };
            resGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            TableLayoutPanel resHeader = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(0, 0, 0, S(8))
            };
            resHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
            resHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));

            Label lblResTitle = MakeSectionTitle("输出分辨率");
            _lblPixelBadge = new Label
            {
                AutoSize = true,
                Anchor = AnchorStyles.Right,
                Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Bold),
                ForeColor = FluentStyle.Accent,
                Margin = new Padding(0)
            };
            resHeader.Controls.Add(lblResTitle, 0, 0);
            resHeader.Controls.Add(_lblPixelBadge, 1, 0);

            TableLayoutPanel resPills = new TableLayoutPanel
            {
                ColumnCount = Connect.ResolutionOptions.Length,
                RowCount = 1,
                Height = S(34),
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(0)
            };
            float resPct = 100f / Connect.ResolutionOptions.Length;
            _selectedResIndex = Connect.ResolutionOptions.Length - 1;
            for (int i = 0; i < Connect.ResolutionOptions.Length; i++)
            {
                resPills.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, resPct));
                int capturedIdx = i;
                var btn = new FluentPillButton(_dpiScale)
                {
                    Text = Connect.ResolutionOptions[i].ShortName,
                    Dock = DockStyle.Fill,
                    Margin = new Padding(i == 0 ? 0 : S(4), 0, i == Connect.ResolutionOptions.Length - 1 ? 0 : S(4), 0)
                };
                btn.Click += (s, e) => SelectResolution(capturedIdx);
                _resButtons.Add(btn);
                resPills.Controls.Add(btn, i, 0);

                if (Connect.ResolutionOptions[i].MaxEdgePx == defaultMaxEdgePx)
                    _selectedResIndex = i;
            }

            resGrid.Controls.Add(resHeader, 0, 0);
            resGrid.Controls.Add(resPills, 0, 1);
            cardRes.Controls.Add(resGrid);

            // --- Card 3: Image Format ---
            RoundedCardPanel cardFmt = new RoundedCardPanel
            {
                CornerRadius = S(10),
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(S(14), S(12), S(14), S(12)),
                Margin = new Padding(0, 0, 0, S(16))
            };

            TableLayoutPanel fmtGrid = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 3,
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(0)
            };
            fmtGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            Label lblFmtTitle = MakeSectionTitle("图片格式");
            lblFmtTitle.Margin = new Padding(0, 0, 0, S(8));

            TableLayoutPanel fmtPills = new TableLayoutPanel
            {
                ColumnCount = Connect.FormatOptions.Length,
                RowCount = 1,
                Height = S(34),
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(0, 0, 0, S(6))
            };
            float fmtPct = 100f / Connect.FormatOptions.Length;
            _selectedFmtIndex = 0;
            for (int i = 0; i < Connect.FormatOptions.Length; i++)
            {
                fmtPills.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, fmtPct));
                int capturedIdx = i;
                var btn = new FluentPillButton(_dpiScale)
                {
                    Text = Connect.FormatOptions[i].Label,
                    Dock = DockStyle.Fill,
                    Margin = new Padding(i == 0 ? 0 : S(4), 0, i == Connect.FormatOptions.Length - 1 ? 0 : S(4), 0)
                };
                btn.Click += (s, e) => SelectFormat(capturedIdx);
                _fmtButtons.Add(btn);
                fmtPills.Controls.Add(btn, i, 0);

                if (string.Equals(Connect.FormatOptions[i].Key, defaultFormatKey, StringComparison.OrdinalIgnoreCase))
                    _selectedFmtIndex = i;
            }

            _lblFormatDesc = new Label
            {
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 8.3f),
                ForeColor = FluentStyle.TextMuted,
                Margin = new Padding(S(2), 0, 0, 0)
            };

            fmtGrid.Controls.Add(lblFmtTitle, 0, 0);
            fmtGrid.Controls.Add(fmtPills, 0, 1);
            fmtGrid.Controls.Add(_lblFormatDesc, 0, 2);
            cardFmt.Controls.Add(fmtGrid);

            // --- Footer Action Buttons ---
            FlowLayoutPanel footer = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                WrapContents = false,
                BackColor = FluentStyle.PageBg,
                Margin = new Padding(0)
            };

            var btnCancel = new FluentPillButton(_dpiScale)
            {
                Text = "取消",
                IsSecondaryAction = true,
                Size = new Size(S(92), S(36)),
                Font = new Font("Microsoft YaHei UI", 9.5f),
                Margin = new Padding(S(10), 0, 0, 0)
            };
            btnCancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };

            var btnOk = new FluentPillButton(_dpiScale)
            {
                Text = "开始导出",
                IsPrimaryAction = true,
                Size = new Size(S(116), S(36)),
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold),
                Margin = new Padding(0)
            };
            btnOk.Click += OnConfirmClick;

            footer.Controls.Add(btnCancel);
            footer.Controls.Add(btnOk);

            root.Controls.Add(headerPanel, 0, 0);
            root.Controls.Add(cardScope, 0, 1);
            root.Controls.Add(cardRes, 0, 2);
            root.Controls.Add(cardFmt, 0, 3);
            root.Controls.Add(footer, 0, 4);
            Controls.Add(root);

            SelectResolution(_selectedResIndex);
            SelectFormat(_selectedFmtIndex);

            if (initialScope == ExportScopeMode.SelectedSlides && _selectedSlides.Count > 0)
                SetScope(ExportScopeMode.SelectedSlides);
            else if (initialScope == ExportScopeMode.CustomRange)
                SetScope(ExportScopeMode.CustomRange);
            else
                SetScope(ExportScopeMode.AllSlides);

            KeyPreview = true;
            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape) { DialogResult = DialogResult.Cancel; Close(); }
                else if (e.KeyCode == Keys.Enter) { OnConfirmClick(this, EventArgs.Empty); }
            };

            HandleCreated += (s, e) => FluentStyle.ApplyWin11Chrome(Handle);
            Shown += (s, e) =>
            {
                if (_scopeMode == ExportScopeMode.CustomRange)
                {
                    _txtRangeHost.InnerBox.Focus();
                    _txtRangeHost.InnerBox.SelectAll();
                }
            };
        }

        private Label MakeSectionTitle(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 9.2f, FontStyle.Bold),
                ForeColor = FluentStyle.TextPrimary,
                Margin = new Padding(0)
            };
        }

        private void SetScope(ExportScopeMode mode)
        {
            _scopeMode = mode;
            _optAll.Checked = (mode == ExportScopeMode.AllSlides);
            _optSelected.Checked = (mode == ExportScopeMode.SelectedSlides);
            _optRange.Checked = (mode == ExportScopeMode.CustomRange);
        }

        private void SelectResolution(int index)
        {
            _selectedResIndex = index;
            for (int i = 0; i < _resButtons.Count; i++)
                _resButtons[i].Selected = (i == index);

            int w, h;
            Connect.ComputePixelSize(_slideWpt, _slideHpt, Connect.ResolutionOptions[index].MaxEdgePx, out w, out h);
            _lblPixelBadge.Text = string.Format("{0} × {1} px", w, h);
        }

        private void SelectFormat(int index)
        {
            _selectedFmtIndex = index;
            for (int i = 0; i < _fmtButtons.Count; i++)
                _fmtButtons[i].Selected = (i == index);
            _lblFormatDesc.Text = Connect.FormatOptions[index].Description;
        }

        private void OnConfirmClick(object sender, EventArgs e)
        {
            SelectedMaxEdgePx = Connect.ResolutionOptions[_selectedResIndex].MaxEdgePx;
            SelectedFormat = Connect.FormatOptions[_selectedFmtIndex];

            if (_scopeMode == ExportScopeMode.AllSlides)
            {
                TargetSlideIndices = Enumerable.Range(1, _totalSlides).ToList();
                IsFullPresentation = true;
            }
            else if (_scopeMode == ExportScopeMode.SelectedSlides)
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
                if (!Connect.TryParsePageRange(_txtRangeHost.InnerBox.Text, _totalSlides, out parsed, out err))
                {
                    MessageBox.Show(this, err, "页码格式错误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _txtRangeHost.InnerBox.Focus();
                    _txtRangeHost.InnerBox.SelectAll();
                    return;
                }
                TargetSlideIndices = parsed;
                IsFullPresentation = (parsed.Count == _totalSlides && Enumerable.Range(1, _totalSlides).SequenceEqual(parsed));
            }

            DialogResult = DialogResult.OK;
            Close();
        }

        private static string FormatAspectRatio(double w, double h)
        {
            if (h <= 0) return "自定义";
            double r = w / h;
            if (Math.Abs(r - 16.0 / 9.0) < 0.03) return "16:9";
            if (Math.Abs(r - 4.0 / 3.0) < 0.03) return "4:3";
            if (Math.Abs(r - 16.0 / 10.0) < 0.03) return "16:10";
            return string.Format("{0:F2}:1", r);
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

    // ==================== Modern Progress Dialog ====================

    internal class ProgressForm : Form
    {
        private readonly float _dpiScale;
        private readonly Label _lblTitle;
        private readonly Label _lblPercent;
        private readonly Label _lblStatus;
        private readonly FluentProgressBar _bar;

        private int S(int px)
        {
            return (int)Math.Round(px * _dpiScale);
        }

        public ProgressForm(int totalSlides, int w, int h, string formatLabel)
        {
            AutoScaleMode = AutoScaleMode.None;
            using (Graphics g = CreateGraphics())
            {
                _dpiScale = Math.Max(1.0f, g.DpiX / 96.0f);
            }

            Text = "导出进度";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ControlBox = false;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Microsoft YaHei UI", 9.5f);
            BackColor = FluentStyle.PageBg;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(S(16));

            RoundedCardPanel card = new RoundedCardPanel
            {
                CornerRadius = S(10),
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(S(18), S(16), S(18), S(16)),
                Margin = new Padding(0)
            };

            TableLayoutPanel layout = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 3,
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(0)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(410)));

            TableLayoutPanel topRow = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(0, 0, 0, S(12))
            };
            topRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 80f));
            topRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20f));

            _lblTitle = new Label
            {
                Text = string.Format("正在导出 {0} × {1} ({2})", w, h, formatLabel),
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold),
                ForeColor = FluentStyle.TextPrimary,
                Margin = new Padding(0)
            };

            _lblPercent = new Label
            {
                Text = "0%",
                AutoSize = true,
                Anchor = AnchorStyles.Right,
                Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold),
                ForeColor = FluentStyle.Accent,
                Margin = new Padding(0)
            };
            topRow.Controls.Add(_lblTitle, 0, 0);
            topRow.Controls.Add(_lblPercent, 1, 0);

            _bar = new FluentProgressBar
            {
                Dock = DockStyle.Fill,
                Height = S(10),
                Maximum = Math.Max(1, totalSlides),
                Value = 0,
                Margin = new Padding(0, 0, 0, S(12))
            };

            _lblStatus = new Label
            {
                Text = "正在初始化...",
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 8.8f),
                ForeColor = FluentStyle.TextMuted,
                Margin = new Padding(0)
            };

            layout.Controls.Add(topRow, 0, 0);
            layout.Controls.Add(_bar, 0, 1);
            layout.Controls.Add(_lblStatus, 0, 2);
            card.Controls.Add(layout);
            Controls.Add(card);

            HandleCreated += (s, e) => FluentStyle.ApplyWin11Chrome(Handle);
        }

        public void UpdateStatus(int current, string text)
        {
            _bar.Value = current;
            int pct = (int)Math.Round(100.0 * _bar.Value / _bar.Maximum);
            _lblPercent.Text = pct + "%";
            _lblStatus.Text = text;
            _lblPercent.Refresh();
            _lblStatus.Refresh();
            _bar.Refresh();
        }
    }
}
