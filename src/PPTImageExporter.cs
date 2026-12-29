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

        public void OnOpenExportDialog(object control) { ShowDialogAndExport(ExportScopeMode.AllSlides); }
        public void OnOpenSelectedDialog(object control) { ShowDialogAndExport(ExportScopeMode.SelectedSlides); }
        public void OnOpenRangeDialog(object control) { ShowDialogAndExport(ExportScopeMode.CustomRange); }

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

    // ==================== Win11 DWM Acrylic + Liquid Glass Renderer ====================

    internal static class GlassStyle
    {
        public static readonly Color Accent         = Color.FromArgb(0, 114, 214);
        public static readonly Color AccentDark     = Color.FromArgb(0, 92, 184);
        public static readonly Color AccentLight    = Color.FromArgb(40, 148, 240);
        public static readonly Color TextPrimary    = Color.FromArgb(22, 26, 34);
        public static readonly Color TextSecondary  = Color.FromArgb(88, 97, 112);
        public static readonly Color TextDisabled   = Color.FromArgb(156, 163, 175);

        [StructLayout(LayoutKind.Sequential)]
        private struct MARGINS
        {
            public int Left, Right, Top, Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFOHEADER
        {
            public int biSize;
            public int biWidth;
            public int biHeight;
            public short biPlanes;
            public short biBitCount;
            public int biCompression;
            public int biSizeImage;
            public int biXPelsPerMeter;
            public int biYPelsPerMeter;
            public int biClrUsed;
            public int biClrImportant;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFO
        {
            public BITMAPINFOHEADER bmiHeader;
            public int bmiColors;
        }

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        [DllImport("dwmapi.dll")]
        private static extern int DwmExtendFrameIntoClientArea(IntPtr hwnd, ref MARGINS pMarInset);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateCompatibleDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr SelectObject(IntPtr hdc, IntPtr hObject);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr hObject);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateDIBSection(IntPtr hdc, ref BITMAPINFO pbmi, uint iUsage, out IntPtr ppvBits, IntPtr hSection, uint dwOffset);

        [DllImport("gdi32.dll")]
        private static extern bool BitBlt(IntPtr hdcDest, int xDest, int yDest, int w, int h, IntPtr hdcSrc, int xSrc, int ySrc, int rop);

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern bool DestroyIcon(IntPtr handle);

        public static Icon CreateAppIcon()
        {
            const int size = 64;
            using (Bitmap bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb))
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                // Clean rounded square base
                RectangleF bg = new RectangleF(4f, 4f, size - 8f, size - 8f);
                using (GraphicsPath bgPath = RoundedRect(bg, 14f))
                using (LinearGradientBrush bgBr = new LinearGradientBrush(bg, Color.FromArgb(14, 126, 224), Color.FromArgb(0, 96, 190), LinearGradientMode.ForwardDiagonal))
                {
                    g.FillPath(bgBr, bgPath);
                }

                // Minimalist inner picture frame
                RectangleF frame = new RectangleF(14f, 16f, 36f, 32f);
                using (GraphicsPath fPath = RoundedRect(frame, 5f))
                using (Pen fPen = new Pen(Color.White, 3.2f))
                {
                    g.DrawPath(fPen, fPath);
                }

                // Minimalist sun dot
                using (SolidBrush sunBr = new SolidBrush(Color.White))
                {
                    g.FillEllipse(sunBr, 21f, 22f, 6.5f, 6.5f);
                }

                // Minimalist mountain silhouette
                PointF[] hills = new[]
                {
                    new PointF(17f, 45f),
                    new PointF(28f, 33f),
                    new PointF(35f, 40f),
                    new PointF(41f, 31f),
                    new PointF(47f, 45f)
                };
                using (SolidBrush hillBr = new SolidBrush(Color.FromArgb(235, 255, 255, 255)))
                {
                    g.FillPolygon(hillBr, hills);
                }

                IntPtr hIcon = bmp.GetHicon();
                try
                {
                    using (Icon temp = Icon.FromHandle(hIcon))
                    {
                        return (Icon)temp.Clone();
                    }
                }
                finally
                {
                    DestroyIcon(hIcon);
                }
            }
        }

        public static void BeginDragWindow(IntPtr hwnd)
        {
            ReleaseCapture();
            SendMessage(hwnd, 0x00A1, (IntPtr)2, IntPtr.Zero); // WM_NCLBUTTONDOWN, HTCAPTION
        }

        public static bool EnableWin11Acrylic(IntPtr hwnd)
        {
            try
            {
                // Do NOT rely on Environment.OSVersion (host apps like POWERPNT.EXE can shim it to 6.2).
                // Query Win11 DWM directly via HRESULT: Win10 returns E_INVALIDARG cleanly and falls back.
                int darkMode = 0; // Light glass
                DwmSetWindowAttribute(hwnd, 20, ref darkMode, sizeof(int));

                int cornerPref = 2; // DWMWCP_ROUND (native Win11 rounded corners + shadow)
                DwmSetWindowAttribute(hwnd, 33, ref cornerPref, sizeof(int));

                int backdrop = 3; // DWMSBT_TRANSIENTWINDOW (Win11 Acrylic frosted glass)
                int hr1 = DwmSetWindowAttribute(hwnd, 38, ref backdrop, sizeof(int));
                if (hr1 != 0)
                    return false;

                MARGINS m = new MARGINS { Left = -1, Right = -1, Top = -1, Bottom = -1 };
                int hr2 = DwmExtendFrameIntoClientArea(hwnd, ref m);
                return hr2 == 0;
            }
            catch
            {
                return false;
            }
        }

        // Blits a 32bpp premultiplied ARGB bitmap directly to Win32 HDC preserving exact alpha for DWM Acrylic!
        public static void BlitArgbToDc(Graphics targetGraphics, Bitmap argbBitmap)
        {
            int w = argbBitmap.Width;
            int h = argbBitmap.Height;
            IntPtr dstHdc = targetGraphics.GetHdc();
            IntPtr memDc = IntPtr.Zero;
            IntPtr hBmp = IntPtr.Zero;
            IntPtr oldObj = IntPtr.Zero;
            try
            {
                BITMAPINFO bmi = new BITMAPINFO();
                bmi.bmiHeader.biSize = Marshal.SizeOf(typeof(BITMAPINFOHEADER));
                bmi.bmiHeader.biWidth = w;
                bmi.bmiHeader.biHeight = -h; // top-down DIB
                bmi.bmiHeader.biPlanes = 1;
                bmi.bmiHeader.biBitCount = 32;
                bmi.bmiHeader.biCompression = 0; // BI_RGB

                IntPtr bitsPtr;
                memDc = CreateCompatibleDC(dstHdc);
                hBmp = CreateDIBSection(dstHdc, ref bmi, 0, out bitsPtr, IntPtr.Zero, 0);
                if (hBmp == IntPtr.Zero || bitsPtr == IntPtr.Zero) return;

                BitmapData bd = argbBitmap.LockBits(
                    new Rectangle(0, 0, w, h),
                    ImageLockMode.ReadOnly,
                    PixelFormat.Format32bppPArgb);
                try
                {
                    int bytes = Math.Abs(bd.Stride) * h;
                    byte[] buf = new byte[bytes];
                    Marshal.Copy(bd.Scan0, buf, 0, bytes);
                    Marshal.Copy(buf, 0, bitsPtr, bytes);
                }
                finally
                {
                    argbBitmap.UnlockBits(bd);
                }

                oldObj = SelectObject(memDc, hBmp);
                BitBlt(dstHdc, 0, 0, w, h, memDc, 0, 0, 0x00CC0020); // SRCCOPY
            }
            finally
            {
                if (oldObj != IntPtr.Zero && memDc != IntPtr.Zero) SelectObject(memDc, oldObj);
                if (hBmp != IntPtr.Zero) DeleteObject(hBmp);
                if (memDc != IntPtr.Zero) DeleteDC(memDc);
                targetGraphics.ReleaseHdc(dstHdc);
            }
        }

        public static GraphicsPath RoundedRect(RectangleF rect, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float r = Math.Max(0f, Math.Min(radius, Math.Min(rect.Width, rect.Height) / 2f));
            float d = r * 2f;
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

        public static void DrawGlassCard(Graphics g, RectangleF rect, float radius, bool acrylicEnabled, float scale)
        {
            // Subtle ambient shadow
            RectangleF shadowRect = new RectangleF(rect.X, rect.Y + 1.5f * scale, rect.Width, rect.Height);
            using (GraphicsPath sp = RoundedRect(shadowRect, radius))
            using (SolidBrush sb = new SolidBrush(Color.FromArgb(acrylicEnabled ? 18 : 14, 18, 30, 50)))
            {
                g.FillPath(sb, sp);
            }

            // Clean matte frosted white card (bright, crisp contrast over airy frosted backdrop)
            using (GraphicsPath path = RoundedRect(rect, radius))
            using (SolidBrush fill = new SolidBrush(Color.FromArgb(acrylicEnabled ? 232 : 248, 255, 255, 255)))
            {
                g.FillPath(fill, path);

                using (Pen borderPen = new Pen(Color.FromArgb(acrylicEnabled ? 48 : 68, 140, 156, 180), 1f))
                {
                    g.DrawPath(borderPen, path);
                }
            }
        }

        public static void DrawSegmentedGlassSlider(
            Graphics g,
            RectangleF trackRect,
            string[] labels,
            int selectedIndex,
            float animPos,
            bool isDragging,
            int hoveredIndex,
            Font fontNormal,
            Font fontSelected,
            float scale,
            bool acrylicEnabled)
        {
            int count = labels.Length;
            float trackRadius = 7f * scale;
            float thumbRadius = 7f * scale;

            // 1. Slimmer recessed frosted track bar (shorter vertically than the thumb!)
            using (GraphicsPath tp = RoundedRect(trackRect, trackRadius))
            using (SolidBrush trackFill = new SolidBrush(Color.FromArgb(acrylicEnabled ? 128 : 155, 214, 222, 234)))
            {
                g.FillPath(trackFill, tp);
                using (Pen innerBorder = new Pen(Color.FromArgb(72, 130, 146, 172), 1f))
                    g.DrawPath(innerBorder, tp);
            }

            float segW = trackRect.Width / count;

            // Subtle vertical slot dividers along the track
            using (Pen divPen = new Pen(Color.FromArgb(65, 130, 148, 172), 1f))
            {
                for (int i = 1; i < count; i++)
                {
                    float dx = trackRect.X + i * segW;
                    g.DrawLine(divPen, dx, trackRect.Y + 7f * scale, dx, trackRect.Bottom - 7f * scale);
                }
            }

            // Subtle hover highlight inside track for non-selected segments
            if (hoveredIndex >= 0 && hoveredIndex < count && hoveredIndex != selectedIndex && !isDragging)
            {
                RectangleF hovRect = new RectangleF(
                    trackRect.X + hoveredIndex * segW + 2f * scale,
                    trackRect.Y + 2f * scale,
                    segW - 4f * scale,
                    trackRect.Height - 4f * scale);
                using (GraphicsPath hp = RoundedRect(hovRect, 5f * scale))
                using (SolidBrush hb = new SolidBrush(Color.FromArgb(80, 255, 255, 255)))
                {
                    g.FillPath(hb, hp);
                }
            }

            // 2. Raised sliding thumb block (visibly TALLER than the track so users immediately know it slides!)
            float overhangY = 4.5f * scale;
            float thumbX = trackRect.X + animPos * segW;
            RectangleF thumbRect = new RectangleF(
                thumbX,
                trackRect.Y - overhangY,
                segW,
                trackRect.Height + overhangY * 2f);

            // Crisp elevation shadow under raised thumb
            RectangleF thumbShadow = new RectangleF(thumbRect.X, thumbRect.Y + 2.2f * scale, thumbRect.Width, thumbRect.Height);
            using (GraphicsPath tsp = RoundedRect(thumbShadow, thumbRadius))
            using (SolidBrush tsb = new SolidBrush(Color.FromArgb(isDragging ? 58 : 38, 15, 36, 72)))
            {
                g.FillPath(tsb, tsp);
            }

            // Clean matte frosted elevated thumb block (restrained rounded corners, no liquid sheen)
            using (GraphicsPath thp = RoundedRect(thumbRect, thumbRadius))
            using (SolidBrush thFill = new SolidBrush(isDragging ? Color.FromArgb(255, 246, 250, 255) : Color.White))
            using (Pen rimPen = new Pen(Color.FromArgb(isDragging ? 245 : 210, 0, 114, 214), Math.Max(1.4f, 1.2f * scale)))
            {
                g.FillPath(thFill, thp);
                g.DrawPath(rimPen, thp);
            }

            // Subtle bottom accent indicator bar inside thumb for unmistakable slider feel
            float barW = Math.Min(segW * 0.34f, 20f * scale);
            float barH = 2.4f * scale;
            RectangleF gripBar = new RectangleF(
                thumbRect.X + (thumbRect.Width - barW) / 2f,
                thumbRect.Bottom - barH - 2.6f * scale,
                barW,
                barH);
            using (GraphicsPath gp = RoundedRect(gripBar, barH / 2f))
            using (SolidBrush gb = new SolidBrush(Color.FromArgb(isDragging ? 230 : 175, 0, 114, 214)))
            {
                g.FillPath(gb, gp);
            }

            // 3. Segment labels (centered cleanly)
            using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            {
                for (int i = 0; i < count; i++)
                {
                    bool isActive = (i == selectedIndex);
                    RectangleF cell = isActive
                        ? new RectangleF(thumbRect.X, thumbRect.Y, thumbRect.Width, thumbRect.Height - 2.5f * scale)
                        : new RectangleF(trackRect.X + i * segW, trackRect.Y, segW, trackRect.Height);
                    Color textColor = isActive ? AccentDark : Color.FromArgb(62, 72, 88);
                    using (SolidBrush tb = new SolidBrush(textColor))
                    {
                        g.DrawString(labels[i], isActive ? fontSelected : fontNormal, tb, cell, sf);
                    }
                }
            }
        }

        public static void DrawGlassButton(Graphics g, RectangleF rect, string text, Font font, bool isPrimary, bool isHovered, float scale)
        {
            float r = 7f * scale;

            // Subtle shadow
            RectangleF sh = new RectangleF(rect.X, rect.Y + 1.5f * scale, rect.Width, rect.Height);
            using (GraphicsPath sp = RoundedRect(sh, r))
            using (SolidBrush sb = new SolidBrush(Color.FromArgb(isPrimary ? 38 : 18, isPrimary ? 0 : 20, isPrimary ? 70 : 35, isPrimary ? 150 : 60)))
            {
                g.FillPath(sb, sp);
            }

            using (GraphicsPath path = RoundedRect(rect, r))
            {
                if (isPrimary)
                {
                    Color fill = isHovered ? Color.FromArgb(245, 0, 98, 190) : Color.FromArgb(242, 0, 114, 214);
                    using (SolidBrush br = new SolidBrush(fill))
                        g.FillPath(br, path);
                }
                else
                {
                    Color fill = isHovered ? Color.FromArgb(240, 244, 247, 252) : Color.FromArgb(222, 255, 255, 255);
                    using (SolidBrush br = new SolidBrush(fill))
                        g.FillPath(br, path);
                    using (Pen p = new Pen(Color.FromArgb(isHovered ? 135 : 95, 130, 145, 168), 1f))
                        g.DrawPath(p, path);
                }
            }

            using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            using (SolidBrush tb = new SolidBrush(isPrimary ? Color.White : TextPrimary))
            {
                g.DrawString(text, font, tb, rect, sf);
            }
        }
    }

    // ==================== 2-Column Liquid Glass Export Options Dialog ====================

    internal class ExportOptionsForm : Form
    {
        private readonly int _totalSlides;
        private readonly List<int> _selectedSlides;
        private readonly double _slideWpt;
        private readonly double _slideHpt;
        private readonly float _dpiScale;
        private bool _acrylicEnabled;

        private readonly string[] _resLabels;
        private readonly string[] _fmtLabels;

        // Interactive state
        private ExportScopeMode _scopeMode;
        private int _resIndex;
        private int _fmtIndex;
        private float _resAnimPos;
        private float _fmtAnimPos;

        private bool _draggingRes;
        private bool _draggingFmt;
        private int _hoverRes = -1;
        private int _hoverFmt = -1;
        private int _hoverScope = -1;
        private bool _hoverOk;
        private bool _hoverCancel;
        private bool _hoverClose;
        private bool _rangeFocused;

        // Cached layout rectangles
        private RectangleF _rcClose;
        private RectangleF _rcLeftCard;
        private RectangleF _rcRightTopCard;
        private RectangleF _rcRightBotCard;
        private RectangleF[] _rcScopes = new RectangleF[3];
        private RectangleF _rcRangeBox;
        private RectangleF _rcResTrack;
        private RectangleF _rcFmtTrack;
        private RectangleF _rcBtnOk;
        private RectangleF _rcBtnCancel;

        private readonly TextBox _txtRange;
        private readonly Timer _animTimer;
        private readonly Icon _appIcon;

        // Fonts
        private readonly Font _fTitle;
        private readonly Font _fSub;
        private readonly Font _fSection;
        private readonly Font _fBody;
        private readonly Font _fBodyBold;
        private readonly Font _fSmall;
        private readonly Font _fBtn;

        public List<int> TargetSlideIndices { get; private set; }
        public int SelectedMaxEdgePx { get; private set; }
        public ImageFormatOption SelectedFormat { get; private set; }
        public bool IsFullPresentation { get; private set; }

        private int S(int px) { return (int)Math.Round(px * _dpiScale); }
        private float Sf(float px) { return px * _dpiScale; }

        public ExportOptionsForm(int totalSlides, List<int> selectedSlides, double slideWpt, double slideHpt, ExportScopeMode initialScope, int defaultMaxEdgePx, string defaultFormatKey)
        {
            _totalSlides = totalSlides;
            _selectedSlides = selectedSlides ?? new List<int>();
            _slideWpt = slideWpt;
            _slideHpt = slideHpt;

            _resLabels = Connect.ResolutionOptions.Select(r => r.ShortName).ToArray();
            _fmtLabels = Connect.FormatOptions.Select(f => f.Label).ToArray();

            _resIndex = Connect.ResolutionOptions.Length - 1;
            for (int i = 0; i < Connect.ResolutionOptions.Length; i++)
                if (Connect.ResolutionOptions[i].MaxEdgePx == defaultMaxEdgePx) _resIndex = i;
            _resAnimPos = _resIndex;

            _fmtIndex = 0;
            for (int i = 0; i < Connect.FormatOptions.Length; i++)
                if (string.Equals(Connect.FormatOptions[i].Key, defaultFormatKey, StringComparison.OrdinalIgnoreCase)) _fmtIndex = i;
            _fmtAnimPos = _fmtIndex;

            if (initialScope == ExportScopeMode.SelectedSlides && _selectedSlides.Count > 0)
                _scopeMode = ExportScopeMode.SelectedSlides;
            else if (initialScope == ExportScopeMode.CustomRange)
                _scopeMode = ExportScopeMode.CustomRange;
            else
                _scopeMode = ExportScopeMode.AllSlides;

            AutoScaleMode = AutoScaleMode.None;
            using (Graphics g = CreateGraphics())
                _dpiScale = Math.Max(1.0f, g.DpiX / 96.0f);

            _fTitle    = new Font("Microsoft YaHei UI", 13.5f, FontStyle.Bold);
            _fSub      = new Font("Microsoft YaHei UI", 8.8f);
            _fSection  = new Font("Microsoft YaHei UI", 9.6f, FontStyle.Bold);
            _fBody     = new Font("Microsoft YaHei UI", 9.2f);
            _fBodyBold = new Font("Microsoft YaHei UI", 9.2f, FontStyle.Bold);
            _fSmall    = new Font("Microsoft YaHei UI", 8.2f);
            _fBtn      = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);

            Text = "图片型 PPT";
            _appIcon = GlassStyle.CreateAppIcon();
            Icon = _appIcon;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(S(760), S(388));
            BackColor = Color.Black;
            DoubleBuffered = true;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);

            ComputeLayout();

            // Native single-line TextBox placed cleanly inside our rounded glass input frame
            string selSummary = FormatPageSummary(_selectedSlides);
            _txtRange = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                ForeColor = GlassStyle.TextPrimary,
                Font = _fBody,
                Text = _selectedSlides.Count > 0 ? selSummary : "1"
            };
            PositionRangeTextBox();
            _txtRange.GotFocus += (s, e) => { _rangeFocused = true; _scopeMode = ExportScopeMode.CustomRange; Invalidate(); };
            _txtRange.LostFocus += (s, e) => { _rangeFocused = false; Invalidate(); };
            Controls.Add(_txtRange);

            _animTimer = new Timer { Interval = 16 };
            _animTimer.Tick += OnAnimTick;

            KeyPreview = true;
            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape) { DialogResult = DialogResult.Cancel; Close(); }
                else if (e.KeyCode == Keys.Enter) { ConfirmExport(); }
            };

            Shown += (s, e) =>
            {
                if (_scopeMode == ExportScopeMode.CustomRange)
                {
                    _txtRange.Focus();
                    _txtRange.SelectionStart = _txtRange.Text.Length;
                    _txtRange.SelectionLength = 0;
                }
            };
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            _acrylicEnabled = GlassStyle.EnableWin11Acrylic(Handle);
            if (!_acrylicEnabled)
                BackColor = Color.FromArgb(236, 241, 248);
        }

        private void ComputeLayout()
        {
            float pad = Sf(20);
            float gap = Sf(14);
            float headerH = Sf(52);
            float footerH = Sf(52);
            float cardY = pad + headerH;
            float cardH = ClientSize.Height - cardY - footerH - pad;

            float closeSize = Sf(30);
            _rcClose = new RectangleF(ClientSize.Width - pad - closeSize, pad - Sf(2), closeSize, closeSize);

            float totalW = ClientSize.Width - pad * 2f;
            float leftW = (totalW - gap) * 0.455f;
            float rightW = totalW - gap - leftW;

            _rcLeftCard = new RectangleF(pad, cardY, leftW, cardH);

            float topRightH = (cardH - gap) * 0.47f;
            float botRightH = cardH - gap - topRightH;
            _rcRightTopCard = new RectangleF(pad + leftW + gap, cardY, rightW, topRightH);
            _rcRightBotCard = new RectangleF(pad + leftW + gap, cardY + topRightH + gap, rightW, botRightH);

            // Left card internal layout
            float lx = _rcLeftCard.X + Sf(14);
            float lw = _rcLeftCard.Width - Sf(28);
            float ly = _rcLeftCard.Y + Sf(38);
            float optH = Sf(34);
            float optGap = Sf(7);
            for (int i = 0; i < 3; i++)
            {
                _rcScopes[i] = new RectangleF(lx, ly + i * (optH + optGap), lw, optH);
            }
            _rcRangeBox = new RectangleF(lx, _rcScopes[2].Bottom + Sf(8), lw, Sf(33));

            // Right top card track (slimmer track so raised thumb clearly protrudes top & bottom!)
            _rcResTrack = new RectangleF(
                _rcRightTopCard.X + Sf(14),
                _rcRightTopCard.Y + Sf(49),
                _rcRightTopCard.Width - Sf(28),
                Sf(31));

            // Right bottom card track
            _rcFmtTrack = new RectangleF(
                _rcRightBotCard.X + Sf(14),
                _rcRightBotCard.Y + Sf(44),
                _rcRightBotCard.Width - Sf(28),
                Sf(31));

            // Footer buttons
            float btnH = Sf(36);
            float btnY = ClientSize.Height - pad - btnH + Sf(2);
            float cancelW = Sf(94);
            float okW = Sf(126);
            _rcBtnCancel = new RectangleF(ClientSize.Width - pad - cancelW, btnY, cancelW, btnH);
            _rcBtnOk = new RectangleF(_rcBtnCancel.X - Sf(10) - okW, btnY, okW, btnH);
        }

        private void PositionRangeTextBox()
        {
            if (_txtRange == null) return;
            int padX = S(10);
            int txtH = _txtRange.PreferredHeight;
            int y = (int)Math.Round(_rcRangeBox.Y + (_rcRangeBox.Height - txtH) / 2f);
            _txtRange.Location = new Point((int)Math.Round(_rcRangeBox.X) + padX, y);
            _txtRange.Width = (int)Math.Round(_rcRangeBox.Width) - padX * 2;
        }

        private void OnAnimTick(object sender, EventArgs e)
        {
            bool needMore = false;
            if (!_draggingRes)
            {
                float diff = _resIndex - _resAnimPos;
                if (Math.Abs(diff) < 0.01f) _resAnimPos = _resIndex;
                else { _resAnimPos += diff * 0.28f; needMore = true; }
            }
            if (!_draggingFmt)
            {
                float diff = _fmtIndex - _fmtAnimPos;
                if (Math.Abs(diff) < 0.01f) _fmtAnimPos = _fmtIndex;
                else { _fmtAnimPos += diff * 0.28f; needMore = true; }
            }

            Invalidate();
            if (!needMore) _animTimer.Stop();
        }

        private void StartAnim()
        {
            if (!_animTimer.Enabled) _animTimer.Start();
        }

        private RectangleF ExpandedHitRect(RectangleF track)
        {
            float m = Sf(5.5f);
            return new RectangleF(track.X, track.Y - m, track.Width, track.Height + m * 2f);
        }

        private float TrackPosFromX(RectangleF track, int count, float mouseX)
        {
            float segW = track.Width / count;
            float rel = (mouseX - track.X - segW / 2f) / segW;
            return Math.Max(0f, Math.Min(count - 1f, rel));
        }

        private int SegmentIndexFromX(RectangleF track, int count, float mouseX)
        {
            float segW = track.Width / count;
            int idx = (int)Math.Floor((mouseX - track.X) / segW);
            return Math.Max(0, Math.Min(count - 1, idx));
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            PointF pt = e.Location;

            if (_rcClose.Contains(pt))
            {
                DialogResult = DialogResult.Cancel;
                Close();
                return;
            }
            if (_rcBtnCancel.Contains(pt))
            {
                DialogResult = DialogResult.Cancel;
                Close();
                return;
            }
            if (_rcBtnOk.Contains(pt))
            {
                ConfirmExport();
                return;
            }

            // Scope options
            for (int i = 0; i < 3; i++)
            {
                if (_rcScopes[i].Contains(pt))
                {
                    if (i == 1 && _selectedSlides.Count == 0) return;
                    _scopeMode = (ExportScopeMode)i;
                    if (i == 2)
                    {
                        _txtRange.Focus();
                        _txtRange.SelectAll();
                    }
                    else
                    {
                        Focus();
                    }
                    Invalidate();
                    return;
                }
            }

            if (_rcRangeBox.Contains(pt))
            {
                _scopeMode = ExportScopeMode.CustomRange;
                _txtRange.Focus();
                Invalidate();
                return;
            }

            // Resolution segmented slider (click or drag!)
            if (ExpandedHitRect(_rcResTrack).Contains(pt))
            {
                _draggingRes = true;
                Capture = true;
                _resAnimPos = TrackPosFromX(_rcResTrack, _resLabels.Length, pt.X);
                _resIndex = (int)Math.Round(_resAnimPos);
                Invalidate();
                return;
            }

            // Format segmented slider (click or drag!)
            if (ExpandedHitRect(_rcFmtTrack).Contains(pt))
            {
                _draggingFmt = true;
                Capture = true;
                _fmtAnimPos = TrackPosFromX(_rcFmtTrack, _fmtLabels.Length, pt.X);
                _fmtIndex = (int)Math.Round(_fmtAnimPos);
                Invalidate();
                return;
            }

            // Drag window from header or empty backdrop
            if (pt.Y < _rcLeftCard.Y || (!_rcLeftCard.Contains(pt) && !_rcRightTopCard.Contains(pt) && !_rcRightBotCard.Contains(pt)))
            {
                GlassStyle.BeginDragWindow(Handle);
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            PointF pt = e.Location;

            if (_draggingRes)
            {
                _resAnimPos = TrackPosFromX(_rcResTrack, _resLabels.Length, pt.X);
                _resIndex = (int)Math.Round(_resAnimPos);
                Invalidate();
                return;
            }
            if (_draggingFmt)
            {
                _fmtAnimPos = TrackPosFromX(_rcFmtTrack, _fmtLabels.Length, pt.X);
                _fmtIndex = (int)Math.Round(_fmtAnimPos);
                Invalidate();
                return;
            }

            bool hClose = _rcClose.Contains(pt);
            bool hOk = _rcBtnOk.Contains(pt);
            bool hCancel = _rcBtnCancel.Contains(pt);

            int hScope = -1;
            for (int i = 0; i < 3; i++)
                if (_rcScopes[i].Contains(pt) && !(i == 1 && _selectedSlides.Count == 0)) hScope = i;

            int hRes = ExpandedHitRect(_rcResTrack).Contains(pt) ? SegmentIndexFromX(_rcResTrack, _resLabels.Length, pt.X) : -1;
            int hFmt = ExpandedHitRect(_rcFmtTrack).Contains(pt) ? SegmentIndexFromX(_rcFmtTrack, _fmtLabels.Length, pt.X) : -1;

            bool interactive = hClose || hOk || hCancel || hScope >= 0 || hRes >= 0 || hFmt >= 0;
            Cursor = interactive ? Cursors.Hand : Cursors.Default;

            if (hClose != _hoverClose || hOk != _hoverOk || hCancel != _hoverCancel ||
                hScope != _hoverScope || hRes != _hoverRes || hFmt != _hoverFmt)
            {
                _hoverClose = hClose;
                _hoverOk = hOk;
                _hoverCancel = hCancel;
                _hoverScope = hScope;
                _hoverRes = hRes;
                _hoverFmt = hFmt;
                Invalidate();
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_draggingRes)
            {
                _draggingRes = false;
                Capture = false;
                _resIndex = Math.Max(0, Math.Min(_resLabels.Length - 1, (int)Math.Round(_resAnimPos)));
                StartAnim();
                Invalidate();
            }
            if (_draggingFmt)
            {
                _draggingFmt = false;
                Capture = false;
                _fmtIndex = Math.Max(0, Math.Min(_fmtLabels.Length - 1, (int)Math.Round(_fmtAnimPos)));
                StartAnim();
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (!_draggingRes && !_draggingFmt)
            {
                _hoverClose = _hoverOk = _hoverCancel = false;
                _hoverScope = _hoverRes = _hoverFmt = -1;
                Invalidate();
            }
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            // Fully painted via 32bpp ARGB composition in OnPaint
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            using (Bitmap canvas = new Bitmap(ClientSize.Width, ClientSize.Height, PixelFormat.Format32bppPArgb))
            using (Graphics g = Graphics.FromImage(canvas))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;

                // 1. Glass backdrop base
                if (_acrylicEnabled)
                {
                    g.CompositingMode = CompositingMode.SourceCopy;
                    g.Clear(Color.FromArgb(148, 250, 252, 255));
                    g.CompositingMode = CompositingMode.SourceOver;
                }
                else
                {
                    using (LinearGradientBrush fallbackBg = new LinearGradientBrush(
                        new Rectangle(0, 0, ClientSize.Width, ClientSize.Height),
                        Color.FromArgb(240, 245, 252),
                        Color.FromArgb(228, 236, 247),
                        LinearGradientMode.ForwardDiagonal))
                    {
                        g.FillRectangle(fallbackBg, 0, 0, ClientSize.Width, ClientSize.Height);
                    }
                }

                // 2. Top header
                float pad = Sf(20);
                using (SolidBrush brTitle = new SolidBrush(GlassStyle.TextPrimary))
                    g.DrawString("导出为图片型 PPT", _fTitle, brTitle, pad + Sf(2), pad - Sf(2));

                string subText = string.Format("当前演示文稿共 {0} 页 · 画布比例 {1}", _totalSlides, FormatAspectRatio(_slideWpt, _slideHpt));
                using (SolidBrush brSub = new SolidBrush(GlassStyle.TextSecondary))
                    g.DrawString(subText, _fSub, brSub, pad + Sf(3), pad + Sf(25));

                // Close button (clean subtle rounded square)
                using (GraphicsPath cp = GlassStyle.RoundedRect(_rcClose, Sf(6)))
                using (SolidBrush cb = new SolidBrush(_hoverClose ? Color.FromArgb(220, 224, 58, 58) : Color.FromArgb(_acrylicEnabled ? 120 : 170, 255, 255, 255)))
                {
                    g.FillPath(cb, cp);
                }
                float cx = _rcClose.X + _rcClose.Width / 2f;
                float cy = _rcClose.Y + _rcClose.Height / 2f;
                float xr = Sf(5.2f);
                using (Pen xp = new Pen(_hoverClose ? Color.White : GlassStyle.TextSecondary, Math.Max(1.5f, Sf(1.4f))))
                {
                    xp.StartCap = LineCap.Round;
                    xp.EndCap = LineCap.Round;
                    g.DrawLine(xp, cx - xr, cy - xr, cx + xr, cy + xr);
                    g.DrawLine(xp, cx + xr, cy - xr, cx - xr, cy + xr);
                }

                // 3. Draw 3 Frosted Glass Cards (2-column layout)
                float cardR = Sf(10);
                GlassStyle.DrawGlassCard(g, _rcLeftCard, cardR, _acrylicEnabled, _dpiScale);
                GlassStyle.DrawGlassCard(g, _rcRightTopCard, cardR, _acrylicEnabled, _dpiScale);
                GlassStyle.DrawGlassCard(g, _rcRightBotCard, cardR, _acrylicEnabled, _dpiScale);

                // --- Left Card: Export Scope ---
                using (SolidBrush brSec = new SolidBrush(GlassStyle.TextPrimary))
                    g.DrawString("导出范围", _fSection, brSec, _rcLeftCard.X + Sf(14), _rcLeftCard.Y + Sf(12));

                string selSummary = FormatPageSummary(_selectedSlides);
                string[] scopeTexts = new[]
                {
                    string.Format("全部幻灯片（共 {0} 页）", _totalSlides),
                    _selectedSlides.Count > 0
                        ? string.Format("当前选中页（已选 {0} 页：{1}）", _selectedSlides.Count, selSummary)
                        : "当前选中页（未检测到选中页面）",
                    "指定页码范围"
                };

                for (int i = 0; i < 3; i++)
                {
                    bool enabled = !(i == 1 && _selectedSlides.Count == 0);
                    bool selected = ((int)_scopeMode == i) && enabled;
                    bool hovered = (_hoverScope == i) && enabled;
                    DrawScopeOption(g, _rcScopes[i], scopeTexts[i], selected, hovered, enabled);
                }

                // Rounded input host behind _txtRange
                float inR = Sf(6);
                using (GraphicsPath rp = GlassStyle.RoundedRect(_rcRangeBox, inR))
                using (SolidBrush rb = new SolidBrush(Color.White))
                using (Pen pen = new Pen(
                    (_rangeFocused || _scopeMode == ExportScopeMode.CustomRange) ? GlassStyle.Accent : Color.FromArgb(140, 175, 190, 210),
                    (_rangeFocused || _scopeMode == ExportScopeMode.CustomRange) ? Math.Max(1.5f, Sf(1.2f)) : 1f))
                {
                    g.FillPath(rb, rp);
                    g.DrawPath(pen, rp);
                }

                using (SolidBrush brHint = new SolidBrush(GlassStyle.TextSecondary))
                    g.DrawString("支持多区间与单页混排，例如：1, 3-5, 8, 10-12", _fSmall, brHint, _rcRangeBox.X + Sf(2), _rcRangeBox.Bottom + Sf(6));

                // --- Right Top Card: Resolution Slider ---
                using (SolidBrush brSec = new SolidBrush(GlassStyle.TextPrimary))
                    g.DrawString("输出分辨率", _fSection, brSec, _rcRightTopCard.X + Sf(14), _rcRightTopCard.Y + Sf(13));

                int pxW, pxH;
                Connect.ComputePixelSize(_slideWpt, _slideHpt, Connect.ResolutionOptions[_resIndex].MaxEdgePx, out pxW, out pxH);
                string badgeText = string.Format("{0} × {1} px", pxW, pxH);
                SizeF badgeSz = g.MeasureString(badgeText, _fSmall);
                RectangleF badgeRc = new RectangleF(
                    _rcRightTopCard.Right - Sf(14) - badgeSz.Width - Sf(14),
                    _rcRightTopCard.Y + Sf(11),
                    badgeSz.Width + Sf(14),
                    Sf(22));
                using (GraphicsPath bp = GlassStyle.RoundedRect(badgeRc, Sf(5)))
                using (SolidBrush bb = new SolidBrush(Color.FromArgb(30, 0, 114, 214)))
                using (SolidBrush bt = new SolidBrush(GlassStyle.AccentDark))
                using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                {
                    g.FillPath(bb, bp);
                    g.DrawString(badgeText, _fSmall, bt, badgeRc, sf);
                }

                GlassStyle.DrawSegmentedGlassSlider(
                    g, _rcResTrack, _resLabels, _resIndex, _resAnimPos, _draggingRes, _hoverRes,
                    _fBody, _fBodyBold, _dpiScale, _acrylicEnabled);

                // --- Right Bottom Card: Image Format Slider ---
                using (SolidBrush brSec = new SolidBrush(GlassStyle.TextPrimary))
                    g.DrawString("图片格式", _fSection, brSec, _rcRightBotCard.X + Sf(14), _rcRightBotCard.Y + Sf(12));

                GlassStyle.DrawSegmentedGlassSlider(
                    g, _rcFmtTrack, _fmtLabels, _fmtIndex, _fmtAnimPos, _draggingFmt, _hoverFmt,
                    _fBody, _fBodyBold, _dpiScale, _acrylicEnabled);

                string fmtDesc = Connect.FormatOptions[_fmtIndex].Description;
                using (SolidBrush brDesc = new SolidBrush(GlassStyle.TextSecondary))
                    g.DrawString(fmtDesc, _fSmall, brDesc, _rcFmtTrack.X + Sf(2), _rcFmtTrack.Bottom + Sf(13));

                // 4. Footer buttons
                GlassStyle.DrawGlassButton(g, _rcBtnOk, "开始导出", _fBtn, true, _hoverOk, _dpiScale);
                GlassStyle.DrawGlassButton(g, _rcBtnCancel, "取消", _fBody, false, _hoverCancel, _dpiScale);

                // Subtle window outer border
                if (!_acrylicEnabled)
                {
                    using (Pen wp = new Pen(Color.FromArgb(160, 180, 200), 1f))
                        g.DrawRectangle(wp, 0, 0, ClientSize.Width - 1, ClientSize.Height - 1);
                }

                GlassStyle.BlitArgbToDc(e.Graphics, canvas);
            }
        }

        private void DrawScopeOption(Graphics g, RectangleF rect, string text, bool selected, bool hovered, bool enabled)
        {
            float r = Sf(6);
            Color bg = !enabled
                ? Color.FromArgb(95, 240, 243, 248)
                : (selected ? Color.FromArgb(185, 224, 241, 255) : (hovered ? Color.FromArgb(165, 240, 246, 255) : Color.FromArgb(125, 255, 255, 255)));
            Color bd = !enabled
                ? Color.FromArgb(60, 180, 190, 205)
                : (selected ? GlassStyle.Accent : Color.FromArgb(hovered ? 120 : 75, 145, 165, 190));

            using (GraphicsPath path = GlassStyle.RoundedRect(rect, r))
            using (SolidBrush br = new SolidBrush(bg))
            using (Pen pen = new Pen(bd, selected ? Math.Max(1.4f, Sf(1.1f)) : 1f))
            {
                g.FillPath(br, path);
                g.DrawPath(pen, path);
            }

            // Radio circle
            float cs = Sf(15);
            float cx = rect.X + Sf(11);
            float cy = rect.Y + (rect.Height - cs) / 2f;
            RectangleF outer = new RectangleF(cx, cy, cs, cs);
            if (selected)
            {
                using (SolidBrush br = new SolidBrush(GlassStyle.Accent))
                    g.FillEllipse(br, outer);
                float isz = Sf(5.8f);
                using (SolidBrush br = new SolidBrush(Color.White))
                    g.FillEllipse(br, cx + (cs - isz) / 2f, cy + (cs - isz) / 2f, isz, isz);
            }
            else
            {
                using (SolidBrush br = new SolidBrush(Color.FromArgb(220, 255, 255, 255)))
                    g.FillEllipse(br, outer);
                using (Pen pen = new Pen(enabled ? Color.FromArgb(160, 130, 145, 168) : Color.FromArgb(120, 180, 190, 200), Math.Max(1.3f, Sf(1.1f))))
                    g.DrawEllipse(pen, outer);
            }

            float tx = cx + cs + Sf(9);
            RectangleF textRc = new RectangleF(tx, rect.Y, rect.Right - tx - Sf(8), rect.Height);
            using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
            using (SolidBrush tb = new SolidBrush(enabled ? (selected ? GlassStyle.AccentDark : GlassStyle.TextPrimary) : GlassStyle.TextDisabled))
            {
                g.DrawString(text, selected ? _fBodyBold : _fBody, tb, textRc, sf);
            }
        }

        private void ConfirmExport()
        {
            SelectedMaxEdgePx = Connect.ResolutionOptions[_resIndex].MaxEdgePx;
            SelectedFormat = Connect.FormatOptions[_fmtIndex];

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

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_animTimer != null) _animTimer.Dispose();
                if (_appIcon != null) _appIcon.Dispose();
                _fTitle.Dispose();
                _fSub.Dispose();
                _fSection.Dispose();
                _fBody.Dispose();
                _fBodyBold.Dispose();
                _fSmall.Dispose();
                _fBtn.Dispose();
            }
            base.Dispose(disposing);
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
                if (pages[i] == prev + 1) prev = pages[i];
                else
                {
                    ranges.Add(start == prev ? start.ToString() : start + "-" + prev);
                    start = prev = pages[i];
                }
            }
            ranges.Add(start == prev ? start.ToString() : start + "-" + prev);
            string joined = string.Join(", ", ranges);
            return joined.Length > 20 ? joined.Substring(0, 17) + "..." : joined;
        }
    }

    // ==================== Liquid Glass Progress Dialog ====================

    internal class ProgressForm : Form
    {
        private readonly float _dpiScale;
        private bool _acrylicEnabled;
        private readonly int _totalSlides;
        private readonly string _titleText;
        private int _current;
        private string _statusText = "正在初始化...";

        private readonly Font _fTitle;
        private readonly Font _fPct;
        private readonly Font _fStatus;
        private readonly Icon _appIcon;

        private int S(int px) { return (int)Math.Round(px * _dpiScale); }
        private float Sf(float px) { return px * _dpiScale; }

        public ProgressForm(int totalSlides, int w, int h, string formatLabel)
        {
            _totalSlides = Math.Max(1, totalSlides);
            _titleText = string.Format("正在导出 {0} × {1} ({2})", w, h, formatLabel);

            AutoScaleMode = AutoScaleMode.None;
            using (Graphics g = CreateGraphics())
                _dpiScale = Math.Max(1.0f, g.DpiX / 96.0f);

            _fTitle  = new Font("Microsoft YaHei UI", 10.2f, FontStyle.Bold);
            _fPct    = new Font("Microsoft YaHei UI", 10.2f, FontStyle.Bold);
            _fStatus = new Font("Microsoft YaHei UI", 8.8f);

            Text = "导出进度";
            _appIcon = GlassStyle.CreateAppIcon();
            Icon = _appIcon;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(S(460), S(132));
            BackColor = Color.Black;
            DoubleBuffered = true;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            _acrylicEnabled = GlassStyle.EnableWin11Acrylic(Handle);
            if (!_acrylicEnabled) BackColor = Color.FromArgb(236, 241, 248);
        }

        public void UpdateStatus(int current, string text)
        {
            _current = Math.Max(0, Math.Min(_totalSlides, current));
            _statusText = text ?? "";
            Invalidate();
            Update();
        }

        protected override void OnPaintBackground(PaintEventArgs e) { }

        protected override void OnPaint(PaintEventArgs e)
        {
            using (Bitmap canvas = new Bitmap(ClientSize.Width, ClientSize.Height, PixelFormat.Format32bppPArgb))
            using (Graphics g = Graphics.FromImage(canvas))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;

                if (_acrylicEnabled)
                {
                    g.CompositingMode = CompositingMode.SourceCopy;
                    g.Clear(Color.FromArgb(148, 250, 252, 255));
                    g.CompositingMode = CompositingMode.SourceOver;
                }
                else
                {
                    g.Clear(Color.FromArgb(236, 241, 248));
                }

                float pad = Sf(14);
                RectangleF card = new RectangleF(pad, pad, ClientSize.Width - pad * 2f, ClientSize.Height - pad * 2f);
                GlassStyle.DrawGlassCard(g, card, Sf(10), _acrylicEnabled, _dpiScale);

                float x = card.X + Sf(18);
                float w = card.Width - Sf(36);

                using (SolidBrush bt = new SolidBrush(GlassStyle.TextPrimary))
                    g.DrawString(_titleText, _fTitle, bt, x, card.Y + Sf(16));

                int pct = (int)Math.Round(100.0 * _current / _totalSlides);
                using (StringFormat sfR = new StringFormat { Alignment = StringAlignment.Far })
                using (SolidBrush bp = new SolidBrush(GlassStyle.Accent))
                    g.DrawString(pct + "%", _fPct, bp, new RectangleF(x, card.Y + Sf(16), w, Sf(24)), sfR);

                RectangleF track = new RectangleF(x, card.Y + Sf(49), w, Sf(11));
                float r = track.Height / 2f;
                using (GraphicsPath tp = GlassStyle.RoundedRect(track, r))
                using (SolidBrush tb = new SolidBrush(Color.FromArgb(115, 200, 212, 228)))
                    g.FillPath(tb, tp);

                if (_current > 0)
                {
                    float fw = Math.Max(track.Height, track.Width * ((float)_current / _totalSlides));
                    RectangleF fill = new RectangleF(track.X, track.Y, Math.Min(track.Width, fw), track.Height);
                    using (GraphicsPath fp = GlassStyle.RoundedRect(fill, r))
                    using (LinearGradientBrush fb = new LinearGradientBrush(fill, GlassStyle.AccentLight, GlassStyle.AccentDark, LinearGradientMode.Horizontal))
                        g.FillPath(fb, fp);
                }

                using (SolidBrush bs = new SolidBrush(GlassStyle.TextSecondary))
                    g.DrawString(_statusText, _fStatus, bs, x, card.Y + Sf(71));

                GlassStyle.BlitArgbToDc(e.Graphics, canvas);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_appIcon != null) _appIcon.Dispose();
                _fTitle.Dispose();
                _fPct.Dispose();
                _fStatus.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
