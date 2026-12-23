using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace SnapPaste
{
    static class Native
    {
        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool UnregisterHotKey(IntPtr hWnd, int id);

        [DllImport("user32.dll")]
        public static extern bool SetProcessDPIAware();

        [DllImport("user32.dll")]
        public static extern bool DestroyIcon(IntPtr hIcon);

        [DllImport("user32.dll")]
        public static extern bool SetCursorPos(int X, int Y);

        [DllImport("user32.dll")]
        public static extern bool GetCursorPos(out POINT lpPoint);

        [DllImport("user32.dll")]
        public static extern void mouse_event(uint dwFlags, uint dx, uint dy, int dwData, UIntPtr dwExtraInfo);

        // ---- 窗口自动识别用 ----
        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumWindowsProc proc, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetWindowTextLength(IntPtr hWnd);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetClassName(IntPtr hWnd, StringBuilder buf, int max);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);

        [DllImport("user32.dll")]
        public static extern int GetWindowLong(IntPtr hWnd, int index);

        [DllImport("user32.dll")]
        public static extern IntPtr GetAncestor(IntPtr hWnd, uint flags);

        [DllImport("dwmapi.dll")]
        public static extern int DwmGetWindowAttribute(IntPtr hWnd, int attr, out RECT value, int size);

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT { public int Left, Top, Right, Bottom; }

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT { public int X; public int Y; }

        public const int GWL_EXSTYLE = -20;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_NOACTIVATE = 0x08000000;
        public const uint GA_ROOT = 2;
        public const int DWMWA_EXTENDED_FRAME_BOUNDS = 9;

        public const int WM_HOTKEY = 0x0312;
        public const uint MOD_ALT = 0x0001;
        public const uint MOD_CONTROL = 0x0002;
        public const uint MOD_SHIFT = 0x0004;
        public const uint MOD_WIN = 0x0008;
        public const uint MOD_NOREPEAT = 0x4000;
        public const uint MOUSEEVENTF_WHEEL = 0x0800;
    }

    enum Tool { None, Rect, Ellipse, Arrow, Pen, Mosaic, Text, Number, Highlight, Picker }

    class Config
    {
        public string saveFolder = "";
        public string hotkeyScreenshot = "Ctrl+Alt+D";
        public string hotkeySaveClipboard = "Ctrl+Alt+S";
        public string format = "png";
        public int jpegQuality = 92;
        public string fileNamePattern = "截图_yyyyMMdd_HHmmss";
        public bool copyFileToClipboard = true;
        public bool showBalloon = true;
        public bool showEditor = true;
        public int scrollFrames = 20;
        public bool splitMonitorSelect = false;   // true = 框选限制在起始那块屏幕内
        public bool trimScroll = true;            // true = 滚动长图自动裁掉纯白边

        // 大模型（文字识别 / 翻译）配置
        public string aiBaseUrl = "";
        public string aiApiKey = "";
        public string aiModel = "";
        public string aiTextModel = "";     // 翻译用的纯文本模型，留空=沿用 aiModel
        public string aiTargetLang = "中文";
        public int aiTimeoutSec = 60;       // 单次请求超时秒数，本地 ollama 可以调大

        public static Config Load(string path)
        {
            Config c = new Config();
            if (!File.Exists(path))
            {
                c.Save(path);
                return c;
            }
            string[] lines = File.ReadAllLines(path, Encoding.UTF8);
            foreach (string raw in lines)
            {
                string line = raw.Trim();
                if (line.Length == 0) continue;
                if (line.StartsWith(";") || line.StartsWith("#")) continue;
                int i = line.IndexOf('=');
                if (i <= 0) continue;
                string k = line.Substring(0, i).Trim().ToLowerInvariant();
                string v = line.Substring(i + 1).Trim();
                switch (k)
                {
                    case "savefolder": c.saveFolder = v; break;
                    case "hotkeyscreenshot": if (v.Length > 0) c.hotkeyScreenshot = v; break;
                    case "hotkeysaveclipboard": if (v.Length > 0) c.hotkeySaveClipboard = v; break;
                    case "format": c.format = v.ToLowerInvariant(); break;
                    case "jpegquality":
                        int q;
                        if (int.TryParse(v, out q)) { c.jpegQuality = Math.Max(1, Math.Min(100, q)); }
                        break;
                    case "filenamepattern": if (v.Length > 0) c.fileNamePattern = v; break;
                    case "copyfiletoclipboard": c.copyFileToClipboard = IsTrue(v); break;
                    case "showballoon": c.showBalloon = IsTrue(v); break;
                    case "showeditor": c.showEditor = IsTrue(v); break;
                    case "scrollframes":
                        int sf;
                        if (int.TryParse(v, out sf)) { c.scrollFrames = Math.Max(2, Math.Min(40, sf)); }
                        break;
                    case "splitmonitorselect": c.splitMonitorSelect = IsTrue(v); break;
                    case "trimscroll": c.trimScroll = IsTrue(v); break;
                    case "aibaseurl": c.aiBaseUrl = v; break;
                    case "aiapikey": c.aiApiKey = v; break;
                    case "aimodel": c.aiModel = v; break;
                    case "aitextmodel": c.aiTextModel = v; break;
                    case "aitargetlang": if (v.Length > 0) c.aiTargetLang = v; break;
                    case "aitimeoutsec":
                        int ts;
                        if (int.TryParse(v, out ts)) { c.aiTimeoutSec = Math.Max(5, Math.Min(600, ts)); }
                        break;
                }
            }
            return c;
        }

        static bool IsTrue(string v)
        {
            string s = v.Trim().ToLowerInvariant();
            return s == "1" || s == "true" || s == "yes" || s == "on";
        }

        public bool IsJpeg()
        {
            return format == "jpg" || format == "jpeg";
        }

        // ===== 大模型相关 =====

        public bool AiConfigured()
        {
            return aiBaseUrl != null && aiBaseUrl.Trim().Length > 0
                && aiApiKey != null && aiApiKey.Trim().Length > 0
                && aiModel != null && aiModel.Trim().Length > 0;
        }

        // 服务地址容错：可以填到 /v1，也可以直接填完整的 /chat/completions
        public string AiEndpoint()
        {
            string b = aiBaseUrl == null ? "" : aiBaseUrl.Trim();
            if (b.Length == 0) return "";
            if (b.EndsWith("/chat/completions", StringComparison.OrdinalIgnoreCase)) return b;
            while (b.EndsWith("/")) b = b.Substring(0, b.Length - 1);
            return b + "/chat/completions";
        }

        public string ResolveSaveFolder()
        {
            string dir = saveFolder;
            if (dir == null || dir.Trim().Length == 0)
            {
                dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyPictures), "截图");
            }
            dir = Environment.ExpandEnvironmentVariables(dir);
            Directory.CreateDirectory(dir);
            return dir;
        }

        public void Save(string path)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("; 截图快存 SnapPaste 配置文件（建议在托盘图标右键 -> 设置 里修改，保存后立即生效）");
            sb.AppendLine("; 说明：以 ; 或 # 开头的是注释行");
            sb.AppendLine("");
            sb.AppendLine("; 截图保存目录。留空 = 保存到 图片\\截图");
            sb.AppendLine("; 支持环境变量写法，例如 %USERPROFILE%\\Pictures\\截图");
            sb.AppendLine("saveFolder=" + saveFolder);
            sb.AppendLine("");
            sb.AppendLine("; 框选截图快捷键。写法：Ctrl / Alt / Shift / Win 用 + 连接，最后是字母或 F1-F12");
            sb.AppendLine("hotkeyScreenshot=" + hotkeyScreenshot);
            sb.AppendLine("");
            sb.AppendLine("; 把剪贴板里的图片直接存成文件的快捷键");
            sb.AppendLine("hotkeySaveClipboard=" + hotkeySaveClipboard);
            sb.AppendLine("");
            sb.AppendLine("; 保存格式：png 或 jpg");
            sb.AppendLine("format=" + format);
            sb.AppendLine("");
            sb.AppendLine("; jpg 质量 1-100（仅 format=jpg 时有效）");
            sb.AppendLine("jpegQuality=" + jpegQuality);
            sb.AppendLine("");
            sb.AppendLine("; 文件名格式（.NET 时间格式串）");
            sb.AppendLine("fileNamePattern=" + fileNamePattern);
            sb.AppendLine("");
            sb.AppendLine("; 框选结束后是否弹出标注工具栏（true=进入编辑；false=松手直接保存）");
            sb.AppendLine("showEditor=" + (showEditor ? "true" : "false"));
            sb.AppendLine("");
            sb.AppendLine("; 滚动截图最多拍多少屏（2-40）");
            sb.AppendLine("scrollFrames=" + scrollFrames);
            sb.AppendLine("");
            sb.AppendLine("; 多屏时是否每块屏分别框选：true = 框选不能跨过屏幕接缝（坐标更准）；false = 可以跨屏框一块");
            sb.AppendLine("splitMonitorSelect=" + (splitMonitorSelect ? "true" : "false"));
            sb.AppendLine("");
            sb.AppendLine("; 滚动长图拼好后是否自动裁掉四周的纯白边");
            sb.AppendLine("trimScroll=" + (trimScroll ? "true" : "false"));
            sb.AppendLine("");
            sb.AppendLine("; 存完后是否把图片以\"文件\"形式放进剪贴板：之后在任何地方 Ctrl+V 贴出来的都是文件");
            sb.AppendLine("copyFileToClipboard=" + (copyFileToClipboard ? "true" : "false"));
            sb.AppendLine("");
            sb.AppendLine("; 保存成功是否弹气泡提示");
            sb.AppendLine("showBalloon=" + (showBalloon ? "true" : "false"));
            sb.AppendLine("");
            sb.AppendLine("; ===== 大模型（截图文字识别 / 翻译）=====");
            sb.AppendLine("; 接口需兼容 OpenAI：POST {服务地址}/chat/completions，Authorization: Bearer {密钥}");
            sb.AppendLine("; 服务地址示例：https://ark.cn-beijing.volces.com/api/v3  或  https://api.openai.com/v1");
            sb.AppendLine("; 填写时填到 /v1 这一级即可，程序会自动补 /chat/completions");
            sb.AppendLine("aiBaseUrl=" + (aiBaseUrl == null ? "" : aiBaseUrl));
            sb.AppendLine("");
            sb.AppendLine("; 接口密钥（Bearer Token）");
            sb.AppendLine("aiApiKey=" + (aiApiKey == null ? "" : aiApiKey));
            sb.AppendLine("");
            sb.AppendLine("; 模型名称，必须是支持图片输入的模型（如 doubao-1.5-vision-pro / gpt-4o-mini / qwen-vl-plus / qwen3-vl:8b）");
            sb.AppendLine("aiModel=" + (aiModel == null ? "" : aiModel));
            sb.AppendLine("");
            sb.AppendLine("; 翻译用的纯文本模型。留空 = 翻译也用上面那个模型");
            sb.AppendLine("; 本地 ollama 可以填 qwen2.5:7b 这类只做文本的模型，识别仍走上一个视觉模型");
            sb.AppendLine("aiTextModel=" + (aiTextModel == null ? "" : aiTextModel));
            sb.AppendLine("");
            sb.AppendLine("; 单次请求超时秒数（5-600）。本地 ollama 首次加载模型可能很慢，建议 180 以上");
            sb.AppendLine("aiTimeoutSec=" + aiTimeoutSec);
            sb.AppendLine("");
            sb.AppendLine("; 翻译的默认目标语言（中文/繁体中文/英文/日文/韩文/法文/德文/俄文/西班牙文/葡萄牙文/阿拉伯文/泰文/越南文）");
            sb.AppendLine("aiTargetLang=" + (aiTargetLang == null ? "中文" : aiTargetLang));
            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(true));
        }
    }

    class AiResult
    {
        public bool Ok;
        public string Text = "";
        public string Code = "";
        public string Message = "";

        public static AiResult Good(string text)
        {
            AiResult r = new AiResult();
            r.Ok = true;
            r.Text = text == null ? "" : text;
            return r;
        }

        public static AiResult Fail(string code, string message)
        {
            AiResult r = new AiResult();
            r.Ok = false;
            r.Code = code;
            r.Message = message;
            return r;
        }
    }

    // 极简 JSON 解析（只读）：为了从大模型返回里取字段，避免额外引用
    class JsonLite
    {
        string s;
        int i;

        public static object Parse(string text)
        {
            if (text == null) throw new FormatException("内容为空");
            JsonLite p = new JsonLite();
            p.s = text;
            p.i = 0;
            p.SkipWs();
            object v = p.ReadValue();
            return v;
        }

        void SkipWs()
        {
            while (i < s.Length)
            {
                char c = s[i];
                if (c == ' ' || c == '\t' || c == '\r' || c == '\n') { i++; continue; }
                break;
            }
        }

        void Expect(string lit)
        {
            if (i + lit.Length > s.Length) throw new FormatException("不完整的常量");
            if (string.CompareOrdinal(s, i, lit, 0, lit.Length) != 0) throw new FormatException("非法常量");
            i += lit.Length;
        }

        object ReadValue()
        {
            SkipWs();
            if (i >= s.Length) throw new FormatException("内容意外结束");
            char c = s[i];
            if (c == '{') return ReadObject();
            if (c == '[') return ReadArray();
            if (c == '"') return ReadString();
            if (c == 't') { Expect("true"); return true; }
            if (c == 'f') { Expect("false"); return false; }
            if (c == 'n') { Expect("null"); return null; }
            return ReadNumber();
        }

        Dictionary<string, object> ReadObject()
        {
            Dictionary<string, object> d = new Dictionary<string, object>();
            i++;
            while (true)
            {
                SkipWs();
                if (i >= s.Length) throw new FormatException("对象未闭合");
                if (s[i] == '}') { i++; break; }
                if (s[i] == ',') { i++; continue; }
                string k = ReadString();
                SkipWs();
                if (i >= s.Length || s[i] != ':') throw new FormatException("缺少冒号");
                i++;
                d[k] = ReadValue();
            }
            return d;
        }

        List<object> ReadArray()
        {
            List<object> a = new List<object>();
            i++;
            while (true)
            {
                SkipWs();
                if (i >= s.Length) throw new FormatException("数组未闭合");
                if (s[i] == ']') { i++; break; }
                if (s[i] == ',') { i++; continue; }
                a.Add(ReadValue());
            }
            return a;
        }

        string ReadString()
        {
            SkipWs();
            if (i >= s.Length || s[i] != '"') throw new FormatException("缺少字符串");
            i++;
            StringBuilder sb = new StringBuilder();
            while (true)
            {
                if (i >= s.Length) throw new FormatException("字符串未闭合");
                char c = s[i];
                if (c == '"') { i++; break; }
                if (c == '\\')
                {
                    i++;
                    if (i >= s.Length) throw new FormatException("转义不完整");
                    char e = s[i];
                    if (e == 'n') sb.Append('\n');
                    else if (e == 'r') sb.Append('\r');
                    else if (e == 't') sb.Append('\t');
                    else if (e == 'b') sb.Append('\b');
                    else if (e == 'f') sb.Append('\f');
                    else if (e == 'u')
                    {
                        if (i + 4 >= s.Length) throw new FormatException("Unicode 转义不完整");
                        string hex = s.Substring(i + 1, 4);
                        int code;
                        if (!int.TryParse(hex, System.Globalization.NumberStyles.HexNumber, null, out code))
                            throw new FormatException("Unicode 转义非法");
                        sb.Append((char)code);
                        i += 4;
                    }
                    else sb.Append(e);
                    i++;
                    continue;
                }
                sb.Append(c);
                i++;
            }
            return sb.ToString();
        }

        double ReadNumber()
        {
            int start = i;
            while (i < s.Length)
            {
                char c = s[i];
                if ((c >= '0' && c <= '9') || c == '-' || c == '+' || c == '.' || c == 'e' || c == 'E') { i++; continue; }
                break;
            }
            if (i == start) throw new FormatException("非法数值");
            double d;
            if (!double.TryParse(s.Substring(start, i - start), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d))
                throw new FormatException("数值解析失败");
            return d;
        }
    }

    static class AiClient
    {
        // 单次请求超时（毫秒），自测里会临时调小
        public static int TimeoutMs = 30000;

        public static readonly string[] Languages = new string[] {
            "中文", "繁体中文", "英文", "日文", "韩文", "法文", "德文",
            "俄文", "西班牙文", "葡萄牙文", "阿拉伯文", "泰文", "越南文"
        };
        static readonly string[] LangPrompt = new string[] {
            "简体中文", "繁体中文", "英文（English）", "日文（日本語）", "韩文（한국어）", "法文（Français）", "德文（Deutsch）",
            "俄文（Русский）", "西班牙文（Español）", "葡萄牙文（Português）", "阿拉伯文（العربية）", "泰文（ไทย）", "越南文（Tiếng Việt）"
        };

        static AiClient()
        {
            try
            {
                int proto = 3072; // TLS 1.2
                try { proto |= 12288; } catch { } // TLS 1.3（老系统上没有这个值）
                ServicePointManager.SecurityProtocol = (SecurityProtocolType)proto;
            }
            catch { }
            try { ServicePointManager.Expect100Continue = false; } catch { }
        }

        public static bool IsValidLanguage(string lang)
        {
            if (lang == null) return false;
            string s = lang.Trim();
            for (int i = 0; i < Languages.Length; i++)
                if (string.Compare(Languages[i], s, true) == 0) return true;
            return false;
        }

        static string PromptOf(string lang)
        {
            string s = lang == null ? "" : lang.Trim();
            for (int i = 0; i < Languages.Length; i++)
                if (string.Compare(Languages[i], s, true) == 0) return LangPrompt[i];
            return s;
        }

        public static AiResult CheckConfig(Config cfg)
        {
            if (cfg == null) return AiResult.Fail("NO_CONFIG", "还没有读到配置内容。");
            if (cfg.aiBaseUrl == null || cfg.aiBaseUrl.Trim().Length == 0)
                return AiResult.Fail("NO_URL", "还没有配置大模型服务地址。");
            if (cfg.aiApiKey == null || cfg.aiApiKey.Trim().Length == 0)
                return AiResult.Fail("NO_KEY", "还没有配置接口密钥。");
            if (cfg.aiModel == null || cfg.aiModel.Trim().Length == 0)
                return AiResult.Fail("NO_MODEL", "还没有配置模型名称。");
            string url = cfg.AiEndpoint();
            Uri u;
            if (!Uri.TryCreate(url, UriKind.Absolute, out u))
                return AiResult.Fail("BAD_URL", "服务地址不是合法的网址：" + cfg.aiBaseUrl);
            if (u.Scheme != "http" && u.Scheme != "https")
                return AiResult.Fail("BAD_URL", "服务地址必须以 http:// 或 https:// 开头。");
            return AiResult.Good("");
        }

        public static AiResult Recognize(Config cfg, Bitmap img)
        {
            if (img == null) return AiResult.Fail("EMPTY_IMAGE", "没有可识别的图片。");
            if (img.Width < 8 || img.Height < 8)
                return AiResult.Fail("EMPTY_IMAGE", "图片尺寸太小（" + img.Width + "×" + img.Height + "），无法识别。");
            string prompt = "请识别这张图片里的全部文字，按原文的阅读顺序输出纯文本，保留原来的段落和换行。"
                + "不要翻译，不要解释，不要添加任何前后缀说明。如果图里没有文字，就输出空内容。";
            return Chat(cfg, prompt, img);
        }

        public static AiResult Translate(Config cfg, string text, string targetLang)
        {
            if (text == null || text.Trim().Length == 0)
                return AiResult.Fail("EMPTY_TEXT", "没有可以翻译的文字内容。");
            if (!IsValidLanguage(targetLang))
                return AiResult.Fail("BAD_LANG", "目标语言无效：“" + (targetLang == null ? "" : targetLang) + "”。");
            string prompt = "把下面这段文字翻译成" + PromptOf(targetLang)
                + "，按原文的段落和换行分段输出，只输出译文本身，不要解释，不要重复原文：\n\n" + text;
            return Chat(cfg, prompt, null, TextModelOf(cfg));
        }

        // 翻译用的模型：填了“翻译用文本模型”就用它，否则沿用识别那个模型
        static string TextModelOf(Config cfg)
        {
            if (cfg != null && cfg.aiTextModel != null && cfg.aiTextModel.Trim().Length > 0)
                return cfg.aiTextModel.Trim();
            return cfg == null ? "" : cfg.aiModel.Trim();
        }

        // 设置窗口里的“测试连接”：只发一句很短的文本请求，验证地址 / 密钥 / 模型是否可用
        public static AiResult Ping(Config cfg)
        {
            AiResult r = Chat(cfg, "请只回复两个字符：OK", null);
            if (r.Ok)
            {
                string t = r.Text.Trim();
                if (t.Length == 0) return AiResult.Fail("BAD_JSON", "接口连通了，但模型没有返回内容。");
                if (t.Length > 60) t = t.Substring(0, 60) + "…";
                return AiResult.Good(t);
            }
            return r;
        }

        static AiResult Chat(Config cfg, string prompt, Bitmap img)
        {
            return Chat(cfg, prompt, img, cfg == null || cfg.aiModel == null ? "" : cfg.aiModel.Trim());
        }

        static AiResult Chat(Config cfg, string prompt, Bitmap img, string model)
        {
            AiResult chk = CheckConfig(cfg);
            if (!chk.Ok) return chk;
            if (model == null || model.Trim().Length == 0)
                return AiResult.Fail("NO_MODEL", "还没有配置模型名称。");
            model = model.Trim();

            string dataUrl = null;
            if (img != null)
            {
                AiResult enc = EncodeImage(img, out dataUrl);
                if (!enc.Ok) return enc;
            }

            StringBuilder sb = new StringBuilder();
            sb.Append("{\"model\":").Append(JsonStr(model));
            sb.Append(",\"temperature\":0,\"stream\":false,\"messages\":[{\"role\":\"user\",\"content\":");
            if (dataUrl == null)
            {
                sb.Append(JsonStr(prompt));
            }
            else
            {
                sb.Append("[{\"type\":\"image_url\",\"image_url\":{\"url\":").Append(JsonStr(dataUrl)).Append("}},");
                sb.Append("{\"type\":\"text\",\"text\":").Append(JsonStr(prompt)).Append("}]");
            }
            sb.Append("}]}");
            string payload = sb.ToString();

            Uri uri;
            try { uri = new Uri(cfg.AiEndpoint()); }
            catch (Exception ex) { return AiResult.Fail("BAD_URL", "服务地址格式不正确：" + ex.Message); }

            TrayContext.Log("ai request: " + uri + " model=" + model
                + " image=" + (img != null ? "yes" : "no") + " payload=" + payload.Length + " bytes");

            HttpWebRequest req = null;
            try { req = (HttpWebRequest)WebRequest.Create(uri); }
            catch (Exception ex) { return AiResult.Fail("BAD_URL", "无法创建网络请求：" + ex.Message); }

            int timeoutMs = TimeoutMs;
            if (cfg != null && cfg.aiTimeoutSec > 0) timeoutMs = cfg.aiTimeoutSec * 1000;

            int status = 0;
            string body = null;
            try
            {
                req.Method = "POST";
                req.ContentType = "application/json; charset=utf-8";
                req.Accept = "application/json";
                req.UserAgent = "SnapPaste/1.0";
                req.Timeout = timeoutMs;
                req.ReadWriteTimeout = timeoutMs;
                req.KeepAlive = false;
                req.AllowAutoRedirect = true;
                req.Headers.Add("Authorization", "Bearer " + cfg.aiApiKey.Trim());
                byte[] data = Encoding.UTF8.GetBytes(payload);
                req.ContentLength = data.Length;
                using (Stream st = req.GetRequestStream())
                {
                    st.Write(data, 0, data.Length);
                    st.Flush();
                }
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                {
                    status = (int)resp.StatusCode;
                    body = ReadAll(resp);
                }
            }
            catch (WebException we)
            {
                if (we.Status == WebExceptionStatus.Timeout)
                    return AiResult.Fail("TIMEOUT", "请求超时（" + (timeoutMs / 1000) + " 秒内没有响应）。");
                HttpWebResponse er = we.Response as HttpWebResponse;
                if (er != null)
                {
                    status = (int)er.StatusCode;
                    try { body = ReadAll(er); } catch { body = null; }
                    try { er.Close(); } catch { }
                }
                else
                {
                    string hint = "";
                    if (we.Status == WebExceptionStatus.NameResolutionFailure) hint = "域名解析失败，检查服务地址是否写错。";
                    else if (we.Status == WebExceptionStatus.ConnectFailure) hint = "连不上服务，检查网络、代理或防火墙。";
                    else if (we.Status == WebExceptionStatus.TrustFailure || we.Status == WebExceptionStatus.SecureChannelFailure)
                        hint = "HTTPS 证书校验失败。";
                    else if (we.Status == WebExceptionStatus.ReceiveFailure || we.Status == WebExceptionStatus.SendFailure)
                        hint = "连接被中断。";
                    TrayContext.Log("ai network error: " + we.Status + " " + we.Message);
                    return AiResult.Fail("NETWORK", "网络请求失败：" + we.Message + (hint.Length > 0 ? "（" + hint + "）" : ""));
                }
            }
            catch (Exception ex)
            {
                TrayContext.Log("ai request exception: " + ex);
                return AiResult.Fail("NETWORK", "请求没有发出去：" + ex.Message);
            }

            TrayContext.Log("ai response: HTTP " + status + " body=" + (body == null ? "(空)" : body.Length + " bytes"));
            if (body == null) body = "";

            if (status < 200 || status >= 300)
            {
                string msg = ExtractError(body);
                if (msg.Length == 0) msg = "服务返回了 HTTP " + status;
                string code = "HTTP_" + status;
                string extra = "";
                if (status == 401) extra = "（接口密钥无效或已过期）";
                else if (status == 403) extra = "（密钥没有该模型的权限）";
                else if (status == 404) extra = "（服务地址路径不对，一般要填到 /v1 这一级）";
                else if (status == 429) extra = "（请求太频繁或额度用尽）";
                else if (status >= 500) extra = "（服务端出错，稍后重试）";
                else if (status == 400 && IsMultimodalReject(msg, img))
                {
                    code = "NO_VISION";
                    extra = "（这个模型不接受图片输入，识别要用视觉模型，例如本地 ollama 的 qwen3-vl:8b、llava，或云端的视觉模型）";
                }
                return AiResult.Fail(code, msg + extra);
            }

            object root;
            try { root = JsonLite.Parse(body); }
            catch (Exception ex)
            {
                return AiResult.Fail("BAD_JSON", "服务返回的不是合法 JSON（" + ex.Message + "）。可能这个地址不是 OpenAI 兼容接口。");
            }
            string content = ExtractContent(root);
            if (content == null)
            {
                string em = ExtractError(body);
                if (em.Length > 0) return AiResult.Fail("BAD_JSON", "服务返回了错误：" + em);
                return AiResult.Fail("BAD_JSON", "服务返回的内容里找不到文字结果（缺少 choices[0].message.content），可能模型名不对或不是 OpenAI 兼容接口。");
            }
            content = content.Trim();
            TrayContext.Log("ai ok: " + content.Length + " chars");
            return AiResult.Good(content);
        }

        // 服务端因为“模型不支持图片”拒绝请求时的识别（ollama 会返回
        // "Multimodal data provided, but model does not support multimodal requests."）
        static bool IsMultimodalReject(string msg, Bitmap img)
        {
            if (img == null || msg == null) return false;
            string m = msg.ToLowerInvariant();
            return m.Contains("multimodal") || m.Contains("does not support image")
                || m.Contains("不支持图片") || m.Contains("vision");
        }

        static string ReadAll(WebResponse resp)
        {
            if (resp == null) return "";
            using (Stream st = resp.GetResponseStream())
            {
                if (st == null) return "";
                using (StreamReader sr = new StreamReader(st, Encoding.UTF8))
                    return sr.ReadToEnd();
            }
        }

        static string ExtractContent(object root)
        {
            Dictionary<string, object> d = root as Dictionary<string, object>;
            if (d == null) return null;
            object ch;
            if (!d.TryGetValue("choices", out ch)) return null;
            List<object> arr = ch as List<object>;
            if (arr == null || arr.Count == 0) return null;
            Dictionary<string, object> first = arr[0] as Dictionary<string, object>;
            if (first == null) return null;

            // 标准 chat 格式：choices[0].message.content
            object mObj;
            if (first.TryGetValue("message", out mObj))
            {
                Dictionary<string, object> msg = mObj as Dictionary<string, object>;
                if (msg != null)
                {
                    object cObj;
                    if (msg.TryGetValue("content", out cObj))
                    {
                        string s = cObj as string;
                        if (s != null) return s;
                        List<object> parts = cObj as List<object>;
                        if (parts != null)
                        {
                            StringBuilder sb = new StringBuilder();
                            foreach (object p in parts)
                            {
                                Dictionary<string, object> pd = p as Dictionary<string, object>;
                                if (pd == null) continue;
                                object tObj;
                                if (pd.TryGetValue("text", out tObj)) sb.Append(tObj as string);
                            }
                            return sb.ToString();
                        }
                    }
                }
            }
            // completion 格式：choices[0].text
            object t2;
            if (first.TryGetValue("text", out t2)) return t2 as string;
            return null;
        }

        static string ExtractError(string body)
        {
            if (body == null || body.Trim().Length == 0) return "";
            try
            {
                object root = JsonLite.Parse(body);
                Dictionary<string, object> d = root as Dictionary<string, object>;
                if (d == null) return "";
                object eObj;
                if (d.TryGetValue("error", out eObj))
                {
                    string es = eObj as string;
                    if (es != null) return es;
                    Dictionary<string, object> ed = eObj as Dictionary<string, object>;
                    if (ed != null)
                    {
                        object msg;
                        if (ed.TryGetValue("message", out msg) && msg is string) return (string)msg;
                        if (ed.TryGetValue("code", out msg) && msg is string) return (string)msg;
                    }
                }
                object m2;
                if (d.TryGetValue("message", out m2) && m2 is string) return (string)m2;
                if (d.TryGetValue("msg", out m2) && m2 is string) return (string)m2;
            }
            catch { }
            return "";
        }

        // 图片检查 + 压缩 + 转 base64 data URL
        static AiResult EncodeImage(Bitmap img, out string dataUrl)
        {
            dataUrl = null;
            if (img == null) return AiResult.Fail("EMPTY_IMAGE", "没有可识别的图片。");
            if (img.Width < 8 || img.Height < 8)
                return AiResult.Fail("EMPTY_IMAGE", "图片尺寸太小（" + img.Width + "×" + img.Height + "），无法识别。");

            PixelFormat pf = img.PixelFormat;
            if (pf == PixelFormat.Format1bppIndexed || pf == PixelFormat.Format4bppIndexed || pf == PixelFormat.Format8bppIndexed)
                return AiResult.Fail("BAD_FORMAT", "这张图是索引色格式（" + pf.ToString() + "），不支持识别，请另存成 PNG 或 JPG 再试。");
            if (pf == PixelFormat.Format16bppGrayScale || pf == PixelFormat.Format16bppRgb555
                || pf == PixelFormat.Format16bppRgb565 || pf == PixelFormat.Format16bppArgb1555)
                return AiResult.Fail("BAD_FORMAT", "这张图是 16 位色格式（" + pf.ToString() + "），不支持识别，请另存成 PNG 或 JPG 再试。");

            const int maxSide = 1600;
            double k = 1.0;
            if (img.Width > maxSide || img.Height > maxSide)
                k = Math.Min((double)maxSide / img.Width, (double)maxSide / img.Height);
            int w = Math.Max(1, (int)Math.Round(img.Width * k));
            int h = Math.Max(1, (int)Math.Round(img.Height * k));

            try
            {
                using (Bitmap canvas = new Bitmap(w, h, PixelFormat.Format24bppRgb))
                {
                    using (Graphics g = Graphics.FromImage(canvas))
                    {
                        g.Clear(Color.White);
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.DrawImage(img, 0, 0, w, h);
                    }
                    using (MemoryStream ms = new MemoryStream())
                    {
                        ImageCodecInfo jpg = Engine.GetEncoder(ImageFormat.Jpeg);
                        if (jpg != null)
                        {
                            using (EncoderParameters ep = new EncoderParameters(1))
                            {
                                ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 88L);
                                canvas.Save(ms, jpg, ep);
                            }
                        }
                        else
                        {
                            canvas.Save(ms, ImageFormat.Jpeg);
                        }
                        dataUrl = "data:image/jpeg;base64," + Convert.ToBase64String(ms.ToArray());
                    }
                }
            }
            catch (Exception ex)
            {
                return AiResult.Fail("BAD_FORMAT", "图片编码失败：" + ex.Message);
            }
            return AiResult.Good("");
        }

        static string JsonStr(string s)
        {
            if (s == null) s = "";
            StringBuilder sb = new StringBuilder();
            sb.Append('"');
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '"') sb.Append("\\\"");
                else if (c == '\\') sb.Append("\\\\");
                else if (c == '\n') sb.Append("\\n");
                else if (c == '\r') sb.Append("\\r");
                else if (c == '\t') sb.Append("\\t");
                else if (c < ' ') sb.Append("\\u").Append(((int)c).ToString("x4"));
                else sb.Append(c);
            }
            sb.Append('"');
            return sb.ToString();
        }
    }

    class HotkeyDef
    {
        public uint Modifiers;
        public uint Key;
        public string Text;

        public static HotkeyDef Parse(string s)
        {
            if (s == null || s.Trim().Length == 0) return null;
            HotkeyDef h = new HotkeyDef();
            h.Text = s.Trim();
            uint mods = 0;
            uint key = 0;
            string[] parts = s.Split('+');
            foreach (string p0 in parts)
            {
                string p = p0.Trim();
                if (p.Length == 0) continue;
                string u = p.ToUpperInvariant();
                if (u == "CTRL" || u == "CONTROL") { mods |= Native.MOD_CONTROL; }
                else if (u == "ALT") { mods |= Native.MOD_ALT; }
                else if (u == "SHIFT") { mods |= Native.MOD_SHIFT; }
                else if (u == "WIN" || u == "WINDOWS" || u == "META") { mods |= Native.MOD_WIN; }
                else
                {
                    Keys k;
                    if (Enum.TryParse<Keys>(p, true, out k)) { key = (uint)k; }
                    else if (p.Length == 1) { key = (uint)char.ToUpperInvariant(p[0]); }
                }
            }
            if (key == 0) return null;
            h.Modifiers = mods | Native.MOD_NOREPEAT;
            h.Key = key;
            return h;
        }
    }

    // 框选时跟随光标的放大镜：从「弹遮罩之前」抓的桌面位图里取真实像素，
    // 放大后画在自己的小窗上（遮罩窗是半透明分层窗口，画在它身上会被一起压暗）
    class MagnifierForm : Form
    {
        Bitmap desk;
        Point hot;          // 光标在桌面上的绝对坐标
        int cell;
        int zoom;
        Rectangle virt;

        public const int FOOT = 20;   // 底部坐标条高度

        public MagnifierForm(Bitmap deskShot, Rectangle virtualRect, int cellPx, int zoomFactor)
        {
            desk = deskShot;
            virt = virtualRect;
            cell = cellPx;
            zoom = zoomFactor;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            DoubleBuffered = true;
            Size = new Size(cell * zoom, cell * zoom + FOOT);
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE，不抢焦点
                cp.ExStyle |= 0x00000080; // WS_EX_TOOLWINDOW，不进任务栏和 Alt+Tab
                return cp;
            }
        }

        public void SetHot(Point abs)
        {
            hot = abs;
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(Color.FromArgb(26, 26, 26));
            if (desk != null)
            {
                int sx = hot.X - virt.Left - cell / 2;
                int sy = hot.Y - virt.Top - cell / 2;
                if (desk.Width >= cell && desk.Height >= cell)
                {
                    // 贴边时把取样区夹回画面内，放大镜里就不会出现空白
                    sx = Math.Max(0, Math.Min(sx, desk.Width - cell));
                    sy = Math.Max(0, Math.Min(sy, desk.Height - cell));
                    Rectangle src = new Rectangle(sx, sy, cell, cell);
                    Rectangle dst = new Rectangle(0, 0, cell * zoom, cell * zoom);
                    g.InterpolationMode = InterpolationMode.NearestNeighbor;
                    g.PixelOffsetMode = PixelOffsetMode.Half;
                    g.DrawImage(desk, dst, src, GraphicsUnit.Pixel);
                    int cx = dst.Width / 2 - zoom / 2;
                    int cy = dst.Height / 2 - zoom / 2;
                    using (Pen p2 = new Pen(Color.FromArgb(235, 255, 40, 40), 1))
                        g.DrawRectangle(p2, cx, cy, zoom, zoom);
                }
                using (Pen p = new Pen(Color.FromArgb(255, 0, 153, 255), 1.6f))
                    g.DrawRectangle(p, 0, 0, Width - 1, Height - 1);
            }
            using (Font f = new Font("Consolas", 8f))
            using (SolidBrush b = new SolidBrush(Color.FromArgb(210, 210, 210)))
            {
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
                g.DrawString(hot.X + ", " + hot.Y, f, b, 4, cell * zoom + 3);
            }
        }
    }

    // 延时截图：倒计时浮窗（不抢焦点，点一下取消）
    class CountdownForm : Form
    {
        int leftSec;
        System.Windows.Forms.Timer timer;
        public bool Cancelled = true;

        public CountdownForm(int seconds)
        {
            leftSec = Math.Max(1, seconds);
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            BackColor = Color.FromArgb(26, 26, 26);
            DoubleBuffered = true;
            Size = new Size(208, 138);
            Rectangle wa = Screen.FromPoint(Cursor.Position).WorkingArea;
            Location = new Point(wa.Left + (wa.Width - Width) / 2, wa.Top + 90);
            Region old = Region;
            Region = new Region(ToolbarForm.RoundRect(new Rectangle(0, 0, Width, Height), 14));
            if (old != null) old.Dispose();

            timer = new System.Windows.Forms.Timer();
            timer.Interval = 1000;
            timer.Tick += delegate
            {
                leftSec--;
                if (leftSec <= 0)
                {
                    timer.Stop();
                    Cancelled = false;
                    Close();
                    return;
                }
                Invalidate();
            };
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            timer.Start();
            TrayContext.Log("countdown started: " + leftSec + "s at " + Location);
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= Native.WS_EX_NOACTIVATE;
                cp.ExStyle |= Native.WS_EX_TOOLWINDOW;
                return cp;
            }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            Cancelled = true;
            if (timer != null) timer.Stop();
            TrayContext.Log("countdown cancelled by click");
            Close();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(Color.FromArgb(26, 26, 26));
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            string num = leftSec.ToString();
            using (Font f = new Font("Segoe UI", 40f, FontStyle.Bold))
            using (SolidBrush b = new SolidBrush(Color.White))
            {
                SizeF sz = g.MeasureString(num, f);
                g.DrawString(num, f, b, (Width - sz.Width) / 2f, 6);
            }
            using (Font f2 = new Font("Microsoft YaHei", 9.5f))
            using (SolidBrush b2 = new SolidBrush(Color.FromArgb(225, 225, 225)))
            {
                string s = "秒后开始框选";
                SizeF sz2 = g.MeasureString(s, f2);
                g.DrawString(s, f2, b2, (Width - sz2.Width) / 2f, 84);
            }
            using (Font f3 = new Font("Microsoft YaHei", 8f))
            using (SolidBrush b3 = new SolidBrush(Color.FromArgb(150, 150, 150)))
            {
                string s3 = "点这里取消";
                SizeF sz3 = g.MeasureString(s3, f3);
                g.DrawString(s3, f3, b3, (Width - sz3.Width) / 2f, Height - 24);
            }
            using (Pen p = new Pen(Color.FromArgb(60, 255, 255, 255), 1f))
                g.DrawRectangle(p, 0, 0, Width - 1, Height - 1);
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            if (timer != null) timer.Dispose();
            base.OnFormClosed(e);
        }
    }

    class SnipOverlay : Form
    {
        Rectangle vs;
        Point p0;
        Point cur;
        bool dragging;
        bool pressed;
        Rectangle sel;
        Bitmap desk;
        MagnifierForm mag;
        List<Rectangle> wins;          // 悬停时可选中的窗口矩形（本地坐标，按 Z 序从上到下）
        Rectangle hoverWin = Rectangle.Empty;
        bool splitScreens;             // true = 框选限制在起始那块屏幕上，不跨屏
        Rectangle dragScreen;          // 起始屏幕的本地矩形
        const int MAG_CELL = 21;   // 取 21×21 像素
        const int MAG_ZOOM = 6;    // 放大 6 倍
        const int MAG_GAP = 18;
        public bool Cancelled = true;
        public Rectangle Result;

        public SnipOverlay()
            : this(null)
        {
        }

        public SnipOverlay(Bitmap deskShot)
            : this(deskShot, null)
        {
        }

        public SnipOverlay(Bitmap deskShot, List<Rectangle> windows)
            : this(deskShot, windows, false)
        {
        }

        public SnipOverlay(Bitmap deskShot, List<Rectangle> windows, bool splitScreens)
        {
            this.splitScreens = splitScreens;
            desk = deskShot;
            wins = new List<Rectangle>();
            if (windows != null)
            {
                foreach (Rectangle r in windows)
                {
                    Rectangle c = r;
                    c.Offset(-SystemInformation.VirtualScreen.Left, -SystemInformation.VirtualScreen.Top);
                    wins.Add(c);
                }
            }
            vs = SystemInformation.VirtualScreen;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            Location = new Point(vs.Left, vs.Top);
            Size = new Size(vs.Width, vs.Height);
            TopMost = true;
            ShowInTaskbar = false;
            BackColor = Color.Black;
            Opacity = 0.42;
            Cursor = Cursors.Cross;
            DoubleBuffered = true;
            KeyPreview = true;
        }

        void ApplyHole(Rectangle hole)
        {
            if (hole.Width <= 0 || hole.Height <= 0) return;
            Region nr = new Region(new Rectangle(0, 0, vs.Width, vs.Height));
            nr.Exclude(hole);
            Region old = Region;
            Region = nr;
            if (old != null) old.Dispose();
        }

        // 放大镜跟着光标走，并自动躲开屏幕边缘
        void UpdateMagnifier()
        {
            if (desk == null || !dragging) return;
            if (mag == null || mag.IsDisposed)
            {
                mag = new MagnifierForm(desk, vs, MAG_CELL, MAG_ZOOM);
                mag.Show(this);
            }
            if (!mag.Visible) mag.Show(this);
            int w = MAG_CELL * MAG_ZOOM;
            int h = MAG_CELL * MAG_ZOOM + MagnifierForm.FOOT;
            int x = cur.X + MAG_GAP;
            int y = cur.Y + MAG_GAP;
            if (x + w > vs.Width) x = cur.X - MAG_GAP - w;
            if (y + h > vs.Height) y = cur.Y - MAG_GAP - h;
            if (x < 0) x = 0;
            if (y < 0) y = 0;
            mag.Location = new Point(vs.Left + x, vs.Top + y);
            mag.SetHot(new Point(vs.Left + cur.X, vs.Top + cur.Y));
            mag.BringToFront();
        }

        void HideMagnifier()
        {
            if (mag != null && !mag.IsDisposed && mag.Visible) mag.Hide();
        }

        // 根据起点与当前终点重算选区，同步遮罩洞与放大镜
        void RecalcSel()
        {
            Point a = p0;
            Point b = cur;
            if (splitScreens && dragScreen.Width > 0)
            {
                a = ClampToScreen(a);
                b = ClampToScreen(b);
            }
            sel = Rectangle.FromLTRB(
                Math.Min(a.X, b.X), Math.Min(a.Y, b.Y),
                Math.Max(a.X, b.X), Math.Max(a.Y, b.Y));
            ApplyHole(sel);
            UpdateMagnifier();
            Invalidate();
        }

        Point ClampToScreen(Point p)
        {
            int x = Math.Max(dragScreen.Left, Math.Min(dragScreen.Right - 1, p.X));
            int y = Math.Max(dragScreen.Top, Math.Min(dragScreen.Bottom - 1, p.Y));
            return new Point(x, y);
        }

        // 鼠标没按下时：高亮光标下的那个窗口，点一下就能整窗选中
        void UpdateHover()
        {
            Rectangle hit = Rectangle.Empty;
            for (int i = 0; i < wins.Count; i++)
            {
                if (wins[i].Contains(cur)) { hit = wins[i]; break; }
            }
            // 悬停时不能挖洞：挖了洞这块区域就不属于遮罩窗，鼠标会直接穿透到下面的窗口，
            // 既点不中、也拖不了框。所以只画高亮框，选中之后由编辑器显示原图
            ResetHole();
            if (hit == hoverWin) return;
            hoverWin = hit;
            Cursor = hit.Width > 0 ? Cursors.Hand : Cursors.Cross;
            Invalidate();
        }

        void ResetHole()
        {
            Region old = Region;
            Region = new Region(new Rectangle(0, 0, vs.Width, vs.Height));
            if (old != null) old.Dispose();
        }

        // 自测用：给一个本地坐标，返回能命中的窗口矩形
        public Rectangle DebugHover(Point local)
        {
            cur = local;
            UpdateHover();
            return hoverWin;
        }

        // 自测用：模拟从 a 拖到 b，返回最终选区（用来验证"多屏分别框选"是否夹在本屏内）
        public Rectangle DebugDrag(Point a, Point b)
        {
            OnMouseDown(new MouseEventArgs(MouseButtons.Left, 1, a.X, a.Y, 0));
            OnMouseMove(new MouseEventArgs(MouseButtons.Left, 0, (a.X + b.X) / 2, (a.Y + b.Y) / 2, 0));
            OnMouseMove(new MouseEventArgs(MouseButtons.Left, 0, b.X, b.Y, 0));
            Rectangle r = sel;
            dragging = false;
            pressed = false;
            ResetHole();
            return r;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                Cancelled = true;
                Close();
                return;
            }
            if (e.Button != MouseButtons.Left) return;
            p0 = e.Location;
            cur = e.Location;
            pressed = true;
            dragging = false;
            sel = Rectangle.Empty;
            if (splitScreens)
            {
                Rectangle sb = Screen.FromPoint(new Point(vs.Left + p0.X, vs.Top + p0.Y)).Bounds;
                dragScreen = sb;
                dragScreen.Offset(-vs.Left, -vs.Top);
            }
            Invalidate();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            cur = e.Location;
            if (!pressed)
            {
                UpdateHover();
                return;
            }
            // 位移超过 3 像素才算拖框，否则松手时按“整窗选中”处理
            if (!dragging && (Math.Abs(cur.X - p0.X) > 3 || Math.Abs(cur.Y - p0.Y) > 3))
            {
                dragging = true;
                hoverWin = Rectangle.Empty;
            }
            if (dragging) RecalcSel();
        }

        void Finish()
        {
            dragging = false;
            pressed = false;
            HideMagnifier();
            if (sel.Width < 4 || sel.Height < 4)
            {
                Cancelled = true;
            }
            else
            {
                Result = sel;
                Cancelled = false;
            }
            Close();
        }

        void Finish(Rectangle r)
        {
            dragging = false;
            pressed = false;
            HideMagnifier();
            if (r.Width < 4 || r.Height < 4) Cancelled = true;
            else
            {
                Result = r;
                Cancelled = false;
            }
            Close();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            if (!pressed) return;
            if (dragging)
            {
                Finish();
                return;
            }
            // 只点了一下：有窗口就整窗选中，没有就继续等用户拖框
            if (hoverWin.Width > 0) Finish(hoverWin);
            else
            {
                pressed = false;
                Invalidate();
            }
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape)
            {
                Cancelled = true;
                Close();
                return;
            }
            if (dragging)
            {
                // 拖到差不多时手不用抬，方向键把终点挪 1 像素（按住 Shift 挪 10 像素）
                int step = e.Shift ? 10 : 1;
                bool moved = true;
                if (e.KeyCode == Keys.Left) cur.X -= step;
                else if (e.KeyCode == Keys.Right) cur.X += step;
                else if (e.KeyCode == Keys.Up) cur.Y -= step;
                else if (e.KeyCode == Keys.Down) cur.Y += step;
                else moved = false;
                if (moved)
                {
                    cur.X = Math.Max(0, Math.Min(vs.Width - 1, cur.X));
                    cur.Y = Math.Max(0, Math.Min(vs.Height - 1, cur.Y));
                    if (splitScreens && dragScreen.Width > 0) cur = ClampToScreen(cur);
                    RecalcSel();
                    e.Handled = true;
                    return;
                }
                if (e.KeyCode == Keys.Enter)
                {
                    Finish();
                    return;
                }
            }
            base.OnKeyDown(e);
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            if (mag != null && !mag.IsDisposed) mag.Close();
            base.OnFormClosed(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.None;
            if (splitScreens) DrawSeams(e.Graphics);
            if (hoverWin.Width > 0 && !dragging)
            {
                Rectangle hr = new Rectangle(hoverWin.Left - 1, hoverWin.Top - 1, hoverWin.Width + 1, hoverWin.Height + 1);
                using (Pen pen = new Pen(Color.FromArgb(255, 0, 208, 176), 2))
                {
                    e.Graphics.DrawRectangle(pen, hr);
                }
                // 四角加粗，暗背景上也能一眼看出框住的是哪个窗口
                using (Pen cp = new Pen(Color.White, 3f))
                {
                    int L = 18;
                    e.Graphics.DrawLine(cp, hr.Left, hr.Top, hr.Left + L, hr.Top);
                    e.Graphics.DrawLine(cp, hr.Left, hr.Top, hr.Left, hr.Top + L);
                    e.Graphics.DrawLine(cp, hr.Right, hr.Top, hr.Right - L, hr.Top);
                    e.Graphics.DrawLine(cp, hr.Right, hr.Top, hr.Right, hr.Top + L);
                    e.Graphics.DrawLine(cp, hr.Left, hr.Bottom, hr.Left + L, hr.Bottom);
                    e.Graphics.DrawLine(cp, hr.Left, hr.Bottom, hr.Left, hr.Bottom - L);
                    e.Graphics.DrawLine(cp, hr.Right, hr.Bottom, hr.Right - L, hr.Bottom);
                    e.Graphics.DrawLine(cp, hr.Right, hr.Bottom, hr.Right, hr.Bottom - L);
                }
                DrawLabel(e.Graphics, hoverWin, "单击选中窗口　" + hoverWin.Width + " × " + hoverWin.Height, true);
            }
            if (sel.Width <= 0 || sel.Height <= 0) return;
            using (Pen pen = new Pen(Color.FromArgb(255, 0, 153, 255), 2))
            {
                e.Graphics.DrawRectangle(pen, sel.Left - 1, sel.Top - 1, sel.Width + 1, sel.Height + 1);
            }
            DrawLabel(e.Graphics, sel, sel.Width + " × " + sel.Height, false);
        }

        // 多屏分别框选：屏幕接缝处画一条提示线，告诉用户框选不会跨屏
        void DrawSeams(Graphics g)
        {
            foreach (Screen sc in Screen.AllScreens)
            {
                Rectangle b = sc.Bounds;
                b.Offset(-vs.Left, -vs.Top);
                if (b.Right < vs.Width - 2)
                {
                    using (SolidBrush br = new SolidBrush(Color.FromArgb(140, 0, 208, 176)))
                        g.FillRectangle(br, b.Right - 1, b.Top, 3, b.Height);
                }
            }
            using (Font f = new Font("Microsoft YaHei", 8.5f))
            using (SolidBrush bb = new SolidBrush(Color.FromArgb(200, 20, 20, 20)))
            {
                string t = "多屏分别框选：本次框选不跨屏";
                SizeF sz = g.MeasureString(t, f);
                g.FillRectangle(bb, 12, 12, sz.Width + 12, sz.Height + 6);
                g.DrawString(t, f, Brushes.White, 18, 15);
            }
        }

        void DrawLabel(Graphics g, Rectangle r, string t, bool above)
        {
            using (Font f = new Font("Microsoft YaHei", 9f))
            {
                SizeF sz = g.MeasureString(t, f);
                float tx = r.Left;
                float ty = r.Top - sz.Height - 8;
                if (ty < 0) ty = r.Bottom + 8;
                using (SolidBrush b = new SolidBrush(Color.FromArgb(220, 20, 20, 20)))
                {
                    g.FillRectangle(b, tx, ty, sz.Width + 10, sz.Height + 4);
                }
                g.DrawString(t, f, Brushes.White, tx + 5, ty + 2);
            }
        }
    }

    class HotkeyHost : NativeWindow
    {
        public event Action<int> Hotkey;

        public HotkeyHost()
        {
            CreateParams cp = new CreateParams();
            cp.Caption = "SnapPasteHotkeyHost";
            CreateHandle(cp);
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == Native.WM_HOTKEY)
            {
                Action<int> h = Hotkey;
                if (h != null) h(m.WParam.ToInt32());
                return;
            }
            base.WndProc(ref m);
        }
    }

    class DimMaskForm : Form
    {
        public DimMaskForm(Rectangle hole)
        {
            Rectangle vs = SystemInformation.VirtualScreen;
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Location = new Point(vs.Left, vs.Top);
            Size = new Size(vs.Width, vs.Height);
            BackColor = Color.Black;
            Opacity = 0.42;
            TopMost = true;
            Cursor = Cursors.Default;
            Region reg = new Region(new Rectangle(0, 0, vs.Width, vs.Height));
            Rectangle local = new Rectangle(hole.Left - vs.Left, hole.Top - vs.Top, hole.Width, hole.Height);
            reg.Exclude(local);
            Region = reg;
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE，点它不抢焦点
                return cp;
            }
        }
    }

    class HotkeyBox : TextBox
    {
        public HotkeyBox()
        {
            ReadOnly = true;
            Cursor = Cursors.Hand;
            TextAlign = HorizontalAlignment.Center;
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            Keys k = keyData & Keys.KeyCode;
            if (k == Keys.ControlKey || k == Keys.ShiftKey || k == Keys.Menu
                || k == Keys.LWin || k == Keys.RWin || k == Keys.None)
            {
                return true;
            }
            if (k == Keys.Tab) return base.ProcessCmdKey(ref msg, keyData);
            if (k == Keys.Escape) { Parent.Focus(); return true; }

            List<string> parts = new List<string>();
            if ((keyData & Keys.Control) == Keys.Control) parts.Add("Ctrl");
            if ((keyData & Keys.Alt) == Keys.Alt) parts.Add("Alt");
            if ((keyData & Keys.Shift) == Keys.Shift) parts.Add("Shift");
            parts.Add(k.ToString());
            Text = string.Join("+", parts.ToArray());
            return true;
        }
    }

    class SettingsForm : Form
    {
        Config cfg;
        string cfgPath;
        Func<Config, string> onApply;

        TextBox txtFolder;
        TextBox txtPattern;
        ComboBox cboFormat;
        NumericUpDown numQuality;
        HotkeyBox hkShot;
        HotkeyBox hkClip;
        CheckBox chkEditor;
        CheckBox chkCopy;
        CheckBox chkBalloon;
        CheckBox chkSplitScreen;
        CheckBox chkTrimScroll;
        NumericUpDown numScroll;
        TextBox txtAiUrl;
        TextBox txtAiKey;
        TextBox txtAiModel;
        TextBox txtAiTextModel;
        NumericUpDown numAiTimeout;
        CheckBox chkShowKey;
        ComboBox cboAiLang;
        Button btnTest;
        Label lblStatus;

        public SettingsForm(Config cfg, string cfgPath, Func<Config, string> onApply)
        {
            this.cfg = cfg;
            this.cfgPath = cfgPath;
            this.onApply = onApply;

            Text = "截图快存 设置";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;
            ShowInTaskbar = true;
            BackColor = Color.White;
            Font = new Font("Microsoft YaHei", 9f);
            ClientSize = new Size(560, 930);

            BuildUi();
            LoadValues();
        }

        void BuildUi()
        {
            Label title = new Label();
            title.Text = "设置";
            title.Font = new Font("Microsoft YaHei", 15f, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(32, 32, 32);
            title.Location = new Point(18, 12);
            title.AutoSize = true;
            Controls.Add(title);

            GroupBox g1 = MakeGroup("保存位置", 48, 138);
            Controls.Add(g1);
            AddLabel(g1, "保存目录", 16, 30);
            txtFolder = new TextBox();
            txtFolder.Location = new Point(100, 26);
            txtFolder.Size = new Size(330, 25);
            g1.Controls.Add(txtFolder);
            Button btnBrowse = new Button();
            btnBrowse.Text = "浏览…";
            btnBrowse.Location = new Point(438, 25);
            btnBrowse.Size = new Size(56, 26);
            btnBrowse.Click += BrowseFolder;
            g1.Controls.Add(btnBrowse);

            AddLabel(g1, "文件名格式", 16, 64);
            txtPattern = new TextBox();
            txtPattern.Location = new Point(100, 60);
            txtPattern.Size = new Size(200, 25);
            g1.Controls.Add(txtPattern);
            Label tip1 = new Label();
            tip1.Text = "如 截图_yyyyMMdd_HHmmss";
            tip1.ForeColor = Color.Gray;
            tip1.AutoSize = true;
            tip1.Location = new Point(308, 64);
            g1.Controls.Add(tip1);

            AddLabel(g1, "保存格式", 16, 98);
            cboFormat = new ComboBox();
            cboFormat.DropDownStyle = ComboBoxStyle.DropDownList;
            cboFormat.Items.AddRange(new object[] { "png", "jpg" });
            cboFormat.Location = new Point(100, 94);
            cboFormat.Size = new Size(80, 25);
            g1.Controls.Add(cboFormat);
            AddLabel(g1, "jpg 质量", 196, 98);
            numQuality = new NumericUpDown();
            numQuality.Minimum = 1;
            numQuality.Maximum = 100;
            numQuality.Location = new Point(268, 94);
            numQuality.Size = new Size(60, 25);
            g1.Controls.Add(numQuality);

            GroupBox g2 = MakeGroup("快捷键（点一下输入框，直接按想要的组合键）", 196, 128);
            Controls.Add(g2);
            AddLabel(g2, "截     屏", 16, 30);
            hkShot = new HotkeyBox();
            hkShot.Location = new Point(110, 26);
            hkShot.Size = new Size(170, 25);
            g2.Controls.Add(hkShot);
            AddLabel(g2, "剪贴板存文件", 16, 66);
            hkClip = new HotkeyBox();
            hkClip.Location = new Point(110, 62);
            hkClip.Size = new Size(170, 25);
            g2.Controls.Add(hkClip);
            Label tip2 = new Label();
            tip2.Text = "必须含 Ctrl / Alt / Shift / Win 之一；与微信、QQ、钉钉的截图键冲突时会注册失败。";
            tip2.ForeColor = Color.Gray;
            tip2.AutoSize = true;
            tip2.Location = new Point(16, 100);
            g2.Controls.Add(tip2);

            GroupBox g3 = MakeGroup("行为", 334, 230);
            Controls.Add(g3);
            chkEditor = MakeCheck("框选松开后弹出标注工具栏", 16, 26);
            g3.Controls.Add(chkEditor);
            chkCopy = MakeCheck("保存后把图片以文件形式放进剪贴板", 16, 54);
            g3.Controls.Add(chkCopy);
            chkBalloon = MakeCheck("保存成功弹气泡提示", 16, 82);
            g3.Controls.Add(chkBalloon);
            chkSplitScreen = MakeCheck("多屏时每块屏分别框选（不跨屏）", 16, 110);
            g3.Controls.Add(chkSplitScreen);
            chkTrimScroll = MakeCheck("滚动长图自动裁掉纯白边", 16, 138);
            g3.Controls.Add(chkTrimScroll);
            AddLabel(g3, "滚动截图最多", 16, 176);
            numScroll = new NumericUpDown();
            numScroll.Minimum = 2;
            numScroll.Maximum = 40;
            numScroll.Location = new Point(112, 172);
            numScroll.Size = new Size(60, 25);
            g3.Controls.Add(numScroll);
            Label tip4 = new Label();
            tip4.Text = "屏";
            tip4.AutoSize = true;
            tip4.Location = new Point(178, 176);
            g3.Controls.Add(tip4);

            GroupBox g4 = MakeGroup("大模型（截图文字识别 / 翻译）", 574, 212);
            Controls.Add(g4);
            AddLabel(g4, "服务地址", 16, 30);
            txtAiUrl = new TextBox();
            txtAiUrl.Location = new Point(96, 26);
            txtAiUrl.Size = new Size(412, 25);
            g4.Controls.Add(txtAiUrl);

            AddLabel(g4, "接口密钥", 16, 60);
            txtAiKey = new TextBox();
            txtAiKey.Location = new Point(96, 56);
            txtAiKey.Size = new Size(300, 25);
            txtAiKey.UseSystemPasswordChar = true;
            g4.Controls.Add(txtAiKey);
            chkShowKey = MakeCheck("显示", 404, 58);
            chkShowKey.CheckedChanged += delegate { txtAiKey.UseSystemPasswordChar = !chkShowKey.Checked; };
            g4.Controls.Add(chkShowKey);

            AddLabel(g4, "模型名称", 16, 90);
            txtAiModel = new TextBox();
            txtAiModel.Location = new Point(96, 86);
            txtAiModel.Size = new Size(230, 25);
            g4.Controls.Add(txtAiModel);
            Label tipModel = new Label();
            tipModel.Text = "识别用，需支持图片输入";
            tipModel.ForeColor = Color.Gray;
            tipModel.AutoSize = true;
            tipModel.Location = new Point(336, 90);
            g4.Controls.Add(tipModel);

            AddLabel(g4, "文本模型", 16, 120);
            txtAiTextModel = new TextBox();
            txtAiTextModel.Location = new Point(96, 116);
            txtAiTextModel.Size = new Size(230, 25);
            g4.Controls.Add(txtAiTextModel);
            Label tipTextModel = new Label();
            tipTextModel.Text = "翻译用，留空则同上";
            tipTextModel.ForeColor = Color.Gray;
            tipTextModel.AutoSize = true;
            tipTextModel.Location = new Point(336, 120);
            g4.Controls.Add(tipTextModel);

            AddLabel(g4, "默认目标语言", 16, 150);
            cboAiLang = new ComboBox();
            cboAiLang.DropDownStyle = ComboBoxStyle.DropDownList;
            cboAiLang.Items.AddRange(AiClient.Languages);
            cboAiLang.Location = new Point(120, 146);
            cboAiLang.Size = new Size(130, 25);
            g4.Controls.Add(cboAiLang);

            Label lblTmo = new Label();
            lblTmo.Text = "超时";
            lblTmo.AutoSize = true;
            lblTmo.Location = new Point(266, 150);
            g4.Controls.Add(lblTmo);
            numAiTimeout = new NumericUpDown();
            numAiTimeout.Minimum = 5;
            numAiTimeout.Maximum = 600;
            numAiTimeout.Location = new Point(302, 146);
            numAiTimeout.Size = new Size(56, 25);
            g4.Controls.Add(numAiTimeout);
            Label lblSec = new Label();
            lblSec.Text = "秒";
            lblSec.AutoSize = true;
            lblSec.Location = new Point(364, 150);
            g4.Controls.Add(lblSec);

            btnTest = new Button();
            btnTest.Text = "测试连接";
            btnTest.Location = new Point(404, 145);
            btnTest.Size = new Size(104, 27);
            btnTest.Click += delegate { TestAi(); };
            g4.Controls.Add(btnTest);

            Label tipAi = new Label();
            tipAi.Text = "接口兼容 OpenAI：POST {服务地址}/chat/completions（密钥只存本机）";
            tipAi.ForeColor = Color.Gray;
            tipAi.AutoSize = true;
            tipAi.Location = new Point(16, 180);
            g4.Controls.Add(tipAi);

            lblStatus = new Label();
            lblStatus.Location = new Point(20, 792);
            lblStatus.Size = new Size(520, 58);
            lblStatus.ForeColor = Color.FromArgb(0, 130, 80);
            Controls.Add(lblStatus);

            Button btnReset = new Button();
            btnReset.Text = "恢复默认";
            btnReset.Location = new Point(226, 860);
            btnReset.Size = new Size(88, 32);
            btnReset.Click += delegate { ResetDefaults(); };
            Controls.Add(btnReset);

            Button btnClose = new Button();
            btnClose.Text = "关闭";
            btnClose.Location = new Point(330, 860);
            btnClose.Size = new Size(88, 32);
            btnClose.DialogResult = DialogResult.Cancel;
            Controls.Add(btnClose);

            Button btnSave = new Button();
            btnSave.Text = "保存并应用";
            btnSave.Location = new Point(428, 860);
            btnSave.Size = new Size(110, 32);
            btnSave.Click += delegate { SaveAndApply(); };
            Controls.Add(btnSave);

            AcceptButton = btnSave;
            CancelButton = btnClose;
        }

        GroupBox MakeGroup(string text, int top, int height)
        {
            GroupBox g = new GroupBox();
            g.Text = text;
            g.Location = new Point(18, top);
            g.Size = new Size(524, height);
            g.ForeColor = Color.FromArgb(80, 80, 80);
            return g;
        }

        void AddLabel(Control parent, string text, int x, int y)
        {
            Label l = new Label();
            l.Text = text;
            l.AutoSize = true;
            l.Location = new Point(x, y);
            l.ForeColor = Color.FromArgb(60, 60, 60);
            parent.Controls.Add(l);
        }

        CheckBox MakeCheck(string text, int x, int y)
        {
            CheckBox c = new CheckBox();
            c.Text = text;
            c.AutoSize = true;
            c.Location = new Point(x, y);
            c.ForeColor = Color.FromArgb(60, 60, 60);
            return c;
        }

        void LoadValues()
        {
            txtFolder.Text = cfg.saveFolder == null ? "" : cfg.saveFolder;
            txtPattern.Text = cfg.fileNamePattern;
            cboFormat.SelectedItem = cfg.IsJpeg() ? "jpg" : "png";
            if (cboFormat.SelectedIndex < 0) cboFormat.SelectedIndex = 0;
            numQuality.Value = Math.Max(1, Math.Min(100, cfg.jpegQuality));
            hkShot.Text = cfg.hotkeyScreenshot;
            hkClip.Text = cfg.hotkeySaveClipboard;
            chkEditor.Checked = cfg.showEditor;
            chkCopy.Checked = cfg.copyFileToClipboard;
            chkBalloon.Checked = cfg.showBalloon;
            chkSplitScreen.Checked = cfg.splitMonitorSelect;
            chkTrimScroll.Checked = cfg.trimScroll;
            numScroll.Value = Math.Max(2, Math.Min(40, cfg.scrollFrames));
            txtAiUrl.Text = cfg.aiBaseUrl == null ? "" : cfg.aiBaseUrl;
            txtAiKey.Text = cfg.aiApiKey == null ? "" : cfg.aiApiKey;
            txtAiModel.Text = cfg.aiModel == null ? "" : cfg.aiModel;
            txtAiTextModel.Text = cfg.aiTextModel == null ? "" : cfg.aiTextModel;
            numAiTimeout.Value = Math.Max(5, Math.Min(600, cfg.aiTimeoutSec));
            cboAiLang.SelectedIndex = LangIndex(cfg.aiTargetLang);
            ShowStatus("当前生效：截屏 " + cfg.hotkeyScreenshot + "　存文件 " + cfg.hotkeySaveClipboard
                + "\r\n保存到：" + cfg.ResolveSaveFolder()
                + "\r\n大模型：" + (cfg.AiConfigured()
                    ? "已配置 " + cfg.aiModel
                      + (cfg.aiTextModel != null && cfg.aiTextModel.Trim().Length > 0 ? "（翻译用 " + cfg.aiTextModel.Trim() + "）" : "")
                      + "，超时 " + cfg.aiTimeoutSec + " 秒"
                    : "未配置（识别/翻译不可用）"),
                Color.FromArgb(90, 90, 90));
        }

        int LangIndex(string lang)
        {
            for (int i = 0; i < AiClient.Languages.Length; i++)
                if (string.Compare(AiClient.Languages[i], lang, true) == 0) return i;
            return 0;
        }

        Config CollectAi()
        {
            Config c = new Config();
            c.aiBaseUrl = txtAiUrl.Text.Trim();
            c.aiApiKey = txtAiKey.Text.Trim();
            c.aiModel = txtAiModel.Text.Trim();
            c.aiTextModel = txtAiTextModel.Text.Trim();
            c.aiTimeoutSec = (int)numAiTimeout.Value;
            c.aiTargetLang = (cboAiLang.SelectedItem as string) == null ? "中文" : (cboAiLang.SelectedItem as string);
            return c;
        }

        void TestAi()
        {
            Config probe = CollectAi();
            AiResult chk = AiClient.CheckConfig(probe);
            if (!chk.Ok)
            {
                ShowStatus("测试失败：[" + chk.Code + "] " + chk.Message, Color.FromArgb(200, 40, 40));
                return;
            }
            btnTest.Enabled = false;
            ShowStatus("正在连接大模型（最多等 30 秒）…", Color.FromArgb(90, 90, 90));
            Thread t = new Thread(delegate()
            {
                AiResult r = AiClient.Ping(probe);
                try
                {
                    BeginInvoke(new Action(delegate
                    {
                        if (IsDisposed) return;
                        btnTest.Enabled = true;
                        if (r.Ok)
                            ShowStatus("连接正常，模型回复：" + r.Text, Color.FromArgb(0, 130, 80));
                        else
                            ShowStatus("测试失败：[" + r.Code + "] " + r.Message, Color.FromArgb(200, 40, 40));
                    }));
                }
                catch { }
            });
            t.IsBackground = true;
            t.Start();
        }

        void ShowStatus(string text, Color color)
        {
            lblStatus.Text = text;
            lblStatus.ForeColor = color;
        }

        void BrowseFolder(object sender, EventArgs e)
        {
            using (FolderBrowserDialog d = new FolderBrowserDialog())
            {
                d.Description = "选择截图保存目录";
                d.ShowNewFolderButton = true;
                string cur = txtFolder.Text.Trim();
                if (cur.Length > 0)
                {
                    try { d.SelectedPath = Environment.ExpandEnvironmentVariables(cur); }
                    catch { }
                }
                if (d.ShowDialog(this) == DialogResult.OK) txtFolder.Text = d.SelectedPath;
            }
        }

        void ResetDefaults()
        {
            Config def = new Config();
            txtFolder.Text = "";
            txtPattern.Text = def.fileNamePattern;
            cboFormat.SelectedItem = "png";
            numQuality.Value = def.jpegQuality;
            hkShot.Text = def.hotkeyScreenshot;
            hkClip.Text = def.hotkeySaveClipboard;
            chkEditor.Checked = true;
            chkCopy.Checked = true;
            chkBalloon.Checked = true;
            chkSplitScreen.Checked = false;
            chkTrimScroll.Checked = true;
            numScroll.Value = def.scrollFrames;
            txtAiUrl.Text = "";
            txtAiKey.Text = "";
            txtAiModel.Text = "";
            txtAiTextModel.Text = "";
            numAiTimeout.Value = def.aiTimeoutSec;
            cboAiLang.SelectedIndex = 0;
            ShowStatus("已填入默认值，点“保存并应用”后生效。", Color.FromArgb(200, 120, 0));
        }

        void SaveAndApply()
        {
            string s1 = hkShot.Text.Trim();
            string s2 = hkClip.Text.Trim();
            if (HotkeyDef.Parse(s1) == null)
            {
                ShowStatus("保存失败：截屏快捷键格式不对。请点输入框后直接按组合键。", Color.FromArgb(200, 40, 40));
                return;
            }
            if (HotkeyDef.Parse(s2) == null)
            {
                ShowStatus("保存失败：剪贴板快捷键格式不对。请点输入框后直接按组合键。", Color.FromArgb(200, 40, 40));
                return;
            }
            if (s1.ToUpperInvariant() == s2.ToUpperInvariant())
            {
                ShowStatus("保存失败：两个快捷键不能相同。", Color.FromArgb(200, 40, 40));
                return;
            }
            if (txtPattern.Text.Trim().Length == 0)
            {
                ShowStatus("保存失败：文件名格式不能为空。", Color.FromArgb(200, 40, 40));
                return;
            }

            // 大模型配置校验：要么整组留空（不用识别/翻译），要么三项都填且地址合法
            string aiUrl = txtAiUrl.Text.Trim();
            string aiKey = txtAiKey.Text.Trim();
            string aiModel = txtAiModel.Text.Trim();
            string aiTextModel = txtAiTextModel.Text.Trim();
            if (aiUrl.Length > 0 || aiKey.Length > 0 || aiModel.Length > 0)
            {
                if (aiUrl.Length == 0)
                {
                    ShowStatus("保存失败：填了大模型信息，但“服务地址”是空的。", Color.FromArgb(200, 40, 40));
                    return;
                }
                if (aiKey.Length == 0)
                {
                    ShowStatus("保存失败：填了大模型信息，但“接口密钥”是空的。", Color.FromArgb(200, 40, 40));
                    return;
                }
                if (aiModel.Length == 0)
                {
                    ShowStatus("保存失败：填了大模型信息，但“模型名称”是空的。", Color.FromArgb(200, 40, 40));
                    return;
                }
                Uri au;
                if (!Uri.TryCreate(aiUrl, UriKind.Absolute, out au) || (au.Scheme != "http" && au.Scheme != "https"))
                {
                    ShowStatus("保存失败：服务地址不是合法网址，要以 http:// 或 https:// 开头。", Color.FromArgb(200, 40, 40));
                    return;
                }
            }
            string aiLang = cboAiLang.SelectedItem as string;
            if (!AiClient.IsValidLanguage(aiLang))
            {
                ShowStatus("保存失败：默认目标语言无效，请在下拉框里重新选择。", Color.FromArgb(200, 40, 40));
                return;
            }

            Config c = new Config();
            c.saveFolder = txtFolder.Text.Trim();
            c.fileNamePattern = txtPattern.Text.Trim();
            c.format = (cboFormat.SelectedItem as string) == "jpg" ? "jpg" : "png";
            c.jpegQuality = (int)numQuality.Value;
            c.hotkeyScreenshot = s1;
            c.hotkeySaveClipboard = s2;
            c.showEditor = chkEditor.Checked;
            c.copyFileToClipboard = chkCopy.Checked;
            c.showBalloon = chkBalloon.Checked;
            c.scrollFrames = (int)numScroll.Value;
            c.splitMonitorSelect = chkSplitScreen.Checked;
            c.trimScroll = chkTrimScroll.Checked;
            c.aiBaseUrl = aiUrl;
            c.aiApiKey = aiKey;
            c.aiModel = aiModel;
            c.aiTextModel = aiTextModel;
            c.aiTimeoutSec = (int)numAiTimeout.Value;
            c.aiTargetLang = aiLang;

            try
            {
                c.Save(cfgPath);
            }
            catch (Exception ex)
            {
                ShowStatus("保存失败：写入配置文件出错 —— " + ex.Message, Color.FromArgb(200, 40, 40));
                return;
            }

            string res = onApply != null ? onApply(c) : "已保存并生效";
            cfg = c;
            if (res.StartsWith("!"))
            {
                ShowStatus("配置已保存，但" + res.Substring(1), Color.FromArgb(200, 120, 0));
            }
            else
            {
                ShowStatus("配置已保存并生效。\r\n截屏 " + c.hotkeyScreenshot + "　存文件 " + c.hotkeySaveClipboard
                    + "　保存到：" + c.ResolveSaveFolder()
                    + "\r\n大模型：" + (c.AiConfigured()
                        ? "已配置 " + c.aiModel
                          + (c.aiTextModel != null && c.aiTextModel.Trim().Length > 0 ? "（翻译用 " + c.aiTextModel.Trim() + "）" : "")
                          + "，超时 " + c.aiTimeoutSec + " 秒"
                        : "未配置")
                    + "，目标语言 " + c.aiTargetLang, Color.FromArgb(0, 130, 80));
            }
        }

        // 自测入口：绕开鼠标点击，直接往控件里填值并调用“保存并应用”，
        // 用来验证校验逻辑与落盘结果（正式使用时不走这里）。
        public void SelfTestApply(string url, string key, string model, string lang)
        {
            SelfTestApply(url, key, model, "", 0, lang);
        }

        public void SelfTestApply(string url, string key, string model, string textModel, int timeoutSec, string lang)
        {
            txtAiUrl.Text = url;
            txtAiKey.Text = key;
            txtAiModel.Text = model;
            txtAiTextModel.Text = textModel;
            if (timeoutSec > 0) numAiTimeout.Value = Math.Max(5, Math.Min(600, timeoutSec));
            cboAiLang.SelectedIndex = LangIndex(lang);
            SaveAndApply();
            TrayContext.Log("settings-selftest status=" + lblStatus.Text.Replace("\r\n", " | "));
        }
    }

    class TextAnno
    {
        public string Text;
        public Point Pos;
        public Color Color;
        public float FontPt;
        public SizeF Size;

        public TextAnno Clone()
        {
            TextAnno c = new TextAnno();
            c.Text = Text; c.Pos = Pos; c.Color = Color; c.FontPt = FontPt; c.Size = Size;
            return c;
        }

        public Rectangle Bounds
        {
            get
            {
                int w = Math.Max(14, (int)Math.Ceiling(Size.Width) + 6);
                int h = Math.Max(14, (int)Math.Ceiling(Size.Height) + 6);
                return new Rectangle(Pos.X, Pos.Y, w, h);
            }
        }
    }

    // 可再次编辑的框线标注（矩形 / 椭圆 / 箭头）：不烧进位图，选中后可改颜色、改线宽、删除
    class ShapeAnno
    {
        public Tool Kind;
        public Point A;
        public Point B;
        public Color Color = Color.FromArgb(255, 59, 48);
        public int Width = 4;

        public ShapeAnno Clone()
        {
            ShapeAnno c = new ShapeAnno();
            c.Kind = Kind; c.A = A; c.B = B; c.Color = Color; c.Width = Width;
            return c;
        }

        public Rectangle Rect { get { return Rectangle.FromLTRB(Math.Min(A.X, B.X), Math.Min(A.Y, B.Y), Math.Max(A.X, B.X), Math.Max(A.Y, B.Y)); } }

        public Rectangle Bounds
        {
            get
            {
                Rectangle r = Rect;
                int pad = Width + 8;
                return Rectangle.FromLTRB(r.Left - pad, r.Top - pad, r.Right + pad, r.Bottom + pad);
            }
        }

        // 命中：靠近线条（容差按线宽放宽）；很小的框内部也算命中，方便点中
        public bool Hit(Point p, int tol)
        {
            int t = Math.Max(tol, Width + 4);
            Rectangle r = Rect;
            if (!Bounds.Contains(p)) return false;
            if (Kind == Tool.Arrow)
            {
                return DistToSeg(p, A, B) <= t;
            }
            if (r.Width > 44 && r.Height > 44)
            {
                if (Math.Abs(p.X - r.Left) <= t || Math.Abs(p.X - r.Right) <= t
                    || Math.Abs(p.Y - r.Top) <= t || Math.Abs(p.Y - r.Bottom) <= t) return true;
                if (Kind == Tool.Ellipse)
                {
                    // 椭圆弧线：用归一化半径判断是否贴近轮廓
                    double cx = r.Left + r.Width / 2.0, cy = r.Top + r.Height / 2.0;
                    double rx = Math.Max(1, r.Width / 2.0), ry = Math.Max(1, r.Height / 2.0);
                    double dx = (p.X - cx) / rx, dy = (p.Y - cy) / ry;
                    double d = Math.Sqrt(dx * dx + dy * dy);
                    double margin = t / Math.Min(rx, ry);
                    return Math.Abs(d - 1.0) <= margin;
                }
                return false;
            }
            return true;
        }

        static double DistToSeg(Point p, Point a, Point b)
        {
            double dx = b.X - a.X, dy = b.Y - a.Y;
            double len2 = dx * dx + dy * dy;
            if (len2 < 0.001) return Math.Sqrt((p.X - a.X) * (double)(p.X - a.X) + (p.Y - a.Y) * (double)(p.Y - a.Y));
            double u = ((p.X - a.X) * dx + (p.Y - a.Y) * dy) / len2;
            if (u < 0) u = 0;
            if (u > 1) u = 1;
            double x = a.X + u * dx, y = a.Y + u * dy;
            return Math.Sqrt((p.X - x) * (p.X - x) + (p.Y - y) * (p.Y - y));
        }
    }

    class UndoState
    {
        public Bitmap Img;
        public List<TextAnno> Texts;
        public List<ShapeAnno> Shapes;
    }

    class ScrollHintForm : Form
    {
        Label lbl;

        public ScrollHintForm(Rectangle region)
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            TopMost = true;
            BackColor = Color.FromArgb(32, 32, 32);
            Size = new Size(360, 52);

            Rectangle vs = SystemInformation.VirtualScreen;
            int x = region.Left;
            int y = region.Bottom + 8;
            if (y + Height > vs.Bottom) y = region.Top - Height - 8;
            if (y < vs.Top + 4) y = vs.Bottom - Height - 8;
            if (x + Width > vs.Right) x = vs.Right - Width - 8;
            if (x < vs.Left + 4) x = vs.Left + 4;
            Location = new Point(x, y);

            lbl = new Label();
            lbl.AutoSize = false;
            lbl.Dock = DockStyle.Fill;
            lbl.TextAlign = ContentAlignment.MiddleCenter;
            lbl.ForeColor = Color.White;
            lbl.Font = new Font("Microsoft YaHei", 9f);
            lbl.Text = "用鼠标滚轮滚动选区里的页面，自动拼接\r\n停止滚动约 1.5 秒自动完成";
            Controls.Add(lbl);
        }

        public void SetProgress(int frames, int height)
        {
            lbl.Text = "正在采集…已拼 " + frames + " 屏 / 共 " + height + " 像素\r\n停止滚动约 1.5 秒自动完成";
            lbl.Refresh();
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE：不抢页面焦点，滚轮照样给下面的窗口
                return cp;
            }
        }
    }

    // 滚动截图拼完后的确认窗：预览长图，自己决定确认 / 继续滚 / 重来 / 放弃
    class ScrollConfirmForm : Form
    {
        public int Choice = 3;   // 0 确认拼接  1 继续滚动  2 重新开始  3 放弃

        public ScrollConfirmForm(Bitmap img, int frames, string note)
        {
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;
            BackColor = Color.FromArgb(32, 32, 32);
            ForeColor = Color.White;
            Text = "滚动截图 · 确认拼接";
            ClientSize = new Size(680, 600);
            Font = new Font("Microsoft YaHei", 9f);

            Panel pv = new Panel();
            pv.Location = new Point(20, 16);
            pv.Size = new Size(640, 440);
            pv.BackColor = Color.FromArgb(22, 22, 22);
            pv.BorderStyle = BorderStyle.FixedSingle;
            Controls.Add(pv);

            PictureBox pic = new PictureBox();
            pic.Dock = DockStyle.Fill;
            pic.SizeMode = PictureBoxSizeMode.Zoom;
            pic.BackColor = Color.FromArgb(22, 22, 22);
            pic.Image = Scale(img, 632, 432);
            pv.Controls.Add(pic);

            Label info = new Label();
            info.AutoSize = false;
            info.Location = new Point(20, 466);
            info.Size = new Size(640, 44);
            info.ForeColor = Color.FromArgb(205, 205, 205);
            info.Text = "已拼 " + frames + " 屏，长图 " + img.Width + " × " + img.Height + " 像素\r\n"
                + (note == null || note.Length == 0 ? "滚够了就点「确认拼接」进编辑器；不够就「继续滚动」接着拍" : note);
            Controls.Add(info);

            int bw = 132, gap = 10, by = 520;
            int x = 20;
            AddButton("确认拼接", x, by, bw, Color.FromArgb(0, 150, 110), delegate { Choice = 0; Close(); });
            x += bw + gap;
            AddButton("继续滚动", x, by, bw, Color.FromArgb(58, 58, 58), delegate { Choice = 1; Close(); });
            x += bw + gap;
            AddButton("重新开始", x, by, bw, Color.FromArgb(58, 58, 58), delegate { Choice = 2; Close(); });
            x += bw + gap;
            AddButton("放弃", x, by, 100, Color.FromArgb(58, 58, 58), delegate { Choice = 3; Close(); });
        }

        void AddButton(string txt, int x, int y, int w, Color bg, EventHandler onClick)
        {
            Button b = new Button();
            b.Text = txt;
            b.Location = new Point(x, y);
            b.Size = new Size(w, 40);
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 0;
            b.BackColor = bg;
            b.ForeColor = Color.White;
            b.Font = new Font("Microsoft YaHei", 10f);
            b.Cursor = Cursors.Hand;
            b.Click += onClick;
            Controls.Add(b);
        }

        static Bitmap Scale(Bitmap src, int maxW, int maxH)
        {
            double s = Math.Min((double)maxW / src.Width, (double)maxH / src.Height);
            if (s > 1) s = 1;
            int w = Math.Max(1, (int)(src.Width * s));
            int h = Math.Max(1, (int)(src.Height * s));
            Bitmap dst = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(dst))
            {
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.DrawImage(src, new Rectangle(0, 0, w, h));
            }
            return dst;
        }
    }

    class CanvasBox : Control
    {
        public Bitmap Image;
        public Tool Tool = Tool.None;
        public Color Ink = Color.FromArgb(255, 59, 48);
        public int InkWidth = 4;
        public float TextPt = 22f;     // 文字字号（磅），工具栏可选

        List<UndoState> undo = new List<UndoState>();
        const int MaxUndo = 20;
        List<TextAnno> texts = new List<TextAnno>();
        List<ShapeAnno> shapes = new List<ShapeAnno>();
        ShapeAnno selected;      // 选中的框线标注：可改颜色、改线宽、Delete 删除
        TextAnno selectedText;   // 选中的文字：点色块可以改字色

        Point p0, p1;
        bool drawing;
        TextBox editor;
        TextAnno dragging;
        Point dragStart, dragOrigin;

        ShapeAnno movingShape;        // 正在整体拖动的框线
        Point moveStart, moveOrigA, moveOrigB;
        bool movePushed;              // 真的动了才留撤销点，点一下只选中不占撤销栈

        static ShapeAnno clipShape;   // 标注剪贴板：程序内共用，可以粘到别的截图里
        static TextAnno clipText;
        int pasteStep;                // 连续粘贴时错开一点，不会叠在一起

        Bitmap hlLayer;          // 高亮笔的半透明图层：拖动时画在这上面，松手才合进主图
        int nextNumber = 1;      // 序号标记的下一个编号
        Point pickPt;            // 取色器当前光标位置
        bool pickCopied;         // 取色器：刚复制过色值，提示里换成“已复制”
        string pickCopiedText = "";

        public CanvasBox(Bitmap img)
        {
            Image = img;
            DoubleBuffered = true;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint
                | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Size = img.Size;
            Cursor = Cursors.Cross;
        }

        public bool CanUndo { get { return undo.Count > 0; } }

        public int TextCount { get { return texts.Count; } }

        public void PushUndo()
        {
            UndoState st = new UndoState();
            st.Img = new Bitmap(Image);
            st.Texts = new List<TextAnno>();
            foreach (TextAnno t in texts) st.Texts.Add(t.Clone());
            st.Shapes = new List<ShapeAnno>();
            foreach (ShapeAnno s in shapes) st.Shapes.Add(s.Clone());
            undo.Add(st);
            if (undo.Count > MaxUndo)
            {
                undo[0].Img.Dispose();
                undo.RemoveAt(0);
            }
        }

        public void Undo()
        {
            if (undo.Count == 0) return;
            DropStroke();
            UndoState last = undo[undo.Count - 1];
            undo.RemoveAt(undo.Count - 1);
            Bitmap old = Image;
            Image = last.Img;
            if (old != null) old.Dispose();
            texts = last.Texts;
            shapes = last.Shapes;
            dragging = null;
            selected = null;
            selectedText = null;
            Invalidate();
        }

        public void ClearUndo()
        {
            foreach (UndoState st in undo) st.Img.Dispose();
            undo.Clear();
        }

        public void SetImage(Bitmap img)
        {
            ClearUndo();
            DropStroke();
            texts.Clear();
            shapes.Clear();
            dragging = null;
            selected = null;
            selectedText = null;
            nextNumber = 1;
            Bitmap old = Image;
            Image = img;
            if (old != null) old.Dispose();
            Size = img.Size;
            Invalidate();
        }

        float FontPt { get { return TextPt > 0 ? TextPt : 12f + InkWidth * 2f; } }

        static void DrawAnno(Graphics g, TextAnno t)
        {
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            using (Font f = new Font("Microsoft YaHei", t.FontPt))
            using (SolidBrush br = new SolidBrush(t.Color))
            {
                g.DrawString(t.Text, f, br, t.Pos.X + 2, t.Pos.Y + 2);
            }
        }

        TextAnno HitText(Point p)
        {
            for (int i = texts.Count - 1; i >= 0; i--)
            {
                if (texts[i].Bounds.Contains(p)) return texts[i];
            }
            return null;
        }

        public Bitmap Render()
        {
            Bitmap outp = new Bitmap(Image.Width, Image.Height, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(outp))
            {
                g.DrawImageUnscaled(Image, 0, 0);
                if (hlLayer != null) g.DrawImageUnscaled(hlLayer, 0, 0);
                foreach (ShapeAnno s in shapes) DrawShape(g, s.Kind, s.A, s.B, s.Color, s.Width);
                foreach (TextAnno t in texts) DrawAnno(g, t);
            }
            return outp;
        }

        void DrawSelection(Graphics g)
        {
            Rectangle b = selected.Bounds;
            using (Pen p = new Pen(Color.FromArgb(0, 153, 255), 1))
            {
                p.DashStyle = DashStyle.Dash;
                g.DrawRectangle(p, b);
            }
            using (SolidBrush hb = new SolidBrush(Color.White))
            using (Pen hp = new Pen(Color.FromArgb(0, 153, 255), 1))
            {
                foreach (Point c in new Point[] {
                    new Point(b.Left, b.Top), new Point(b.Right, b.Top),
                    new Point(b.Left, b.Bottom), new Point(b.Right, b.Bottom) })
                {
                    g.FillRectangle(hb, c.X - 3, c.Y - 3, 6, 6);
                    g.DrawRectangle(hp, c.X - 3, c.Y - 3, 6, 6);
                }
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (Image == null) return;
            e.Graphics.InterpolationMode = InterpolationMode.NearestNeighbor;
            e.Graphics.PixelOffsetMode = PixelOffsetMode.Half;
            e.Graphics.DrawImageUnscaled(Image, 0, 0);
            if (hlLayer != null) e.Graphics.DrawImageUnscaled(hlLayer, 0, 0);
            foreach (ShapeAnno s in shapes) DrawShape(e.Graphics, s.Kind, s.A, s.B, s.Color, s.Width);
            foreach (TextAnno t in texts) DrawAnno(e.Graphics, t);
            if (selected != null && !drawing) DrawSelection(e.Graphics);
            if (dragging != null)
            {
                Rectangle r = dragging.Bounds;
                using (Pen p = new Pen(Color.FromArgb(0, 153, 255), 1))
                {
                    p.DashStyle = DashStyle.Dash;
                    e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    e.Graphics.DrawRectangle(p, r);
                }
            }
            if (drawing && (Tool == Tool.Rect || Tool == Tool.Ellipse || Tool == Tool.Arrow))
            {
                DrawShape(e.Graphics, Tool, p0, p1, Ink, InkWidth);
            }
            using (Pen border = new Pen(Color.FromArgb(90, 0, 0, 0)))
            {
                e.Graphics.DrawRectangle(border, 0, 0, Width - 1, Height - 1);
            }
            if (Tool == Tool.Picker) DrawPickerHud(e.Graphics);
        }

        // 取色器的跟随提示：色块 + HEX + RGB
        public void DrawPickerHud(Graphics g)
        {
            if (Image == null) return;
            int x = Math.Max(0, Math.Min(pickPt.X, Image.Width - 1));
            int y = Math.Max(0, Math.Min(pickPt.Y, Image.Height - 1));
            Color c = Image.GetPixel(x, y);
            string hex = "#" + c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2");

            const int W = 214;
            const int H = 58;
            int hx = pickPt.X + 18;
            int hy = pickPt.Y + 18;
            if (hx + W > Width) hx = pickPt.X - 18 - W;
            if (hy + H > Height) hy = pickPt.Y - 18 - H;
            if (hx < 0) hx = 0;
            if (hy < 0) hy = 0;

            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (GraphicsPath path = ToolbarForm.RoundRect(new Rectangle(hx, hy, W, H), 7))
            using (SolidBrush bg = new SolidBrush(Color.FromArgb(238, 28, 28, 28)))
            {
                g.FillPath(bg, path);
                using (Pen p = new Pen(Color.FromArgb(70, 255, 255, 255), 1f)) g.DrawPath(p, path);
            }
            Rectangle sw = new Rectangle(hx + 10, hy + 12, 32, 32);
            using (SolidBrush sb = new SolidBrush(c)) g.FillRectangle(sb, sw);
            using (Pen sp = new Pen(Color.FromArgb(160, 255, 255, 255), 1f)) g.DrawRectangle(sp, sw);

            using (Font fh = new Font("Consolas", 11f, FontStyle.Bold))
            using (Font fr = new Font("Microsoft YaHei", 7.6f))
            using (SolidBrush bb = new SolidBrush(Color.White))
            {
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
                g.DrawString(hex, fh, bb, hx + 50, hy + 8);
                if (pickCopied)
                    g.DrawString("已复制 " + pickCopiedText, fr, new SolidBrush(Color.FromArgb(0, 214, 143)), hx + 50, hy + 33);
                else
                    g.DrawString("左键复制 HEX　右键复制 RGB", fr, new SolidBrush(Color.FromArgb(185, 185, 185)), hx + 50, hy + 33);
            }
        }

        static Rectangle RectFrom(Point a, Point b)
        {
            return Rectangle.FromLTRB(Math.Min(a.X, b.X), Math.Min(a.Y, b.Y),
                Math.Max(a.X, b.X), Math.Max(a.Y, b.Y));
        }

        static void DrawArrow(Graphics g, Pen pen, Point a, Point b, int w)
        {
            g.DrawLine(pen, a, b);
            double ang = Math.Atan2(b.Y - a.Y, b.X - a.X);
            double len = 9 + w * 2.4;
            double spread = 0.42;
            PointF q1 = new PointF((float)(b.X - len * Math.Cos(ang - spread)), (float)(b.Y - len * Math.Sin(ang - spread)));
            PointF q2 = new PointF((float)(b.X - len * Math.Cos(ang + spread)), (float)(b.Y - len * Math.Sin(ang + spread)));
            using (SolidBrush br = new SolidBrush(pen.Color))
            {
                g.FillPolygon(br, new PointF[] { new PointF(b.X, b.Y), q1, q2 });
            }
        }

        static void DrawShape(Graphics g, Tool t, Point a, Point b, Color c, int w)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (Pen pen = new Pen(c, w))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                Rectangle r = RectFrom(a, b);
                if (r.Width < 1) r.Width = 1;
                if (r.Height < 1) r.Height = 1;
                if (t == Tool.Rect) g.DrawRectangle(pen, r);
                else if (t == Tool.Ellipse) g.DrawEllipse(pen, r);
                else if (t == Tool.Arrow) DrawArrow(g, pen, a, b, w);
            }
        }

        Color AverageColor(int x0, int y0, int w, int h)
        {
            long sr = 0, sg = 0, sb = 0;
            int n = 0;
            for (int y = y0; y < y0 + h; y += 2)
            {
                for (int x = x0; x < x0 + w; x += 2)
                {
                    Color c = Image.GetPixel(x, y);
                    sr += c.R; sg += c.G; sb += c.B; n++;
                }
            }
            if (n == 0) return Color.Gray;
            return Color.FromArgb((int)(sr / n), (int)(sg / n), (int)(sb / n));
        }

        void PixelateAt(Point p)
        {
            int radius = 12 + InkWidth * 3;
            int block = 8;
            int x0 = Math.Max(0, ((p.X - radius) / block) * block);
            int y0 = Math.Max(0, ((p.Y - radius) / block) * block);
            int x1 = Math.Min(Image.Width, p.X + radius);
            int y1 = Math.Min(Image.Height, p.Y + radius);
            if (x1 <= x0 || y1 <= y0) return;
            using (Graphics g = Graphics.FromImage(Image))
            using (SolidBrush br = new SolidBrush(Color.Black))
            {
                for (int y = y0; y < y1; y += block)
                {
                    for (int x = x0; x < x1; x += block)
                    {
                        int bw = Math.Min(block, Image.Width - x);
                        int bh = Math.Min(block, Image.Height - y);
                        br.Color = AverageColor(x, y, bw, bh);
                        g.FillRectangle(br, x, y, bw, bh);
                    }
                }
            }
        }

        public void SetPickPoint(Point p) { pickPt = p; Invalidate(); }

        public void PreparePicker()
        {
            if (Image == null) return;
            pickPt = new Point(Image.Width / 2, Image.Height / 2);
            pickCopied = false;
            Cursor = Cursors.Cross;
            Invalidate();
        }

        // ---- 高亮笔：半透明图层，松手才合进主图 ----

        void StrokeHighlight(Point a, Point b)
        {
            if (hlLayer == null) return;
            int w = Math.Max(10, InkWidth * 4);
            using (Graphics g = Graphics.FromImage(hlLayer))
            using (Pen pen = new Pen(Color.FromArgb(105, Ink.R, Ink.G, Ink.B), w))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                if (a == b) g.DrawLine(pen, a.X, a.Y, a.X + 1, a.Y);
                else g.DrawLine(pen, a, b);
            }
        }

        void CommitStroke()
        {
            if (hlLayer == null) return;
            using (Graphics g = Graphics.FromImage(Image))
            {
                g.DrawImageUnscaled(hlLayer, 0, 0);
            }
            DropStroke();
        }

        void DropStroke()
        {
            if (hlLayer == null) return;
            hlLayer.Dispose();
            hlLayer = null;
        }

        // ---- 序号标记：点一下落一个带编号的圆点，编号自动递增 ----

        void PlaceNumber(Point p)
        {
            if (Image == null) return;
            if (p.X < 0 || p.Y < 0 || p.X >= Image.Width || p.Y >= Image.Height) return;
            PushUndo();
            int radius = 11 + InkWidth * 2;
            int n = nextNumber;
            using (Graphics g = Graphics.FromImage(Image))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (SolidBrush b = new SolidBrush(Ink))
                    g.FillEllipse(b, p.X - radius, p.Y - radius, radius * 2, radius * 2);
                using (Pen wp = new Pen(Color.FromArgb(235, 255, 255, 255), 1.6f))
                    g.DrawEllipse(wp, p.X - radius, p.Y - radius, radius * 2, radius * 2);
                string s = n.ToString();
                using (Font f = new Font("Arial", radius * 0.95f, FontStyle.Bold))
                using (SolidBrush tb = new SolidBrush(Color.White))
                {
                    SizeF sz = g.MeasureString(s, f);
                    g.DrawString(s, f, tb, p.X - sz.Width / 2f, p.Y - sz.Height / 2f);
                }
            }
            nextNumber = n + 1;
            TrayContext.Log("number placed: " + n + " at " + p);
            Invalidate();
        }

        public int NextNumber { get { return nextNumber; } }

        // ---- 取色器 ----

        void CopyPickColor(bool rgbOnly)
        {
            if (Image == null) return;
            int x = Math.Max(0, Math.Min(pickPt.X, Image.Width - 1));
            int y = Math.Max(0, Math.Min(pickPt.Y, Image.Height - 1));
            Color c = Image.GetPixel(x, y);
            string s = rgbOnly
                ? (c.R + ", " + c.G + ", " + c.B)
                : ("#" + c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2"));
            bool ok = true;
            try { Clipboard.SetText(s); }
            catch (Exception ex)
            {
                ok = false;
                TrayContext.Log("picker clipboard failed: " + ex.Message);
            }
            pickCopied = ok;
            pickCopiedText = ok ? s : "复制失败";
            TrayContext.Log("picker copy " + (rgbOnly ? "rgb=" : "hex=") + s + " at " + x + "," + y + " ok=" + ok);
            Invalidate();
        }

        // 自测用：不走剪贴板，直接取某点的色值文本
        public string PickTextAt(Point p, bool rgbOnly)
        {
            if (Image == null) return "";
            int x = Math.Max(0, Math.Min(p.X, Image.Width - 1));
            int y = Math.Max(0, Math.Min(p.Y, Image.Height - 1));
            Color c = Image.GetPixel(x, y);
            return rgbOnly
                ? (c.R + ", " + c.G + ", " + c.B)
                : ("#" + c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2"));
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            CommitText();
            // 取色器：左键复制 HEX，右键复制 RGB；不落笔
            if (Tool == Tool.Picker && (e.Button == MouseButtons.Left || e.Button == MouseButtons.Right))
            {
                pickPt = e.Location;
                CopyPickColor(e.Button == MouseButtons.Right);
                return;
            }
            if (e.Button != MouseButtons.Left) return;
            if (Tool == Tool.None) return;
            p0 = e.Location;
            p1 = e.Location;
            drawing = true;
            if (Tool == Tool.Pen || Tool == Tool.Mosaic)
            {
                PushUndo();
                if (Tool == Tool.Mosaic) PixelateAt(p0);
                else
                {
                    using (Graphics g = Graphics.FromImage(Image))
                    using (SolidBrush br = new SolidBrush(Ink))
                    {
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.FillEllipse(br, p0.X - InkWidth / 2f, p0.Y - InkWidth / 2f, InkWidth, InkWidth);
                    }
                }
                Invalidate();
            }
            else if (Tool == Tool.Highlight)
            {
                // 高亮：拖动画在半透明图层上，松手才合进主图，避免来回涂抹叠色
                PushUndo();
                DropStroke();
                hlLayer = new Bitmap(Image.Width, Image.Height, PixelFormat.Format32bppArgb);
                StrokeHighlight(p0, p0);
                Invalidate();
            }
            else if (Tool == Tool.Number)
            {
                drawing = false;
                PlaceNumber(p0);
            }
            else if (Tool == Tool.Text)
            {
                drawing = false;
                selected = null;
                TextAnno hit = HitText(p0);
                if (hit != null)
                {
                    selectedText = hit;
                    dragging = hit;
                    dragOrigin = hit.Pos;
                    dragStart = p0;
                    PushUndo();
                    Cursor = Cursors.SizeAll;
                    Invalidate();
                }
                else
                {
                    selectedText = null;
                    StartText(p0);
                }
            }
            else
            {
                // 矩形 / 椭圆 / 箭头：先看是不是点在已有框线上 —— 是就选中它（后面改色、改线宽、删除），不新建
                ShapeAnno hitShape = HitShape(p0);
                if (hitShape != null)
                {
                    drawing = false;
                    selected = hitShape;
                    selectedText = null;
                    // 按住框线直接拖着走：整体移动，同时保持选中
                    movingShape = hitShape;
                    moveStart = p0;
                    moveOrigA = hitShape.A;
                    moveOrigB = hitShape.B;
                    movePushed = false;
                    Cursor = Cursors.SizeAll;
                    TrayContext.Log("shape selected: " + hitShape.Kind + " rect=" + hitShape.Rect + " color=" + hitShape.Color.R + "," + hitShape.Color.G + "," + hitShape.Color.B + " w=" + hitShape.Width);
                    Invalidate();
                    return;
                }
                selected = null;
                selectedText = null;
                Invalidate();
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (Tool == Tool.Picker && Image != null && e.Button == MouseButtons.None)
            {
                pickPt = e.Location;
                pickCopied = false;
                Invalidate();
                return;
            }
            if (dragging != null)
            {
                int nx = dragOrigin.X + (e.X - dragStart.X);
                int ny = dragOrigin.Y + (e.Y - dragStart.Y);
                dragging.Pos = new Point(nx, ny);
                Invalidate();
                return;
            }
            if (movingShape != null && e.Button == MouseButtons.Left)
            {
                int dx = e.X - moveStart.X;
                int dy = e.Y - moveStart.Y;
                if (dx != 0 || dy != 0)
                {
                    if (!movePushed) { PushUndo(); movePushed = true; }   // 改动前留快照
                    movingShape.A = new Point(moveOrigA.X + dx, moveOrigA.Y + dy);
                    movingShape.B = new Point(moveOrigB.X + dx, moveOrigB.Y + dy);
                    Invalidate();
                }
                return;
            }
            if (!drawing)
            {
                if (Tool == Tool.Text && Image != null)
                {
                    Cursor = HitText(e.Location) != null ? Cursors.SizeAll : Cursors.Cross;
                }
                else if (Tool == Tool.Highlight) Cursor = Cursors.Cross;
                return;
            }
            if (Tool == Tool.Highlight)
            {
                StrokeHighlight(p0, e.Location);
                p0 = e.Location;
                Invalidate();
                return;
            }
            if (Tool == Tool.Pen)
            {
                using (Graphics g = Graphics.FromImage(Image))
                using (Pen pen = new Pen(Ink, InkWidth))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    pen.LineJoin = LineJoin.Round;
                    g.DrawLine(pen, p0, e.Location);
                }
                p0 = e.Location;
                Invalidate();
                return;
            }
            if (Tool == Tool.Mosaic)
            {
                PixelateAt(e.Location);
                p0 = e.Location;
                Invalidate();
                return;
            }
            p1 = e.Location;
            Invalidate();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            if (dragging != null)
            {
                dragging = null;
                Cursor = Cursors.Cross;
                Invalidate();
                return;
            }
            if (movingShape != null)
            {
                ShapeAnno s = movingShape;
                movingShape = null;
                Cursor = Cursors.Cross;
                if (movePushed)
                    TrayContext.Log("shape moved: " + s.Kind + " rect=" + s.Rect + " delta="
                        + (s.A.X - moveOrigA.X) + "," + (s.A.Y - moveOrigA.Y));
                Invalidate();
                return;
            }
            if (!drawing) return;
            drawing = false;
            if (Tool == Tool.Highlight)
            {
                CommitStroke();
                Invalidate();
                return;
            }
            if (Tool == Tool.Rect || Tool == Tool.Ellipse || Tool == Tool.Arrow)
            {
                Rectangle r = RectFrom(p0, e.Location);
                if (r.Width > 2 || r.Height > 2)
                {
                    PushUndo();
                    ShapeAnno s = new ShapeAnno();
                    s.Kind = Tool;
                    s.A = p0;
                    s.B = e.Location;
                    s.Color = Ink;
                    s.Width = InkWidth;
                    shapes.Add(s);
                    selected = s;      // 画完即选中，方便马上换色、换粗细
                    selectedText = null;
                    TrayContext.Log("shape added: " + s.Kind + " rect=" + s.Rect + " count=" + shapes.Count);
                }
            }
            Invalidate();
        }

        // ---- 框线标注的再次编辑 ----

        public ShapeAnno HitShape(Point p)
        {
            for (int i = shapes.Count - 1; i >= 0; i--)
            {
                if (shapes[i].Hit(p, 6)) return shapes[i];
            }
            return null;
        }

        public int ShapeCount { get { return shapes.Count; } }

        public bool HasSelection { get { return selected != null || selectedText != null; } }

        public string SelectedInfo
        {
            get
            {
                if (selected != null)
                    return selected.Kind + " " + selected.Rect + " #" + selected.Color.R.ToString("X2")
                        + selected.Color.G.ToString("X2") + selected.Color.B.ToString("X2") + " w=" + selected.Width;
                if (selectedText != null) return "text " + selectedText.Pos + " #" + selectedText.Color.R.ToString("X2")
                        + selectedText.Color.G.ToString("X2") + selectedText.Color.B.ToString("X2");
                return "";
            }
        }

        public void ClearSelection()
        {
            if (selected == null && selectedText == null) return;
            selected = null;
            selectedText = null;
            Invalidate();
        }

        // 换颜色：选中了框线就改框线，选中了文字就改字色；都没选中则只是换画笔颜色
        public void ApplyColor(Color c)
        {
            if (selected != null)
            {
                PushUndo();
                selected.Color = c;
                TrayContext.Log("shape recolor: " + c.R + "," + c.G + "," + c.B);
                Invalidate();
            }
            else if (selectedText != null)
            {
                PushUndo();
                selectedText.Color = c;
                TrayContext.Log("text recolor: " + c.R + "," + c.G + "," + c.B);
                Invalidate();
            }
        }

        // 换线宽：只作用于选中的框线
        public void ApplyWidth(int w)
        {
            if (selected == null) return;
            PushUndo();
            selected.Width = w;
            TrayContext.Log("shape rewidth: " + w);
            Invalidate();
        }

        // 复制选中的标注（框线或文字）到内部剪贴板；可以粘到别的截图里
        public bool CopySelected()
        {
            if (selected != null)
            {
                clipShape = selected.Clone();
                clipText = null;
                pasteStep = 0;
                TrayContext.Log("shape copied: " + selected.Kind + " rect=" + selected.Rect);
                return true;
            }
            if (selectedText != null)
            {
                clipText = selectedText.Clone();
                clipShape = null;
                pasteStep = 0;
                TrayContext.Log("text copied: " + selectedText.Text + " at " + selectedText.Pos);
                return true;
            }
            return false;
        }

        public bool CanPaste { get { return clipShape != null || clipText != null; } }

        // 粘贴标注：每次错开 12 像素，贴边时自动往回挪，保证整条框线还在图里
        public bool PasteClip()
        {
            if (Image == null) return false;
            if (clipShape == null && clipText == null) return false;
            pasteStep++;
            int off = 12 * pasteStep;
            PushUndo();
            if (clipShape != null)
            {
                ShapeAnno s = clipShape.Clone();
                Rectangle b = s.Bounds;
                int dx = Math.Max(-b.Left, Math.Min(off, Image.Width - b.Right));
                int dy = Math.Max(-b.Top, Math.Min(off, Image.Height - b.Bottom));
                s.A = new Point(s.A.X + dx, s.A.Y + dy);
                s.B = new Point(s.B.X + dx, s.B.Y + dy);
                shapes.Add(s);
                selected = s;
                selectedText = null;
                TrayContext.Log("shape pasted: " + s.Kind + " rect=" + s.Rect + " count=" + shapes.Count);
            }
            else
            {
                TextAnno t = clipText.Clone();
                int x = Math.Max(0, Math.Min(t.Pos.X + off, Math.Max(0, Image.Width - 24)));
                int y = Math.Max(0, Math.Min(t.Pos.Y + off, Math.Max(0, Image.Height - 24)));
                t.Pos = new Point(x, y);
                texts.Add(t);
                selectedText = t;
                selected = null;
                TrayContext.Log("text pasted: " + t.Text + " at " + t.Pos + " count=" + texts.Count);
            }
            Invalidate();
            return true;
        }

        // 自测用：按下 → 拖 → 松开，返回拖动后的选中信息
        public string DebugMoveShape(Point down, Point to)
        {
            OnMouseDown(new MouseEventArgs(MouseButtons.Left, 1, down.X, down.Y, 0));
            OnMouseMove(new MouseEventArgs(MouseButtons.Left, 0, to.X, to.Y, 0));
            OnMouseUp(new MouseEventArgs(MouseButtons.Left, 1, to.X, to.Y, 0));
            return SelectedInfo;
        }

        public bool DeleteSelected()
        {
            if (selected != null)
            {
                PushUndo();
                shapes.Remove(selected);
                TrayContext.Log("shape deleted, left=" + shapes.Count);
                selected = null;
                Invalidate();
                return true;
            }
            if (selectedText != null)
            {
                PushUndo();
                texts.Remove(selectedText);
                TrayContext.Log("text deleted, left=" + texts.Count);
                selectedText = null;
                Invalidate();
                return true;
            }
            return false;
        }

        void StartText(Point pt)
        {
            if (pt.X > Image.Width - 20 || pt.Y > Image.Height - 20) return;
            CancelText();
            editor = new TextBox();
            editor.BorderStyle = BorderStyle.FixedSingle;
            editor.Font = new Font("Microsoft YaHei", FontPt);
            editor.ForeColor = Ink;
            editor.BackColor = Color.White;
            editor.Width = 240;
            editor.Location = new Point(Math.Min(pt.X, Math.Max(0, Image.Width - 245)), pt.Y);
            editor.KeyDown += EditorKeyDown;
            editor.LostFocus += EditorLostFocus;
            Controls.Add(editor);
            editor.Focus();
        }

        void EditorKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                CommitText();
            }
            else if (e.KeyCode == Keys.Escape)
            {
                e.SuppressKeyPress = true;
                CancelText();
                Invalidate();
            }
        }

        void EditorLostFocus(object sender, EventArgs e)
        {
            CommitText();
        }

        public void CommitText()
        {
            if (editor == null) return;
            TextBox tb = editor;
            editor = null;
            string txt = tb.Text;
            Point loc = tb.Location;
            tb.Dispose();
            if (txt == null || txt.Trim().Length == 0) return;
            PushUndo();
            TextAnno t = new TextAnno();
            t.Text = txt;
            t.Pos = loc;
            t.Color = Ink;
            t.FontPt = FontPt;
            using (Font f = new Font("Microsoft YaHei", FontPt))
            using (Bitmap tmp = new Bitmap(1, 1))
            using (Graphics g = Graphics.FromImage(tmp))
            {
                t.Size = g.MeasureString(txt, f);
            }
            texts.Add(t);
            TrayContext.Log("text added at " + loc + ", count=" + texts.Count);
            Invalidate();
        }

        // 内部自测用：直接拖动某个文本
        public bool SimDragText(Point from, Point to)
        {
            TextAnno hit = HitText(from);
            if (hit == null) return false;
            SimDown(from);
            SimMove(new Point((from.X + to.X) / 2, (from.Y + to.Y) / 2));
            SimMove(to);
            SimUp(to);
            return true;
        }

        public Rectangle TextBoundsAt(int index)
        {
            if (index < 0 || index >= texts.Count) return Rectangle.Empty;
            return texts[index].Bounds;
        }

        void CancelText()
        {
            if (editor == null) return;
            TextBox tb = editor;
            editor = null;
            tb.Dispose();
        }

        // ---- 内部自测用：直接走真实的事件处理路径 ----
        public void SimDown(Point p)
        {
            OnMouseDown(new MouseEventArgs(MouseButtons.Left, 1, p.X, p.Y, 0));
        }

        public void SimMove(Point p)
        {
            OnMouseMove(new MouseEventArgs(MouseButtons.Left, 0, p.X, p.Y, 0));
        }

        public void SimUp(Point p)
        {
            OnMouseUp(new MouseEventArgs(MouseButtons.Left, 1, p.X, p.Y, 0));
        }

        // ---- 自测辅助 ----
        public Rectangle DebugDragShape(Point a, Point b)
        {
            SimDown(a);
            SimMove(new Point((a.X + b.X) / 2, (a.Y + b.Y) / 2));
            SimMove(b);
            SimUp(b);
            return shapes.Count > 0 ? shapes[shapes.Count - 1].Rect : Rectangle.Empty;
        }

        public bool DebugClick(Point p)
        {
            SimDown(p);
            return selected != null;
        }

        // 出效果图用：把选中状态的虚线框和四角手柄也画进去
        public Bitmap RenderWithSelection()
        {
            Bitmap b = Render();
            if (selected != null)
            {
                using (Graphics g = Graphics.FromImage(b)) DrawSelection(g);
            }
            return b;
        }

        public void SimText(string s)
        {
            if (editor != null)
            {
                editor.Text = s;
                CommitText();
            }
            else
            {
                TrayContext.Log("simtext: no editor active");
            }
        }
    }

    class AiPanelForm : Form
    {
        const int LeftX = 16;
        const int BodyY = 62;
        const int LeftW = 400;
        const int BodyH = 486;
        const int RightX = 436;
        const int RightW = 580;

        Config cfg;
        Bitmap image;
        bool translateMode;
        bool busy;
        string sourceText = "";

        Label lblHead;
        Label lblSize;
        Panel previewHost;
        PictureBox preview;
        Label lblLang;
        ComboBox cboLang;
        Label lblLangTip;
        TabControl tabs;
        TabPage tabMain;
        TabPage tabSrc;
        TextBox txtMain;
        TextBox txtSrc;
        Panel stateHost;
        Label lblState;
        ProgressBar prog;
        Panel errPanel;
        Label lblErrTitle;
        TextBox txtErrBody;
        Button btnCopy;
        Button btnSaveTxt;
        Button btnRetry;
        Button btnClose;

        public AiPanelForm(Bitmap img, bool translate, Config cfg)
        {
            this.image = img;
            this.translateMode = translate;
            this.cfg = cfg;
            this.sourceText = "";

            Text = translate ? "截图快存 - 翻译" : "截图快存 - 文字识别";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            ShowInTaskbar = true;
            TopMost = true;
            BackColor = Color.White;
            Font = new Font("Microsoft YaHei", 9f);
            ClientSize = new Size(1032, 618);
            MinimumSize = new Size(880, 560);

            BuildUi();
            Shown += delegate
            {
                StartWork();
            };
        }

        int TabsY
        {
            get { return translateMode ? BodyY + 34 : BodyY; }
        }

        int TabsH
        {
            get { return BodyY + BodyH - TabsY; }
        }

        void BuildUi()
        {
            lblHead = new Label();
            lblHead.Text = translateMode ? "翻译" : "文字识别";
            lblHead.Font = new Font("Microsoft YaHei", 14f, FontStyle.Bold);
            lblHead.ForeColor = Color.FromArgb(32, 32, 32);
            lblHead.AutoSize = true;
            lblHead.Location = new Point(LeftX, 14);
            Controls.Add(lblHead);

            lblSize = new Label();
            lblSize.Text = "就绪";
            lblSize.ForeColor = Color.FromArgb(110, 110, 110);
            lblSize.AutoSize = true;
            lblSize.Location = new Point(LeftX + 92, 22);
            Controls.Add(lblSize);

            previewHost = new Panel();
            previewHost.Location = new Point(LeftX, BodyY);
            previewHost.Size = new Size(LeftW, BodyH);
            previewHost.BackColor = Color.FromArgb(28, 28, 30);
            previewHost.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Bottom;
            previewHost.BorderStyle = BorderStyle.FixedSingle;
            Controls.Add(previewHost);

            preview = new PictureBox();
            preview.Dock = DockStyle.Fill;
            preview.SizeMode = PictureBoxSizeMode.Zoom;
            preview.BackColor = Color.FromArgb(28, 28, 30);
            preview.Padding = new Padding(6);
            if (image != null) preview.Image = new Bitmap(image);
            previewHost.Controls.Add(preview);

            if (translateMode)
            {
                lblLang = new Label();
                lblLang.Text = "目标语言";
                lblLang.AutoSize = true;
                lblLang.ForeColor = Color.FromArgb(60, 60, 60);
                lblLang.Location = new Point(RightX, BodyY + 6);
                Controls.Add(lblLang);

                cboLang = new ComboBox();
                cboLang.DropDownStyle = ComboBoxStyle.DropDownList;
                cboLang.Location = new Point(RightX + 68, BodyY + 1);
                cboLang.Size = new Size(150, 25);
                cboLang.Items.AddRange(AiClient.Languages);
                int idx = -1;
                for (int i = 0; i < AiClient.Languages.Length; i++)
                    if (cfg != null && string.Compare(AiClient.Languages[i], cfg.aiTargetLang, true) == 0) idx = i;
                cboLang.SelectedIndex = idx >= 0 ? idx : 0;
                cboLang.SelectedIndexChanged += delegate { OnLangChanged(); };
                Controls.Add(cboLang);

                lblLangTip = new Label();
                lblLangTip.Text = "默认：" + (cfg != null && AiClient.IsValidLanguage(cfg.aiTargetLang) ? cfg.aiTargetLang : "中文")
                    + "（可在设置里改）";
                lblLangTip.AutoSize = true;
                lblLangTip.ForeColor = Color.FromArgb(150, 150, 150);
                lblLangTip.Location = new Point(RightX + 228, BodyY + 6);
                Controls.Add(lblLangTip);
            }

            tabs = new TabControl();
            tabs.Location = new Point(RightX, TabsY);
            tabs.Size = new Size(RightW, TabsH);
            tabs.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Bottom | AnchorStyles.Right;
            Controls.Add(tabs);

            tabMain = new TabPage(translateMode ? "译文" : "识别结果");
            tabs.TabPages.Add(tabMain);

            txtMain = MakeTextBox();
            tabMain.Controls.Add(txtMain);

            if (translateMode)
            {
                tabSrc = new TabPage("原文");
                tabs.TabPages.Add(tabSrc);
                txtSrc = MakeTextBox();
                tabSrc.Controls.Add(txtSrc);
            }

            stateHost = new Panel();
            stateHost.Location = new Point(RightX, TabsY);
            stateHost.Size = new Size(RightW, TabsH);
            stateHost.BackColor = Color.White;
            stateHost.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Bottom | AnchorStyles.Right;
            stateHost.BorderStyle = BorderStyle.FixedSingle;
            Controls.Add(stateHost);
            stateHost.BringToFront();

            lblState = new Label();
            lblState.Text = "正在准备…";
            lblState.Font = new Font("Microsoft YaHei", 11f);
            lblState.ForeColor = Color.FromArgb(60, 60, 60);
            lblState.Location = new Point(24, 24);
            lblState.Size = new Size(RightW - 60, 30);
            stateHost.Controls.Add(lblState);

            prog = new ProgressBar();
            prog.Style = ProgressBarStyle.Marquee;
            prog.MarqueeAnimationSpeed = 26;
            prog.Location = new Point(26, 62);
            prog.Size = new Size(RightW - 60, 8);
            stateHost.Controls.Add(prog);

            errPanel = new Panel();
            errPanel.Location = new Point(0, 0);
            errPanel.Size = new Size(RightW, TabsH);
            errPanel.BackColor = Color.White;
            errPanel.Visible = false;
            stateHost.Controls.Add(errPanel);
            errPanel.BringToFront();

            lblErrTitle = new Label();
            lblErrTitle.Text = "识别失败";
            lblErrTitle.Font = new Font("Microsoft YaHei", 11f, FontStyle.Bold);
            lblErrTitle.ForeColor = Color.FromArgb(198, 40, 40);
            lblErrTitle.AutoSize = true;
            lblErrTitle.Location = new Point(24, 22);
            errPanel.Controls.Add(lblErrTitle);

            txtErrBody = new TextBox();
            txtErrBody.Multiline = true;
            txtErrBody.ReadOnly = true;
            txtErrBody.BorderStyle = BorderStyle.None;
            txtErrBody.BackColor = Color.White;
            txtErrBody.ScrollBars = ScrollBars.Vertical;
            txtErrBody.Font = new Font("Microsoft YaHei", 10f);
            txtErrBody.ForeColor = Color.FromArgb(70, 70, 70);
            txtErrBody.Location = new Point(24, 56);
            txtErrBody.Size = new Size(RightW - 60, TabsH - 80);
            txtErrBody.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Bottom | AnchorStyles.Right;
            errPanel.Controls.Add(txtErrBody);

            btnCopy = MakeButton("复制文本", RightX, 556, 96);
            btnCopy.Click += delegate { CopyText(); };
            Controls.Add(btnCopy);

            btnSaveTxt = MakeButton("保存为 txt", RightX + 104, 556, 104);
            btnSaveTxt.Click += delegate { SaveTxt(); };
            Controls.Add(btnSaveTxt);

            btnRetry = MakeButton(translateMode ? "重新翻译" : "重新识别", RightX + 216, 556, 104);
            btnRetry.Click += delegate { sourceText = ""; StartWork(); };
            Controls.Add(btnRetry);

            btnClose = MakeButton("关闭", RightX + RightW - 84, 556, 84);
            btnClose.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnClose.Click += delegate { Close(); };
            Controls.Add(btnClose);

            btnCopy.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnSaveTxt.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnRetry.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;

            CancelButton = btnClose;
        }

        TextBox MakeTextBox()
        {
            TextBox t = new TextBox();
            t.Multiline = true;
            t.Dock = DockStyle.Fill;
            t.ScrollBars = ScrollBars.Both;
            t.WordWrap = true;
            t.BorderStyle = BorderStyle.None;
            t.Font = new Font("Microsoft YaHei", 10.5f);
            t.BackColor = Color.White;
            t.ForeColor = Color.FromArgb(30, 30, 30);
            t.Margin = new Padding(8);
            return t;
        }

        Button MakeButton(string text, int x, int y, int w)
        {
            Button b = new Button();
            b.Text = text;
            b.Location = new Point(x, y);
            b.Size = new Size(w, 34);
            b.FlatStyle = FlatStyle.System;
            b.Enabled = false;
            return b;
        }

        // ===== 状态切换 =====

        void ShowLoading(string text)
        {
            busy = true;
            stateHost.Visible = true;
            stateHost.BringToFront();
            errPanel.Visible = false;
            lblState.Visible = true;
            lblState.Text = text;
            prog.Visible = true;
            tabs.Visible = false;
            btnCopy.Enabled = false;
            btnSaveTxt.Enabled = false;
            btnRetry.Enabled = false;
            btnRetry.Text = translateMode ? "重新翻译" : "重新识别";
            lblSize.Text = "请稍候…";
        }

        void ShowError(AiResult r)
        {
            busy = false;
            stateHost.Visible = true;
            stateHost.BringToFront();
            tabs.Visible = false;
            lblState.Visible = false;
            prog.Visible = false;
            errPanel.Visible = true;
            errPanel.BringToFront();
            lblErrTitle.Text = (translateMode ? "翻译失败" : "识别失败") + "　[" + r.Code + "]";
            txtErrBody.Text = r.Message + "\r\n\r\n" + Suggest(r.Code);
            txtErrBody.SelectionStart = 0;
            txtErrBody.SelectionLength = 0;
            btnCopy.Enabled = false;
            btnSaveTxt.Enabled = false;
            btnRetry.Enabled = true;
            lblSize.Text = "失败：" + r.Code;
            TrayContext.Log("ai panel error: " + r.Code + " " + r.Message);
        }

        void ShowResult(string main, string src)
        {
            busy = false;
            stateHost.Visible = false;
            tabs.Visible = true;
            tabs.BringToFront();
            txtMain.Text = main;
            if (txtSrc != null) txtSrc.Text = src;
            btnCopy.Enabled = true;
            btnSaveTxt.Enabled = true;
            btnRetry.Enabled = true;
            int n = main == null ? 0 : main.Length;
            lblSize.Text = "完成，共 " + n + " 个字符";
            tabs.SelectedIndex = 0;
            TrayContext.Log("ai panel ok: " + n + " chars");
        }

        string Suggest(string code)
        {
            switch (code)
            {
                case "NO_CONFIG":
                case "NO_URL":
                case "NO_KEY":
                case "NO_MODEL":
                    return "处理办法：右键托盘图标 → 设置 → “大模型”一栏，把服务地址、接口密钥、模型名称都填上并保存，然后再来一次。";
                case "BAD_URL":
                    return "处理办法：服务地址要写全，例如 https://ark.cn-beijing.volces.com/api/v3 或 https://api.openai.com/v1（填到版本号这一级即可，程序会自动补 /chat/completions）。";
                case "BAD_LANG":
                    return "处理办法：在右上角“目标语言”下拉框重新选一个语言，或到设置里修改“默认目标语言”。";
                case "NO_VISION":
                    return "处理办法：当前“模型名称”不支持图片输入。识别要用视觉模型（本地 ollama：qwen3-vl:8b、llava；云端：doubao-1.5-vision-pro、gpt-4o-mini、qwen-vl-plus）。纯文本模型可以填到设置里的“翻译用文本模型”，只负责翻译。";
                case "TIMEOUT":
                    return "处理办法：网络慢或服务没响应。本地模型首次加载很慢，可到设置里把“超时”调到 180 秒以上；云端接口每次超时请点“测试连接”单独确认是否通。";
                case "HTTP_401":
                case "HTTP_403":
                    return "处理办法：接口密钥无效、过期或没有这个模型的权限，到设置里换一个可用的密钥。";
                case "HTTP_404":
                    return "处理办法：服务地址路径不对，检查是否少了 /v1、/api/v3 之类的版本段。";
                case "HTTP_429":
                    return "处理办法：请求太频繁或额度用尽，等一会儿再试。";
                case "NETWORK":
                    return "处理办法：检查网络、代理和防火墙；走代理的话确认本程序能访问该地址。";
                case "BAD_JSON":
                    return "处理办法：确认这个地址是 OpenAI 兼容接口，并且模型名称支持图片输入（如 doubao-1.5-vision-pro、gpt-4o-mini、qwen-vl-plus）。";
                case "EMPTY_IMAGE":
                    return "处理办法：重新截图再试，确认框选区域不是空的。";
                case "BAD_FORMAT":
                    return "处理办法：用工具栏的“另存为”导出成 PNG 或 JPG 后再识别。";
                case "EMPTY_TEXT":
                    return "处理办法：先识别出文字，再对文字做翻译。";
            }
            if (code != null && code.StartsWith("HTTP_5"))
                return "处理办法：服务端临时故障，稍后重试。";
            return "处理办法：点下面“重新识别/重新翻译”再试一次；连续失败请检查设置里的大模型配置。";
        }

        // ===== 请求流程 =====

        void StartWork()
        {
            if (busy) return;

            string lang = null;
            if (translateMode)
            {
                lang = cboLang != null ? cboLang.SelectedItem as string : (cfg != null ? cfg.aiTargetLang : null);
                if (!AiClient.IsValidLanguage(lang))
                {
                    ShowError(AiResult.Fail("BAD_LANG", "目标语言无效：“" + (lang == null ? "" : lang) + "”。"));
                    return;
                }
            }

            if (image == null)
            {
                ShowError(AiResult.Fail("EMPTY_IMAGE", "没有可识别的截图。"));
                return;
            }

            AiResult cfgCheck = AiClient.CheckConfig(cfg);
            if (!cfgCheck.Ok)
            {
                ShowError(cfgCheck);
                return;
            }

            ShowLoading(translateMode ? "正在识别图片里的文字…（1/2）" : "正在识别图片里的文字…");

            string useLang = lang;
            string presetSource = sourceText;
            Thread t = new Thread(delegate()
            {
                try
                {
                    string src = presetSource;
                    if (src == null || src.Trim().Length == 0)
                    {
                        AiResult r1 = AiClient.Recognize(cfg, image);
                        if (!r1.Ok) { PostError(r1); return; }
                        src = r1.Text;
                        if (src.Trim().Length == 0)
                        {
                            PostError(AiResult.Fail("EMPTY_TEXT", "图片里没有识别到文字。"));
                            return;
                        }
                    }
                    if (!translateMode)
                    {
                        string only = src;
                        Post(delegate { ShowResult(only, ""); });
                        return;
                    }
                    Post(delegate
                    {
                        lblState.Text = "正在翻译成" + useLang + "…（2/2）";
                    });
                    AiResult r2 = AiClient.Translate(cfg, src, useLang);
                    if (!r2.Ok) { PostError(r2); return; }
                    string finalSrc = src;
                    string finalTr = r2.Text;
                    Post(delegate
                    {
                        sourceText = finalSrc;
                        ShowResult(finalTr, finalSrc);
                    });
                }
                catch (Exception ex)
                {
                    TrayContext.Log("ai panel exception: " + ex);
                    PostError(AiResult.Fail("NETWORK", "处理过程中出错：" + ex.Message));
                }
            });
            t.IsBackground = true;
            t.Start();
        }

        void PostError(AiResult r)
        {
            AiResult copy = r;
            Post(delegate { ShowError(copy); });
        }

        void Post(Action a)
        {
            if (IsDisposed || !IsHandleCreated) return;
            try { BeginInvoke(a); }
            catch { }
        }

        void OnLangChanged()
        {
            if (!translateMode || busy) return;
            if (cboLang.SelectedItem == null) return;
            // 已经识别过原文，就只重新翻译，不用再重新识别图片
            StartWork();
        }

        void CopyText()
        {
            string s = txtMain.Text;
            if (s == null || s.Length == 0) return;
            try
            {
                Clipboard.SetText(s);
                lblSize.Text = "已复制到剪贴板";
            }
            catch (Exception ex)
            {
                lblSize.Text = "复制失败：" + ex.Message;
            }
        }

        void SaveTxt()
        {
            string s = txtMain.Text;
            if (s == null) s = "";
            using (SaveFileDialog dlg = new SaveFileDialog())
            {
                dlg.Title = "保存文本";
                dlg.Filter = "文本文件|*.txt";
                string dir = cfg != null ? cfg.ResolveSaveFolder() : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                dlg.InitialDirectory = dir;
                dlg.FileName = (translateMode ? "翻译_" : "识别_") + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".txt";
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    File.WriteAllText(dlg.FileName, s, new UTF8Encoding(true));
                    lblSize.Text = "已保存：" + dlg.FileName;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "保存失败：" + ex.Message, "截图快存", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            base.OnFormClosed(e);
        }
    }

    // 工具栏按钮的悬停提示：独立小窗，不抢焦点
    class TipForm : Form
    {
        string text = "";

        public TipForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            BackColor = Color.FromArgb(38, 38, 38);
            DoubleBuffered = true;
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= Native.WS_EX_NOACTIVATE;
                cp.ExStyle |= Native.WS_EX_TOOLWINDOW;
                return cp;
            }
        }

        public void ShowTip(string t, Rectangle anchor, Rectangle screen, Rectangle belowOf)
        {
            text = t;
            int w, h;
            using (Font f = new Font("Microsoft YaHei", 9f))
            using (Bitmap tmp = new Bitmap(1, 1))
            using (Graphics g = Graphics.FromImage(tmp))
            {
                SizeF sz = g.MeasureString(t, f);
                w = (int)Math.Ceiling(sz.Width) + 20;
                h = (int)Math.Ceiling(sz.Height) + 11;
            }
            Size = new Size(w, h);
            Region old = Region;
            Region = new Region(ToolbarForm.RoundRect(new Rectangle(0, 0, w, h), 6));
            if (old != null) old.Dispose();

            int x = anchor.Left + (anchor.Width - w) / 2;
            int y = anchor.Top - h - 8;
            // 上方放不下就放到整个工具栏下面，而不是压在样式行上
            if (y < screen.Top + 2) y = belowOf.Bottom + 8;
            if (x < screen.Left + 2) x = screen.Left + 2;
            if (x + w > screen.Right) x = screen.Right - w - 2;
            Location = new Point(x, y);
            if (!Visible) Show();
            Invalidate();
        }

        public void HideTip()
        {
            if (Visible) Hide();
        }

        public bool TipVisible { get { return Visible; } }

        public string CurrentText { get { return text; } }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(Color.FromArgb(38, 38, 38));
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            using (Font f = new Font("Microsoft YaHei", 9f))
            using (SolidBrush b = new SolidBrush(Color.FromArgb(242, 242, 242)))
                g.DrawString(text, f, b, 10, 5);
        }
    }

    class ToolbarForm : Form
    {
        EditorForm owner;

        public Tool Active = Tool.Rect;
        public Color Ink = Color.FromArgb(255, 59, 48);
        public int InkWidth = 4;

        const int BTN = 38;
        const int PAD = 8;
        const int ROW_H = 52;
        const int STYLE_TOP = 58;
        const int STYLE_H = 32;

        class Btn
        {
            public string Kind;
            public Rectangle Rect;
        }

        List<Btn> btns = new List<Btn>();
        public int ButtonCount { get { return btns.Count; } }
        List<Rectangle> widthDots = new List<Rectangle>();
        List<Rectangle> swatches = new List<Rectangle>();
        List<Rectangle> textChips = new List<Rectangle>();
        int[] widths = new int[] { 2, 4, 7 };
        float[] textPts = new float[] { 16f, 22f, 30f };
        Color[] colors = new Color[] {
            Color.FromArgb(10,132,255), Color.FromArgb(255,204,0), Color.FromArgb(255,138,0),
            Color.FromArgb(43,43,43), Color.FromArgb(255,255,255), Color.FromArgb(255,59,48)
        };

        int hoverIdx = -1;
        Point dragStart;
        bool dragging;

        // 按钮悬停提示：自己画一个小窗，不用 ToolTip 控件（无焦点窗口里不弹）
        TipForm tip;
        System.Windows.Forms.Timer tipTimer;
        string tipText = "";
        Rectangle tipAnchor;
        int tipSeq;

        public float TextPt = 22f;

        public ToolbarForm(EditorForm ed)
        {
            owner = ed;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            BackColor = Color.White;
            DoubleBuffered = true;
            KeyPreview = true;
            BuildLayout();

            tipTimer = new System.Windows.Forms.Timer();
            tipTimer.Interval = 380;
            tipTimer.Tick += delegate
            {
                tipTimer.Stop();
                ShowTipNow();
            };
        }

        void ShowTipNow()
        {
            if (dragging || tipSeq == 0 || tipText.Length == 0) return;
            if (tip == null || tip.IsDisposed) tip = new TipForm();
            Rectangle anchor = new Rectangle(Left + tipAnchor.X, Top + tipAnchor.Y, tipAnchor.Width, tipAnchor.Height);
            Rectangle bar = new Rectangle(Left, Top, Width, Height);
            tip.ShowTip(tipText, anchor, Screen.FromControl(this).WorkingArea, bar);
        }

        void HideTip()
        {
            tipSeq = 0;
            if (tipTimer != null) tipTimer.Stop();
            if (tip != null && !tip.IsDisposed) tip.HideTip();
        }

        // 自测用：直接把某个按钮的提示弹出来
        public void DebugTip(string text, int btnIndex)
        {
            Rectangle a = new Rectangle(PAD, 7, BTN, BTN);
            if (btnIndex >= 0 && btnIndex < btns.Count) a = btns[btnIndex].Rect;
            tipText = text;
            tipAnchor = a;
            tipSeq = 1;
            ShowTipNow();
        }

        // 换了一个要提示的控件：重置计时，免得刚划过一串按钮就弹出一堆
        void SetTip(Rectangle anchor, string text)
        {
            if (text == tipText && anchor == tipAnchor && tipSeq != 0) return;
            tipText = text;
            tipAnchor = anchor;
            tipSeq++;
            if (tip != null && !tip.IsDisposed) tip.HideTip();
            if (tipTimer != null)
            {
                tipTimer.Stop();
                if (text.Length > 0) tipTimer.Start();
            }
        }

        void BuildLayout()
        {
            int x = PAD;
            string[] group1 = new string[] { "rect", "ellipse", "arrow", "pen", "highlight", "mosaic", "text", "number", "picker" };
            foreach (string k in group1)
            {
                btns.Add(new Btn { Kind = k, Rect = new Rectangle(x, 7, BTN, BTN) });
                x += BTN;
            }
            x += 6;
            btns.Add(new Btn { Kind = "sep", Rect = new Rectangle(x, 14, 1, 26) });
            x += 7;
            btns.Add(new Btn { Kind = "scroll", Rect = new Rectangle(x, 7, BTN, BTN) });
            x += BTN;
            btns.Add(new Btn { Kind = "ocr", Rect = new Rectangle(x, 7, BTN, BTN) });
            x += BTN;
            btns.Add(new Btn { Kind = "translate", Rect = new Rectangle(x, 7, BTN, BTN) });
            x += BTN;
            x += 6;
            btns.Add(new Btn { Kind = "sep", Rect = new Rectangle(x, 14, 1, 26) });
            x += 7;
            btns.Add(new Btn { Kind = "undo", Rect = new Rectangle(x, 7, BTN, BTN) });
            x += BTN;
            btns.Add(new Btn { Kind = "saveas", Rect = new Rectangle(x, 7, BTN, BTN) });
            x += BTN;
            btns.Add(new Btn { Kind = "pin", Rect = new Rectangle(x, 7, BTN, BTN) });
            x += BTN;
            x += 6;
            btns.Add(new Btn { Kind = "sep", Rect = new Rectangle(x, 14, 1, 26) });
            x += 7;
            btns.Add(new Btn { Kind = "close", Rect = new Rectangle(x, 7, BTN, BTN) });
            x += BTN;
            btns.Add(new Btn { Kind = "done", Rect = new Rectangle(x, 7, BTN, BTN) });
            x += BTN + PAD;

            int sx = PAD;
            for (int i = 0; i < widths.Length; i++)
            {
                widthDots.Add(new Rectangle(sx + 6, STYLE_TOP + 16 - 1, 16, 16));
                sx += 26;
            }
            sx += 6;
            for (int i = 0; i < colors.Length; i++)
            {
                swatches.Add(new Rectangle(sx, STYLE_TOP + 8, 18, 18));
                sx += 26;
            }
            sx += 4;
            for (int i = 0; i < textPts.Length; i++)
            {
                textChips.Add(new Rectangle(sx, STYLE_TOP + 5, 30, 24));
                sx += 30;
            }
            sx += PAD - 8;

            Size size = new Size(Math.Max(x, StyleWidth() + PAD - 4), STYLE_TOP + STYLE_H + 2);
            ClientSize = size;
            Region = BuildRegion(size);
        }

        Region BuildRegion(Size size)
        {
            GraphicsPath main = RoundRect(new Rectangle(0, 0, Width, ROW_H), 10);
            GraphicsPath style = RoundRect(new Rectangle(0, STYLE_TOP, StyleWidth(), STYLE_H), 10);
            Region r = new Region(main);
            r.Union(style);
            main.Dispose();
            style.Dispose();
            return r;
        }

        int StyleWidth()
        {
            int w = PAD + widths.Length * 26 + 6 + colors.Length * 26 + 4 + textPts.Length * 30 + 4;
            return w;
        }

        public static GraphicsPath RoundRect(Rectangle r, int radius)
        {
            GraphicsPath p = new GraphicsPath();
            int d = radius * 2;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.White);
            using (Pen border = new Pen(Color.FromArgb(228, 228, 228)))
            {
                using (GraphicsPath p = RoundRect(new Rectangle(0, 0, Width - 1, ROW_H - 1), 10))
                    g.DrawPath(border, p);
                using (GraphicsPath p2 = RoundRect(new Rectangle(0, STYLE_TOP, StyleWidth() - 1, STYLE_H - 1), 10))
                    g.DrawPath(border, p2);
            }

            for (int i = 0; i < btns.Count; i++)
            {
                Btn b = btns[i];
                if (b.Kind == "sep")
                {
                    using (Pen sp = new Pen(Color.FromArgb(230, 230, 230)))
                        g.DrawLine(sp, b.Rect.X, b.Rect.Y, b.Rect.X, b.Rect.Y + b.Rect.Height);
                    continue;
                }
                bool isTool = IsToolKind(b.Kind);
                bool active = isTool && ToolOf(b.Kind) == Active;
                bool hover = (hoverIdx == i);
                if (hover)
                {
                    using (GraphicsPath hp = RoundRect(new Rectangle(b.Rect.X + 2, b.Rect.Y + 2, b.Rect.Width - 4, b.Rect.Height - 4), 7))
                    using (SolidBrush hb = new SolidBrush(Color.FromArgb(240, 244, 247)))
                        g.FillPath(hb, hp);
                }
                if (active)
                {
                    using (GraphicsPath ap = RoundRect(new Rectangle(b.Rect.X + 2, b.Rect.Y + 2, b.Rect.Width - 4, b.Rect.Height - 4), 7))
                    using (Pen apen = new Pen(Color.FromArgb(0, 184, 110), 1.6f))
                        g.DrawPath(apen, ap);
                }
                DrawIcon(g, b.Kind, b.Rect, active);
            }

            for (int i = 0; i < widths.Length; i++)
            {
                Rectangle box = widthDots[i];
                bool sel = InkWidth == widths[i];
                Point c = new Point(box.X + box.Width / 2, box.Y + box.Height / 2);
                int d = widths[i] + 2;
                if (sel)
                {
                    using (Pen sp = new Pen(Color.FromArgb(0, 184, 110), 1.4f))
                        g.DrawEllipse(sp, box.X + 1, box.Y + 1, box.Width - 2, box.Height - 2);
                }
                using (SolidBrush b = new SolidBrush(Color.FromArgb(90, 90, 90)))
                    g.FillEllipse(b, c.X - d / 2f, c.Y - d / 2f, d, d);
            }

            for (int i = 0; i < colors.Length; i++)
            {
                Rectangle box = swatches[i];
                bool sel = Ink.ToArgb() == colors[i].ToArgb();
                using (GraphicsPath sp = RoundRect(new Rectangle(box.X, box.Y, box.Width, box.Height), 4))
                using (SolidBrush b = new SolidBrush(colors[i]))
                    g.FillPath(b, sp);
                using (GraphicsPath sp2 = RoundRect(new Rectangle(box.X, box.Y, box.Width, box.Height), 4))
                using (Pen p2 = new Pen(sel ? Color.FromArgb(0, 184, 110) : Color.FromArgb(210, 210, 210), sel ? 2f : 1f))
                    g.DrawPath(p2, sp2);
            }

            // 文字字号：A 由小到大
            for (int i = 0; i < textPts.Length; i++)
            {
                Rectangle box = textChips[i];
                bool sel = Math.Abs(TextPt - textPts[i]) < 0.5f;
                if (sel)
                {
                    using (GraphicsPath sp = RoundRect(new Rectangle(box.X, box.Y, box.Width, box.Height), 6))
                    using (Pen p = new Pen(Color.FromArgb(0, 184, 110), 1.6f))
                        g.DrawPath(p, sp);
                }
                float fs = 8f + i * 3.5f;
                using (Font f = new Font("Arial", fs, FontStyle.Bold))
                using (SolidBrush b = new SolidBrush(Color.FromArgb(70, 70, 70)))
                {
                    SizeF sz = g.MeasureString("A", f);
                    g.DrawString("A", f, b, box.X + (box.Width - sz.Width) / 2, box.Y + (box.Height - sz.Height) / 2);
                }
            }
        }

        bool IsToolKind(string k)
        {
            return k == "rect" || k == "ellipse" || k == "arrow" || k == "pen" || k == "mosaic"
                || k == "text" || k == "number" || k == "highlight" || k == "picker";
        }

        Tool ToolOf(string k)
        {
            switch (k)
            {
                case "rect": return Tool.Rect;
                case "ellipse": return Tool.Ellipse;
                case "arrow": return Tool.Arrow;
                case "pen": return Tool.Pen;
                case "mosaic": return Tool.Mosaic;
                case "text": return Tool.Text;
                case "number": return Tool.Number;
                case "highlight": return Tool.Highlight;
                case "picker": return Tool.Picker;
            }
            return Tool.None;
        }

        // 每个按钮的一句话说明（悬停提示用）
        public static string TipOf(string k)
        {
            switch (k)
            {
                case "rect": return "矩形";
                case "ellipse": return "椭圆";
                case "arrow": return "箭头";
                case "pen": return "画笔";
                case "highlight": return "高亮笔";
                case "mosaic": return "马赛克";
                case "text": return "文字";
                case "number": return "序号（点一下加 1）";
                case "picker": return "取色器";
                case "scroll": return "滚动截图";
                case "ocr": return "识别文字";
                case "translate": return "翻译";
                case "undo": return "撤销 Ctrl+Z";
                case "saveas": return "另存为 Ctrl+S";
                case "pin": return "贴图";
                case "close": return "退出 Esc";
                case "done": return "完成 Ctrl+Enter";
            }
            return "";
        }

        // 自测用：等价于点第二排的色块 / 线宽点（走同一段处理逻辑）
        public void DebugClickSwatch(int i)
        {
            if (i < 0 || i >= colors.Length) return;
            Ink = colors[i];
            owner.SetInk(Ink, InkWidth);
            Invalidate();
        }

        public void DebugClickWidth(int i)
        {
            if (i < 0 || i >= widths.Length) return;
            InkWidth = widths[i];
            owner.SetInk(Ink, InkWidth);
            Invalidate();
        }

        void DrawIcon(Graphics g, string kind, Rectangle cell, bool active)
        {
            Color c = active ? Color.FromArgb(0, 184, 110) : Color.FromArgb(62, 62, 62);
            if (kind == "close") c = Color.FromArgb(255, 82, 82);
            if (kind == "done") c = Color.FromArgb(0, 184, 110);
            Rectangle r = new Rectangle(cell.X + 9, cell.Y + 9, 20, 20);
            using (Pen pen = new Pen(c, 1.7f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                switch (kind)
                {
                    case "rect":
                        using (GraphicsPath p = RoundRect(new Rectangle(r.X + 2, r.Y + 4, 16, 13), 3))
                            g.DrawPath(pen, p);
                        break;
                    case "ellipse":
                        g.DrawEllipse(pen, r.X + 2, r.Y + 4, 16, 13);
                        break;
                    case "arrow":
                        g.DrawLine(pen, r.X + 3, r.Y + 17, r.X + 16, r.Y + 4);
                        using (SolidBrush b = new SolidBrush(c))
                        {
                            g.FillPolygon(b, new PointF[] {
                                new PointF(r.X + 17, r.Y + 3),
                                new PointF(r.X + 10, r.Y + 5),
                                new PointF(r.X + 15, r.Y + 10)
                            });
                        }
                        break;
                    case "pen":
                        g.DrawLine(pen, r.X + 4, r.Y + 16, r.X + 13, r.Y + 7);
                        using (SolidBrush b = new SolidBrush(c))
                        {
                            g.FillPolygon(b, new PointF[] {
                                new PointF(r.X + 17, r.Y + 3),
                                new PointF(r.X + 11, r.Y + 6),
                                new PointF(r.X + 14, r.Y + 9)
                            });
                        }
                        break;
                    case "mosaic":
                        using (SolidBrush b = new SolidBrush(c))
                        {
                            g.FillRectangle(b, r.X + 2, r.Y + 2, 7, 7);
                            g.FillRectangle(b, r.X + 11, r.Y + 2, 7, 7);
                            g.FillRectangle(b, r.X + 2, r.Y + 11, 7, 7);
                            g.FillRectangle(b, r.X + 11, r.Y + 11, 7, 7);
                        }
                        break;
                    case "text":
                        using (Font f = new Font("Arial", 13f, FontStyle.Bold))
                        using (SolidBrush b = new SolidBrush(c))
                        {
                            SizeF sz = g.MeasureString("T", f);
                            g.DrawString("T", f, b, r.X + (20 - sz.Width) / 2, r.Y + (20 - sz.Height) / 2);
                        }
                        break;
                    case "highlight":
                        {
                            PointF[] band = {
                                new PointF(r.X + 2, r.Y + 14),
                                new PointF(r.X + 11, r.Y + 1),
                                new PointF(r.X + 17, r.Y + 7),
                                new PointF(r.X + 8, r.Y + 20)
                            };
                            using (SolidBrush hb = new SolidBrush(Color.FromArgb(80, c.R, c.G, c.B)))
                                g.FillPolygon(hb, band);
                            using (Pen hp = new Pen(c, 1.5f))
                            {
                                hp.LineJoin = LineJoin.Round;
                                g.DrawPolygon(hp, band);
                            }
                            using (SolidBrush nb = new SolidBrush(c))
                                g.FillPolygon(nb, new PointF[] {
                                    new PointF(r.X + 1, r.Y + 21),
                                    new PointF(r.X + 5, r.Y + 14),
                                    new PointF(r.X + 9, r.Y + 18)
                                });
                        }
                        break;
                    case "number":
                        g.DrawEllipse(pen, r.X + 2, r.Y + 2, 16, 16);
                        using (SolidBrush nb = new SolidBrush(c))
                        using (Font nf = new Font("Arial", 10f, FontStyle.Bold))
                        {
                            SizeF nsz = g.MeasureString("1", nf);
                            g.DrawString("1", nf, nb, r.X + 10 - nsz.Width / 2, r.Y + 10 - nsz.Height / 2 + 1);
                        }
                        break;
                    case "picker":
                        {
                            // 吸管：细管 + 顶部胶头 + 尖嘴
                            using (Pen tp = new Pen(c, 1.6f))
                            {
                                g.DrawLine(tp, r.X + 6, r.Y + 15, r.X + 13, r.Y + 8);
                                g.DrawLine(tp, r.X + 9, r.Y + 18, r.X + 16, r.Y + 11);
                                g.DrawLine(tp, r.X + 6, r.Y + 15, r.X + 9, r.Y + 18);
                                g.DrawLine(tp, r.X + 13, r.Y + 8, r.X + 16, r.Y + 11);
                            }
                            using (SolidBrush pb2 = new SolidBrush(c))
                            {
                                g.FillEllipse(pb2, r.X + 12, r.Y + 1, 7, 7);
                                g.FillPolygon(pb2, new PointF[] {
                                    new PointF(r.X + 1, r.Y + 21),
                                    new PointF(r.X + 5, r.Y + 13),
                                    new PointF(r.X + 10, r.Y + 18)
                                });
                            }
                        }
                        break;
                    case "scroll":
                        using (GraphicsPath p = RoundRect(new Rectangle(r.X + 2, r.Y + 3, 16, 11), 2))
                            g.DrawPath(pen, p);
                        g.DrawLine(pen, r.X + 9, r.Y + 8, r.X + 9, r.Y + 16);
                        g.DrawLine(pen, r.X + 6, r.Y + 13, r.X + 9, r.Y + 16);
                        g.DrawLine(pen, r.X + 12, r.Y + 13, r.X + 9, r.Y + 16);
                        break;
                    case "ocr":
                        {
                            // 取景框四角 + 中间的“文”
                            g.DrawLine(pen, r.X + 2, r.Y + 7, r.X + 2, r.Y + 2);
                            g.DrawLine(pen, r.X + 2, r.Y + 2, r.X + 7, r.Y + 2);
                            g.DrawLine(pen, r.X + 13, r.Y + 2, r.X + 18, r.Y + 2);
                            g.DrawLine(pen, r.X + 18, r.Y + 2, r.X + 18, r.Y + 7);
                            g.DrawLine(pen, r.X + 2, r.Y + 13, r.X + 2, r.Y + 18);
                            g.DrawLine(pen, r.X + 2, r.Y + 18, r.X + 7, r.Y + 18);
                            g.DrawLine(pen, r.X + 13, r.Y + 18, r.X + 18, r.Y + 18);
                            g.DrawLine(pen, r.X + 18, r.Y + 18, r.X + 18, r.Y + 13);
                            using (Font ff = new Font("Microsoft YaHei", 8.5f, FontStyle.Bold))
                            using (SolidBrush bb = new SolidBrush(c))
                                g.DrawString("文", ff, bb, r.X + 5, r.Y + 3);
                        }
                        break;
                    case "translate":
                        {
                            using (Font fa = new Font("Arial", 9f, FontStyle.Bold))
                            using (Font fz = new Font("Microsoft YaHei", 8f, FontStyle.Bold))
                            using (SolidBrush bb = new SolidBrush(c))
                            {
                                g.DrawString("A", fa, bb, r.X + 0, r.Y + 0);
                                g.DrawString("文", fz, bb, r.X + 11, r.Y + 1);
                            }
                            g.DrawLine(pen, r.X + 8, r.Y + 15, r.X + 15, r.Y + 15);
                            using (SolidBrush bb2 = new SolidBrush(c))
                            {
                                g.FillPolygon(bb2, new PointF[] {
                                    new PointF(r.X + 17, r.Y + 15),
                                    new PointF(r.X + 13, r.Y + 12.5f),
                                    new PointF(r.X + 13, r.Y + 17.5f)
                                });
                            }
                        }
                        break;
                    case "undo":
                        g.DrawArc(pen, r.X + 3, r.Y + 4, 14, 13, 20, 250);
                        using (SolidBrush b = new SolidBrush(c))
                        {
                            g.FillPolygon(b, new PointF[] {
                                new PointF(r.X + 3, r.Y + 4),
                                new PointF(r.X + 3, r.Y + 11),
                                new PointF(r.X + 9, r.Y + 7)
                            });
                        }
                        break;
                    case "saveas":
                        g.DrawLine(pen, r.X + 9, r.Y + 2, r.X + 9, r.Y + 12);
                        g.DrawLine(pen, r.X + 5, r.Y + 9, r.X + 9, r.Y + 13);
                        g.DrawLine(pen, r.X + 13, r.Y + 9, r.X + 9, r.Y + 13);
                        g.DrawLine(pen, r.X + 3, r.Y + 16, r.X + 16, r.Y + 16);
                        break;
                    case "pin":
                        // 图钉：钉帽横条 + 钉身实心三角 + 针尖
                        g.DrawLine(pen, r.X + 5, r.Y + 3, r.X + 16, r.Y + 3);
                        using (SolidBrush pb = new SolidBrush(c))
                        {
                            g.FillPolygon(pb, new PointF[] {
                                new PointF(r.X + 6.5f, r.Y + 5),
                                new PointF(r.X + 14.5f, r.Y + 5),
                                new PointF(r.X + 10.5f, r.Y + 11)
                            });
                        }
                        g.DrawLine(pen, r.X + 10.5f, r.Y + 11, r.X + 10.5f, r.Y + 18);
                        break;
                    case "close":
                        g.DrawLine(pen, r.X + 5, r.Y + 5, r.X + 15, r.Y + 15);
                        g.DrawLine(pen, r.X + 15, r.Y + 5, r.X + 5, r.Y + 15);
                        break;
                    case "done":
                        using (Pen p2 = new Pen(c, 2f))
                        {
                            p2.StartCap = LineCap.Round;
                            p2.EndCap = LineCap.Round;
                            p2.LineJoin = LineJoin.Round;
                            g.DrawLines(p2, new PointF[] {
                                new PointF(r.X + 3, r.Y + 11),
                                new PointF(r.X + 8, r.Y + 16),
                                new PointF(r.X + 17, r.Y + 4)
                            });
                        }
                        break;
                }
            }
        }

        int HitTest(Point p)
        {
            for (int i = 0; i < btns.Count; i++)
            {
                if (btns[i].Kind == "sep") continue;
                if (btns[i].Rect.Contains(p)) return i;
            }
            return -1;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (dragging)
            {
                Point d = new Point(e.X - dragStart.X, e.Y - dragStart.Y);
                Location = new Point(Left + d.X, Top + d.Y);
                return;
            }
            UpdateHover(e.Location);
        }

        void UpdateHover(Point p)
        {
            int h = HitTest(p);
            bool changed = h != hoverIdx;
            hoverIdx = h;
            if (changed) Invalidate();

            bool hand = false;
            string text = "";
            Rectangle anchor = Rectangle.Empty;

            if (h >= 0)
            {
                hand = true;
                text = TipOf(btns[h].Kind);
                anchor = btns[h].Rect;
            }
            for (int i = 0; i < widthDots.Count; i++)
            {
                if (!widthDots[i].Contains(p)) continue;
                hand = true;
                text = "线宽 " + widths[i] + " 像素";
                anchor = widthDots[i];
            }
            for (int i = 0; i < swatches.Count; i++)
            {
                if (!swatches[i].Contains(p)) continue;
                hand = true;
                text = "颜色 " + ColorHex(colors[i]);
                anchor = swatches[i];
            }
            for (int i = 0; i < textChips.Count; i++)
            {
                if (!textChips[i].Contains(p)) continue;
                hand = true;
                text = "文字字号 " + (int)textPts[i] + " 磅";
                anchor = textChips[i];
            }
            Cursor = hand ? Cursors.Hand : Cursors.SizeAll;
            SetTip(anchor, text);
        }

        static string ColorHex(Color c)
        {
            return "#" + c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2");
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            if (hoverIdx != -1)
            {
                hoverIdx = -1;
                Invalidate();
            }
            HideTip();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            HideTip();
            dragStart = new Point(e.X, e.Y);
            dragging = false;

            int idx = HitTest(e.Location);
            if (idx >= 0)
            {
                HandleButton(btns[idx].Kind);
                return;
            }
            for (int i = 0; i < widthDots.Count; i++)
            {
                if (widthDots[i].Contains(e.Location))
                {
                    InkWidth = widths[i];
                    owner.SetInk(Ink, InkWidth);
                    Invalidate();
                    return;
                }
            }
            for (int i = 0; i < swatches.Count; i++)
            {
                if (swatches[i].Contains(e.Location))
                {
                    Ink = colors[i];
                    owner.SetInk(Ink, InkWidth);
                    Invalidate();
                    return;
                }
            }
            for (int i = 0; i < textChips.Count; i++)
            {
                if (textChips[i].Contains(e.Location))
                {
                    TextPt = textPts[i];
                    owner.SetTextSize(TextPt);
                    Invalidate();
                    return;
                }
            }
            dragging = true;
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            dragging = false;
        }

        void HandleButton(string kind)
        {
            Tool t = ToolOf(kind);
            if (t != Tool.None)
            {
                Active = t;
                owner.SetTool(t);
                Invalidate();
                return;
            }
            switch (kind)
            {
                case "scroll":
                    owner.DoScrollCapture();
                    break;
                case "ocr":
                    owner.DoRecognize();
                    break;
                case "translate":
                    owner.DoTranslate();
                    break;
                case "undo":
                    owner.DoUndo();
                    break;
                case "saveas":
                    owner.SaveAs();
                    break;
                case "pin":
                    owner.DoPin();
                    break;
                case "close":
                    owner.CancelAndClose();
                    break;
                case "done":
                    owner.Done();
                    break;
            }
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape) { owner.CancelAndClose(); return; }
            if (e.Control && e.KeyCode == Keys.Z) { owner.DoUndo(); return; }
            if (e.Control && e.KeyCode == Keys.S) { owner.SaveAs(); return; }
            base.OnKeyDown(e);
        }
    }

    // 贴图：把当前截图钉在屏幕上，可拖动、滚轮缩放、右键菜单、双击关闭
    class PinForm : Form
    {
        Bitmap img;
        float scale = 1f;
        bool dragging;
        Point grab;

        public PinForm(Bitmap image)
        {
            img = image;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            BackColor = Color.FromArgb(24, 24, 24);
            DoubleBuffered = true;
            KeyPreview = true;
            Cursor = Cursors.SizeAll;

            float fit = 1f;
            Rectangle wa = Screen.PrimaryScreen.WorkingArea;
            if (img.Width > wa.Width * 0.8f || img.Height > wa.Height * 0.8f)
            {
                float fx = (float)(wa.Width * 0.8 / img.Width);
                float fy = (float)(wa.Height * 0.8 / img.Height);
                fit = Math.Min(fx, fy);
            }
            SetScale(fit);
            Location = new Point(wa.Left + (wa.Width - Width) / 2,
                                 wa.Top + Math.Max(24, (wa.Height - Height) / 3));
            TrayContext.Log("pin created: " + img.Width + "x" + img.Height + " scale=" + scale.ToString("0.00"));
        }

        void SetScale(float s)
        {
            s = Math.Max(0.15f, Math.Min(4f, s));
            scale = s;
            int w = Math.Max(24, (int)Math.Round(img.Width * (double)scale));
            int h = Math.Max(24, (int)Math.Round(img.Height * (double)scale));
            ClientSize = new Size(w, h);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(BackColor);
            if (img != null)
            {
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.DrawImage(img, new Rectangle(0, 0, ClientSize.Width, ClientSize.Height));
            }
            using (Pen p = new Pen(Color.FromArgb(0, 184, 110), 1.5f))
                g.DrawRectangle(p, 0, 0, Width - 1, Height - 1);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                ShowMenu();
                return;
            }
            if (e.Button != MouseButtons.Left) return;
            dragging = true;
            grab = e.Location;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (!dragging) return;
            Point sp = Cursor.Position;
            Location = new Point(sp.X - grab.X, sp.Y - grab.Y);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            dragging = false;
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left) Close();
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            float f = e.Delta > 0 ? 1.12f : 1f / 1.12f;
            float ns = Math.Max(0.15f, Math.Min(4f, scale * f));
            if (ns == scale) return;
            float ix = e.X / scale;
            float iy = e.Y / scale;
            Point sp = PointToScreen(new Point(e.X, e.Y));
            SetScale(ns);
            // 以鼠标所在位置为锚，缩放后光标下还是同一像素
            Location = new Point((int)Math.Round(sp.X - ix * scale), (int)Math.Round(sp.Y - iy * scale));
        }

        void ShowMenu()
        {
            ContextMenuStrip m = new ContextMenuStrip();
            m.Items.Add(new ToolStripMenuItem("复制图片", null, delegate { CopyImage(); }));
            m.Items.Add(new ToolStripMenuItem("另存为…", null, delegate { SaveAsFile(); }));
            m.Items.Add(new ToolStripMenuItem("缩放到 100%", null, delegate { SetScale(1f); }));
            m.Items.Add(new ToolStripSeparator());
            m.Items.Add(new ToolStripMenuItem("取消贴图", null, delegate { Close(); }));
            m.Show(Cursor.Position);
        }

        void CopyImage()
        {
            try { Clipboard.SetImage(new Bitmap(img)); }
            catch (Exception ex) { TrayContext.Log("pin copy failed: " + ex.Message); }
        }

        void SaveAsFile()
        {
            try
            {
                using (SaveFileDialog dlg = new SaveFileDialog())
                {
                    dlg.Title = "贴图另存为";
                    dlg.Filter = "PNG 图片|*.png|JPEG 图片|*.jpg|位图|*.bmp";
                    dlg.FileName = DateTime.Now.ToString("截图_yyyyMMdd_HHmmss") + ".png";
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        using (Bitmap copy = new Bitmap(img))
                            EditorForm.SaveBitmapTo(copy, dlg.FileName);
                        History.Record(dlg.FileName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "保存失败：" + ex.Message, "截图快存", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape) { Close(); return; }
            if (e.Control && e.KeyCode == Keys.C) { CopyImage(); return; }
            if (e.Control && e.KeyCode == Keys.S) { SaveAsFile(); return; }
            base.OnKeyDown(e);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (img != null) { img.Dispose(); img = null; }
            base.OnFormClosing(e);
        }
    }

    class EditorForm : Form
    {
        CanvasBox canvas;
        ToolbarForm bar;
        DimMaskForm mask;
        Rectangle screenRect;
        bool scrollBusy;
        bool withMask = true;

        public bool Cancelled = true;
        public Bitmap Output;

        public EditorForm(Bitmap img, Rectangle screenRect)
            : this(img, screenRect, true)
        {
        }

        // withMask=false：从历史记录里重新打开的图，本来就贴在屏幕上，不需要再压遮罩
        public EditorForm(Bitmap img, Rectangle screenRect, bool withMask)
        {
            this.withMask = withMask;
            this.screenRect = screenRect;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            BackColor = Color.FromArgb(32, 32, 32);
            KeyPreview = true;
            AutoScroll = false;

            canvas = new CanvasBox(img);
            canvas.Location = new Point(0, 0);
            Controls.Add(canvas);
            canvas.Tool = Tool.Rect;
            mask = withMask ? new DimMaskForm(screenRect) : null;
            FitToScreen();
        }

        public Tool CurrentTool { get { return canvas.Tool; } }

        public CanvasBox Canvas { get { return canvas; } }

        void FitToScreen()
        {
            Rectangle scr = SystemInformation.WorkingArea;
            int maxW = Math.Max(240, scr.Width - 60);
            int maxH = Math.Max(180, scr.Height - 170);
            int w = Math.Min(canvas.Image.Width, maxW);
            int h = Math.Min(canvas.Image.Height, maxH);
            bool needScroll = (canvas.Image.Width > w) || (canvas.Image.Height > h);
            AutoScroll = needScroll;
            ClientSize = new Size(w, h);
            if (!needScroll && screenRect.Width == w && screenRect.Height == h)
            {
                Location = new Point(screenRect.X, screenRect.Y);
            }
            else
            {
                Location = new Point(scr.Left + (scr.Width - Width) / 2, scr.Top + (scr.Height - Height) / 2);
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (mask != null && !mask.IsDisposed) mask.Show();
            TrayContext.Log("editor opened with dim mask: selection=" + screenRect.ToString());
            bar = new ToolbarForm(this);
            PlaceBar();
            bar.Show(this);
            BringToFront();
            Activate();
        }

        public void SetMaskVisible(bool visible)
        {
            if (mask == null || mask.IsDisposed) return;
            if (mask.Visible == visible) return;
            mask.Visible = visible;
            if (!visible) return;
            BringToFront();
        }

        void PlaceBar()
        {
            if (bar == null) return;
            Rectangle scr = Screen.FromControl(this).WorkingArea;
            int w = bar.Width;
            int h = bar.Height;
            int x = Bounds.Left;
            int y = Bounds.Bottom + 6;
            if (y + h > scr.Bottom) y = Bounds.Top - h - 6;
            if (y < scr.Top) y = scr.Bottom - h - 6;
            if (x + w > scr.Right) x = scr.Right - w - 6;
            if (x < scr.Left + 6) x = scr.Left + 6;
            bar.Location = new Point(x, y);
        }

        public void SetTool(Tool t)
        {
            canvas.CommitText();
            if (canvas.Tool != t) canvas.ClearSelection();
            canvas.Tool = t;
            if (t == Tool.Picker) canvas.PreparePicker();
        }

        public void SetTextSize(float pt)
        {
            canvas.CommitText();
            canvas.TextPt = pt;
        }

        public void SetInk(Color c, int w)
        {
            canvas.CommitText();
            // 有选中的框线 / 文字时，改的是选中对象的颜色和线宽
            if (canvas.HasSelection)
            {
                if (canvas.Ink != c) canvas.ApplyColor(c);
                if (canvas.InkWidth != w) canvas.ApplyWidth(w);
            }
            canvas.Ink = c;
            canvas.InkWidth = w;
        }

        public void DoUndo()
        {
            canvas.CommitText();
            canvas.Undo();
        }

        public void DoRecognize()
        {
            OpenAiPanel(false);
        }

        public void DoTranslate()
        {
            OpenAiPanel(true);
        }

        void OpenAiPanel(bool translate)
        {
            if (scrollBusy) return;
            if (bar != null && !bar.IsDisposed) bar.Visible = false;
            canvas.CommitText();
            Bitmap shot = canvas.Render();
            SetMaskVisible(false);
            try
            {
                using (AiPanelForm f = new AiPanelForm(shot, translate, AppConfig))
                {
                    f.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                TrayContext.Log("ai panel open failed: " + ex);
                MessageBox.Show(this, "打开识别窗口失败：" + ex.Message, "截图快存", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                if (shot != null) shot.Dispose();
                if (bar != null && !bar.IsDisposed)
                {
                    bar.Visible = true;
                    PlaceBar();
                }
                SetMaskVisible(true);
                Activate();
            }
        }

        public void SaveAs()
        {
            canvas.CommitText();
            SetMaskVisible(false);
            try
            {
                using (SaveFileDialog dlg = new SaveFileDialog())
                {
                    dlg.Title = "另存为";
                    dlg.Filter = "PNG 图片|*.png|JPEG 图片|*.jpg|位图|*.bmp";
                    dlg.FileName = DateTime.Now.ToString("截图_yyyyMMdd_HHmmss") + (ConfigFormatJpeg ? ".jpg" : ".png");
                    string dir = AppConfig != null ? AppConfig.ResolveSaveFolder() : Environment.GetFolderPath(Environment.SpecialFolder.MyPictures);
                    dlg.InitialDirectory = dir;
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        try
                        {
                            using (Bitmap outp = canvas.Render())
                            {
                                SaveBitmapTo(outp, dlg.FileName);
                            }
                            History.Record(dlg.FileName);
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(this, "保存失败：" + ex.Message, "截图快存", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }
                }
            }
            finally
            {
                SetMaskVisible(true);
            }
            Activate();
        }

        public Config AppConfig;

        bool ConfigFormatJpeg
        {
            get { return AppConfig != null && AppConfig.IsJpeg(); }
        }

        public static void SaveBitmapTo(Bitmap bmp, string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".jpg" || ext == ".jpeg")
            {
                ImageCodecInfo codec = Engine.GetEncoder(ImageFormat.Jpeg);
                EncoderParameters ps = new EncoderParameters(1);
                ps.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 92L);
                using (Bitmap flat = new Bitmap(bmp.Width, bmp.Height, PixelFormat.Format24bppRgb))
                {
                    using (Graphics g = Graphics.FromImage(flat))
                    {
                        g.Clear(Color.White);
                        g.DrawImageUnscaled(bmp, 0, 0);
                    }
                    flat.Save(path, codec, ps);
                }
            }
            else if (ext == ".bmp") bmp.Save(path, ImageFormat.Bmp);
            else bmp.Save(path, ImageFormat.Png);
        }

        public void DoScrollCapture()
        {
            if (scrollBusy) return;
            if (screenRect.Width < 20 || screenRect.Height < 20)
            {
                MessageBox.Show("这张图是从历史记录重新打开的，已经不在屏幕上，没法再做滚动截图。\r\n\r\n要拼长图请重新框选屏幕上正在滚动的那个区域。",
                    "截图快存", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            scrollBusy = true;
            canvas.CommitText();
            try
            {
                Visible = false;
                if (mask != null && mask.Visible) mask.Visible = false;
                if (bar != null) bar.Visible = false;
                Thread.Sleep(240);

                int maxShots = Math.Max(60, AppConfig != null ? AppConfig.scrollFrames : 20);
                Bitmap cur = null;       // 当前已拼好的长图
                int totalFrames = 0;     // 累计屏数（续拍时累加）
                string note = "";

                while (true)
                {
                    int frames = 0;
                    Bitmap got = null;
                    ScrollHintForm hint = new ScrollHintForm(screenRect);
                    try
                    {
                        hint.Show();
                        Application.DoEvents();
                        int baseFrames = cur == null ? 0 : Math.Max(1, totalFrames);
                        got = Engine.ScrollCaptureManual(screenRect, maxShots, out frames,
                            delegate(int f, int h)
                            {
                                hint.SetProgress(baseFrames + f, h);
                                Application.DoEvents();
                            }, cur);
                    }
                    finally
                    {
                        if (!hint.IsDisposed) hint.Close();
                    }

                    if (got == null && cur == null)
                    {
                        MessageBox.Show("滚动截图没采到内容：需要你自己用鼠标滚轮滚动选区里的页面。\r\n\r\n用法：点卷轴后把鼠标移到选区里，用滚轮往下滚，程序会自动拼接；停手后会弹预览让你确认。", "截图快存", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    if (got == null)
                    {
                        TrayContext.Log("scroll resume: no new content, frames stay " + totalFrames);
                        note = "这次没有采到新内容（滚轮没滚动？），长图仍是上一次的结果";
                    }
                    else
                    {
                        bool resumed = cur != null;
                        if (cur != null) cur.Dispose();
                        cur = got;
                        totalFrames = resumed ? totalFrames + Math.Max(1, frames - 1) : frames;
                        note = "";
                    }

                    int choice;
                    using (ScrollConfirmForm cf = new ScrollConfirmForm(cur, Math.Max(1, totalFrames), note))
                    {
                        cf.ShowDialog();
                        choice = cf.Choice;
                    }
                    TrayContext.Log("scroll confirm: choice=" + choice + " frames=" + totalFrames + " height=" + cur.Height);

                    if (choice == 0) break;
                    if (choice == 1) { note = ""; continue; }         // 继续滚动：拿当前长图当底继续接
                    if (choice == 2)                                  // 重新开始
                    {
                        cur.Dispose();
                        cur = null;
                        totalFrames = 0;
                        note = "";
                        continue;
                    }
                    cur.Dispose();
                    TrayContext.Log("scroll capture cancelled at confirm");
                    return;
                }

                if (cur != null && AppConfig != null && AppConfig.trimScroll)
                {
                    int t, b, l, r;
                    Bitmap trimmed = Engine.TrimWhiteBorders(cur, out t, out b, out l, out r);
                    if (trimmed != cur)
                    {
                        TrayContext.Log("scroll trim white: " + cur.Width + "x" + cur.Height + " -> "
                            + trimmed.Width + "x" + trimmed.Height
                            + " (top=" + t + " bottom=" + b + " left=" + l + " right=" + r + ")");
                        cur.Dispose();
                        cur = trimmed;
                    }
                    else
                    {
                        TrayContext.Log("scroll trim white: nothing to trim");
                    }
                }

                TrayContext.Log("scroll capture done: frames=" + totalFrames + " size=" + cur.Width + "x" + cur.Height);
                canvas.SetImage(cur);
                FitToScreen();
                PlaceBar();
                if (Engine.LastScrollHadGap)
                    MessageBox.Show("长图已经拼好，但其中有一处因为滚动太快被跳过了（那块内容没进长图）。\r\n\r\n想拼完整的话，重新点卷轴，滚动时慢一点、连续地滚即可。", "截图快存", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                TrayContext.Log("scroll capture error: " + ex.ToString());
                MessageBox.Show("滚动截图出错：" + ex.Message, "截图快存", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                Visible = true;
                if (mask != null && !mask.IsDisposed) mask.Visible = true;
                if (bar != null) bar.Visible = true;
                Activate();
                scrollBusy = false;
            }
        }

        public void Done()
        {
            canvas.CommitText();
            Output = canvas.Render();
            Cancelled = false;
            Close();
        }

        // 贴图：把当前（含标注）的画面钉到屏幕上，不落地文件
        public void DoPin()
        {
            if (canvas == null || canvas.Image == null) return;
            canvas.CommitText();
            Bitmap shot = canvas.Render();
            PinForm pin = new PinForm(shot);
            pin.Show();
            pin.Activate();
            Cancelled = true;   // 贴图不保存文件，保持「未保存」状态
            Close();
        }

        public void CancelAndClose()
        {
            Cancelled = true;
            Close();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (bar != null && !bar.IsDisposed) bar.Close();
            if (mask != null && !mask.IsDisposed) mask.Close();
            base.OnFormClosing(e);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape) { CancelAndClose(); return; }
            if (e.Control && e.KeyCode == Keys.Z) { DoUndo(); return; }
            if (e.Control && e.KeyCode == Keys.S) { SaveAs(); return; }
            if (e.Control && e.KeyCode == Keys.Enter) { Done(); return; }
            // 复制 / 粘贴标注：选中了框线或文字才走这条路，没选中就留给默认处理
            if (e.Control && e.KeyCode == Keys.C)
            {
                if (canvas.CopySelected()) { e.SuppressKeyPress = true; return; }
            }
            if (e.Control && e.KeyCode == Keys.V)
            {
                if (canvas.PasteClip()) { e.SuppressKeyPress = true; return; }
            }
            if (e.KeyCode == Keys.Delete || e.KeyCode == Keys.Back)
            {
                if (canvas.DeleteSelected()) { e.SuppressKeyPress = true; return; }
            }
            base.OnKeyDown(e);
        }
    }

    static class Engine
    {
        public static Bitmap CaptureRect(Rectangle screenRect)
        {
            Bitmap bmp = new Bitmap(screenRect.Width, screenRect.Height, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.CopyFromScreen(screenRect.Left, screenRect.Top, 0, 0, bmp.Size, CopyPixelOperation.SourceCopy);
            }
            return bmp;
        }

        // 枚举屏幕上可见的顶层窗口（按 Z 序从上到下），用于框选时整窗吸附
        public static List<Rectangle> EnumTopWindows()
        {
            List<Rectangle> list = new List<Rectangle>();
            Rectangle vs = SystemInformation.VirtualScreen;
            int myPid = System.Diagnostics.Process.GetCurrentProcess().Id;
            try
            {
                Native.EnumWindows(delegate(IntPtr h, IntPtr l)
                {
                    try
                    {
                        if (!Native.IsWindowVisible(h)) return true;
                        if (Native.IsIconic(h)) return true;
                        if (Native.GetAncestor(h, Native.GA_ROOT) != h) return true;
                        int ex = Native.GetWindowLong(h, Native.GWL_EXSTYLE);
                        if ((ex & Native.WS_EX_TOOLWINDOW) != 0) return true;
                        if (Native.GetWindowTextLength(h) <= 0) return true;
                        uint pid;
                        Native.GetWindowThreadProcessId(h, out pid);
                        if ((int)pid == myPid) return true;

                        StringBuilder sb = new StringBuilder(96);
                        Native.GetClassName(h, sb, sb.Capacity);
                        string cls = sb.ToString();
                        // 桌面、任务栏这些不算“窗口”
                        if (cls == "Progman" || cls == "WorkerW" || cls == "Shell_TrayWnd"
                            || cls == "Shell_SecondaryTrayWnd" || cls == "NotifyIconOverflowWindow"
                            || cls == "Windows.UI.Core.CoreWindow")
                            return true;

                        Native.RECT r;
                        int hr = Native.DwmGetWindowAttribute(h, Native.DWMWA_EXTENDED_FRAME_BOUNDS,
                            out r, Marshal.SizeOf(typeof(Native.RECT)));
                        if (hr != 0)
                        {
                            if (!Native.GetWindowRect(h, out r)) return true;
                        }
                        Rectangle rc = Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
                        rc.Intersect(vs);
                        if (rc.Width < 40 || rc.Height < 30) return true;
                        list.Add(rc);
                    }
                    catch { }
                    return true;
                }, IntPtr.Zero);
            }
            catch (Exception ex)
            {
                TrayContext.Log("enum windows failed: " + ex.Message);
            }
            return list;
        }

        public static Rectangle SelectRegion(Config cfg)
        {
            Rectangle vs = SystemInformation.VirtualScreen;
            Rectangle result = Rectangle.Empty;
            bool ok = false;
            // 放大镜要有真实像素可用：先把整块桌面抓下来，再弹半透明遮罩（否则抓到的是压暗后的画面）
            Bitmap desk = null;
            try { desk = CaptureRect(vs); }
            catch (Exception ex) { TrayContext.Log("desk pre-capture failed: " + ex.Message); }
            // 窗口矩形也必须在弹出遮罩之前取，否则遮罩自己会被算进去
            List<Rectangle> wins = EnumTopWindows();
            TrayContext.Log("select region: windows=" + wins.Count);
            bool split = cfg != null && cfg.splitMonitorSelect;
            using (SnipOverlay f = new SnipOverlay(desk, wins, split))
            {
                f.ShowDialog();
                if (!f.Cancelled)
                {
                    result = f.Result;
                    ok = true;
                }
                else
                {
                    result = Rectangle.Empty;
                }
            }
            if (desk != null) desk.Dispose();
            if (!ok) return Rectangle.Empty;
            return new Rectangle(vs.Left + result.X, vs.Top + result.Y, result.Width, result.Height);
        }

        public static string SaveImage(Config cfg, Bitmap bmp)
        {
            string dir = cfg.ResolveSaveFolder();
            string baseName = DateTime.Now.ToString(cfg.fileNamePattern);
            string ext = cfg.IsJpeg() ? ".jpg" : ".png";
            string path = Path.Combine(dir, baseName + ext);
            int n = 2;
            while (File.Exists(path))
            {
                path = Path.Combine(dir, baseName + "_" + n + ext);
                n++;
            }
            EditorForm.SaveBitmapTo(bmp, path);
            History.Record(path);
            return path;
        }

        public static ImageCodecInfo GetEncoder(ImageFormat format)
        {
            ImageCodecInfo[] codecs = ImageCodecInfo.GetImageEncoders();
            foreach (ImageCodecInfo c in codecs)
            {
                if (c.FormatID == format.Guid) return c;
            }
            return null;
        }

        public static void PutOnClipboard(Bitmap bmp, string path)
        {
            DataObject d = new DataObject();
            d.SetData(DataFormats.Bitmap, true, bmp);
            d.SetData(DataFormats.FileDrop, true, new string[] { path });
            for (int i = 0; i < 6; i++)
            {
                try
                {
                    Clipboard.SetDataObject(d, true, 10, 150);
                    return;
                }
                catch
                {
                    Thread.Sleep(120);
                }
            }
        }

        // ---------- 滚动截图 ----------

        public static Bitmap ScrollCapture(Rectangle rect, int maxFrames, out int frameCount)
        {
            frameCount = 0;
            if (rect.Width < 20 || rect.Height < 20) return null;

            Native.POINT oldPos;
            Native.GetCursorPos(out oldPos);
            Native.SetCursorPos(rect.Left + rect.Width / 2, rect.Top + rect.Height / 2);
            Thread.Sleep(150);

            Bitmap result = null;
            Bitmap last = null;
            try
            {
                result = CaptureRect(rect);
                last = new Bitmap(result);
                frameCount = 1;

                for (int i = 1; i < maxFrames; i++)
                {
                    WheelStep(2);
                    Thread.Sleep(380);
                    Bitmap next = CaptureRect(rect);
                    int shift = EstimateShift(last, next);
                    if (shift < 8)
                    {
                        WheelStep(2);
                        Thread.Sleep(380);
                        Bitmap retry = CaptureRect(rect);
                        int shift2 = EstimateShift(last, retry);
                        next.Dispose();
                        if (shift2 < 8)
                        {
                            retry.Dispose();
                            break;
                        }
                        next = retry;
                        shift = shift2;
                    }
                    if (shift >= next.Height - 6)
                    {
                        next.Dispose();
                        break;
                    }
                    Bitmap merged = new Bitmap(result.Width, result.Height + shift, PixelFormat.Format32bppArgb);
                    using (Graphics g = Graphics.FromImage(merged))
                    {
                        g.DrawImageUnscaled(result, 0, 0);
                        g.DrawImage(next,
                            new Rectangle(0, result.Height, result.Width, shift),
                            new Rectangle(0, next.Height - shift, next.Width, shift),
                            GraphicsUnit.Pixel);
                    }
                    result.Dispose();
                    result = merged;
                    last.Dispose();
                    last = next;
                    frameCount++;
                }

                if (frameCount < 2)
                {
                    result.Dispose();
                    return null;
                }
                return result;
            }
            finally
            {
                if (last != null) last.Dispose();
                Native.SetCursorPos(oldPos.X, oldPos.Y);
            }
        }

        // 要拼进去的那一段，是不是结果末尾已经有的内容（防止内容重复两遍）
        static double TailDiff(Bitmap result, Bitmap cur, int shift)
        {
            int rTop = result.Height - shift;
            if (rTop < 0) return 999;
            int w = cur.Width;
            int xs = Math.Max(1, w / 100);
            long sum = 0;
            long cnt = 0;
            for (int y = 0; y < shift; y += 2)
            {
                int ya = rTop + y;
                int yb = cur.Height - shift + y;
                if (ya < 0 || ya >= result.Height || yb < 0 || yb >= cur.Height) continue;
                for (int x = 0; x < w; x += xs)
                {
                    Color ca = result.GetPixel(x, ya);
                    Color cb = cur.GetPixel(x, yb);
                    sum += Math.Abs(ca.R - cb.R) + Math.Abs(ca.G - cb.G) + Math.Abs(ca.B - cb.B);
                    cnt += 3;
                }
            }
            if (cnt == 0) return 999;
            return (double)sum / cnt;
        }

        static int LastAppendHint = 0;
        public static bool LastScrollHadGap = false;

        // 找出两帧之间“完全没变化”的底部行数：这类行是滚动条、固定工具条等界面元素，
        // 不能参与拼接，否则每接一次就会把这条固定元素复制进长图里。
        static int StaticBottomRows(Bitmap a, Bitmap b)
        {
            int rw, rh, cw, ch;
            byte[] ga = Gray(a, out rw, out rh);
            byte[] gb = Gray(b, out cw, out ch);
            int w = Math.Min(rw, cw);
            int h = Math.Min(rh, ch);
            if (w < 8 || h < 40) return 0;
            int xs = Math.Max(1, w / 120);
            int maxCheck = Math.Min(h / 3, 200);
            int sb = 0;
            for (int y = h - 1; y >= h - maxCheck; y--)
            {
                int oa = y * rw;
                int ob = y * cw;
                long sum = 0;
                int cnt = 0;
                long vsum = 0;
                int mean = 0;
                for (int x = 0; x < w; x += xs)
                {
                    int va = ga[oa + x];
                    sum += Math.Abs(va - gb[ob + x]);
                    vsum += va;
                    cnt++;
                }
                if (cnt == 0) break;
                mean = (int)(vsum / cnt);
                if ((double)sum / cnt > 0.6) break;
                // 纯白/纯色行不算固定元素，避免误裁掉正文里的空白
                long dev = 0;
                for (int x = 0; x < w; x += xs) dev += Math.Abs(ga[oa + x] - mean);
                if ((double)dev / cnt < 3.0) break;
                sb++;
            }
            return sb;
        }

        // 把当前帧的一条横带，在已拼接结果里找它对应出现的位置，返回最小代价；
        // near 收集所有“几乎同样好”的位置（周期性内容会出现多个候选）。
        static double MatchBand(byte[] res, int rw, int rh, byte[] cur, int cw, int ch,
            int bandTop, int bandH, int xs, List<int> near)
        {
            if (bandTop + bandH > ch) return 999;
            int from = Math.Max(0, rh - ch);
            int to = rh - bandH;
            if (to < from) return 999;

            int n = to - from + 1;
            double[] cs = new double[n];
            double min = double.MaxValue;
            for (int y = to; y >= from; y--)
            {
                long sum = 0;
                int cnt = 0;
                for (int b = 0; b < bandH; b += 2)
                {
                    int r0 = (y + b) * rw;
                    int c0 = (bandTop + b) * cw;
                    for (int x = 0; x < cw; x += xs)
                    {
                        sum += Math.Abs(res[r0 + x] - cur[c0 + x]);
                        cnt++;
                    }
                }
                if (cnt == 0) continue;
                double c = (double)sum / cnt;
                cs[y - from] = c;
                if (c < min) min = c;
            }
            if (min > 998) return 999;
            for (int y = from; y <= to; y++)
                if (cs[y - from] <= min + 0.6) near.Add(y);
            return min;
        }

        // 判断这一帧相对“已拼接结果”需要新增多少行；0 表示没有新内容
        static int RowsToAppend(Bitmap result, Bitmap cur, out double matchCost)
        {
            bool dummy;
            return RowsToAppend(result, cur, out matchCost, out dummy);
        }

        // noOverlap=true 表示这一帧跟已拼内容完全对不上（滚动过快，中间缺了一段）
        static int RowsToAppend(Bitmap result, Bitmap cur, out double matchCost, out bool noOverlap)
        {
            matchCost = 999;
            noOverlap = false;
            int w = cur.Width;
            int h = cur.Height;
            int T = result.Height;
            if (w < 24 || h < 80 || T < 80) return 0;

            int rw, rh, cw, ch;
            byte[] res = Gray(result, out rw, out rh);
            byte[] cg = Gray(cur, out cw, out ch);
            int xs = Math.Max(1, cw / 100);
            int bandH = Math.Min(220, Math.Max(20, h / 2));

            int bestM = -1;
            double bestCost = double.MaxValue;
            List<int> bestNear = null;
            int bestTop = 0;
            int[] tops = new int[] { h / 6, h / 3, h / 2 };
            for (int i = 0; i < tops.Length; i++)
            {
                List<int> near = new List<int>();
                double cost = MatchBand(res, rw, rh, cg, cw, ch, tops[i], bandH, xs, near);
                if (near.Count == 0) continue;
                if (cost < bestCost - 0.3)
                {
                    bestCost = cost;
                    bestNear = near;
                    bestTop = tops[i];
                }
            }
            matchCost = bestCost;
            if (bestNear == null || bestCost > 9.0)
            {
                noOverlap = true;
                return 0;
            }

            // 横带在结果里出现的位置 m 对应内容位置 S+bestTop（S 为当前滚动量），
            // 所以这一帧覆盖的是 [m-bestTop, m-bestTop+h)，相对结果多出来的行数就是后者减去 T。
            int hint = LastAppendHint > 0 ? LastAppendHint : Math.Max(16, h / 10);
            int chosen = -1;
            int bestDelta = int.MaxValue;
            for (int i = 0; i < bestNear.Count; i++)
            {
                int a = bestNear[i] - bestTop + h - T;
                if (a < 6 || a > h - 16) continue;
                int d = Math.Abs(a - hint);
                if (d < bestDelta)
                {
                    bestDelta = d;
                    chosen = a;
                }
            }
            if (chosen < 0) return 0;
            bestM = chosen;
            LastAppendHint = chosen;
            return bestM;
        }

        public static Bitmap ScrollCaptureManual(Rectangle rect, int maxFrames, out int frameCount, Action<int, int> onProgress)
        {
            return ScrollCaptureManual(rect, maxFrames, out frameCount, onProgress, null);
        }

        // seed != null：在已拼好的长图上继续追加（"继续滚动"），seed 不会被释放
        public static Bitmap ScrollCaptureManual(Rectangle rect, int maxFrames, out int frameCount, Action<int, int> onProgress, Bitmap seed)
        {
            frameCount = 0;
            if (rect.Width < 20 || rect.Height < 20) return null;
            LastAppendHint = 0;
            LastScrollHadGap = false;

            const int interval = 90;
            int maxShots = Math.Max(2, maxFrames);
            bool resumed = seed != null;

            Bitmap result = resumed ? new Bitmap(seed) : CaptureRect(rect);
            if (result == null) return null;
            frameCount = 1;
            if (onProgress != null) onProgress(frameCount, result.Height);

            bool staticKnown = resumed;      // 续拍时底部固定区已经在上一轮裁掉了，不再重复裁
            int staticBottom = 0;
            int idle = 0;
            int waited = 0;
            try
            {
                while (frameCount < maxShots)
                {
                    Thread.Sleep(interval);
                    waited += interval;
                    if (onProgress != null) onProgress(frameCount, result.Height);

                    Bitmap next = CaptureRect(rect);
                    if (!staticKnown)
                    {
                        staticKnown = true;
                        staticBottom = StaticBottomRows(result, next);
                        if (staticBottom > 0)
                        {
                            TrayContext.Log("scroll: 底部固定区域 " + staticBottom + " 行，已排除");
                            Bitmap cut = new Bitmap(result.Width, Math.Max(10, result.Height - staticBottom), PixelFormat.Format32bppArgb);
                            using (Graphics gc = Graphics.FromImage(cut)) gc.DrawImageUnscaled(result, 0, 0);
                            result.Dispose();
                            result = cut;
                        }
                    }

                    int effH = next.Height - staticBottom;
                    Bitmap usable = next;
                    if (staticBottom > 0)
                    {
                        usable = new Bitmap(next.Width, effH, PixelFormat.Format32bppArgb);
                        using (Graphics gu = Graphics.FromImage(usable))
                            gu.DrawImage(next, new Rectangle(0, 0, next.Width, effH),
                                new Rectangle(0, 0, next.Width, effH), GraphicsUnit.Pixel);
                    }

                    double cost;
                    bool noOverlap;
                    int append = RowsToAppend(result, usable, out cost, out noOverlap);
                    if (append >= 6)
                    {
                        Bitmap merged = new Bitmap(result.Width, result.Height + append, PixelFormat.Format32bppArgb);
                        using (Graphics g = Graphics.FromImage(merged))
                        {
                            g.DrawImageUnscaled(result, 0, 0);
                            g.DrawImage(usable,
                                new Rectangle(0, result.Height, result.Width, append),
                                new Rectangle(0, effH - append, usable.Width, append),
                                GraphicsUnit.Pixel);
                        }
                        result.Dispose();
                        result = merged;
                        frameCount++;
                        idle = 0;
                        TrayContext.Log("scroll frame " + frameCount + " append=" + append
                            + " cost=" + cost.ToString("F2") + " height=" + result.Height);
                    }
                    else
                    {
                        if (noOverlap && frameCount > 1)
                        {
                            LastScrollHadGap = true;
                            TrayContext.Log("scroll gap: frame doesn't overlap, cost=" + cost.ToString("F2"));
                        }
                        idle += interval;
                        if (frameCount > 1 && idle >= 1600)
                        {
                            TrayContext.Log("scroll stop: no new rows for " + idle + "ms, cost=" + cost.ToString("F2"));
                            if (usable != next) usable.Dispose();
                            next.Dispose();
                            break;
                        }
                        if (waited > 15000)
                        {
                            if (usable != next) usable.Dispose();
                            next.Dispose();
                            break;
                        }
                    }
                    if (usable != next) usable.Dispose();
                    next.Dispose();
                }

                if (frameCount < 2)
                {
                    result.Dispose();
                    return null;
                }
                return result;
            }
            catch
            {
                result.Dispose();
                throw;
            }
        }

        // 长截图裁白边：从四边往里裁掉整行/整列都是近白色的部分（最多各裁 1/3，避免裁过头）
        public static Bitmap TrimWhiteBorders(Bitmap src, out int top, out int bottom, out int left, out int right)
        {
            top = bottom = left = right = 0;
            if (src == null) return src;
            int w = src.Width, h = src.Height;
            if (w < 40 || h < 40) return src;

            BitmapData bd = src.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            int stride = bd.Stride;
            byte[] buf = new byte[stride * h];
            try { Marshal.Copy(bd.Scan0, buf, 0, buf.Length); }
            finally { src.UnlockBits(bd); }

            int maxV = h / 3, maxH = w / 3;
            while (top < maxV && whiteRow(buf, stride, w, top)) top++;
            while (bottom < maxV && whiteRow(buf, stride, w, h - 1 - bottom)) bottom++;
            while (left < maxH && whiteCol(buf, stride, h, left)) left++;
            while (right < maxH && whiteCol(buf, stride, h, w - 1 - right)) right++;

            if (top + bottom + left + right == 0) return src;
            Rectangle r = new Rectangle(left, top, w - left - right, h - top - bottom);
            if (r.Width < 40 || r.Height < 40)
            {
                top = bottom = left = right = 0;
                return src;
            }
            Bitmap dst = new Bitmap(r.Width, r.Height, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(dst))
                g.DrawImage(src, new Rectangle(0, 0, r.Width, r.Height), r, GraphicsUnit.Pixel);
            return dst;
        }

        static bool whiteRow(byte[] buf, int stride, int w, int y)
        {
            int row = y * stride;
            int tot = 0, white = 0;
            for (int x = 0; x < w; x += 4)
            {
                int o = row + x * 4;
                if (buf[o] >= 246 && buf[o + 1] >= 246 && buf[o + 2] >= 246) white++;
                tot++;
            }
            return tot > 0 && white >= tot * 0.99;
        }

        static bool whiteCol(byte[] buf, int stride, int h, int x)
        {
            int tot = 0, white = 0;
            for (int y = 0; y < h; y += 4)
            {
                int o = y * stride + x * 4;
                if (buf[o] >= 246 && buf[o + 1] >= 246 && buf[o + 2] >= 246) white++;
                tot++;
            }
            return tot > 0 && white >= tot * 0.99;
        }

        static void WheelStep(int notches)
        {
            for (int k = 0; k < notches; k++)
            {
                Native.mouse_event(Native.MOUSEEVENTF_WHEEL, 0, 0, -120, UIntPtr.Zero);
                Thread.Sleep(70);
            }
        }

        static byte[] Gray(Bitmap bmp, out int w, out int h)
        {
            w = bmp.Width;
            h = bmp.Height;
            BitmapData bd = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            byte[] data = new byte[w * h];
            try
            {
                int stride = bd.Stride;
                byte[] row = new byte[stride];
                for (int y = 0; y < h; y++)
                {
                    Marshal.Copy(bd.Scan0 + y * stride, row, 0, stride);
                    for (int x = 0; x < w; x++)
                    {
                        int i = x * 4;
                        data[y * w + x] = (byte)((row[i] + row[i + 1] + row[i + 2]) / 3);
                    }
                }
            }
            finally
            {
                bmp.UnlockBits(bd);
            }
            return data;
        }

        // 每行的“细节强度”= 该行与上一行的平均灰度差；平坦区域权重为 0，
        // 这样匹配时只由文字/线条这些真正有内容的位置决定，避免被大片纯色或渐变带偏。
        static float[] RowWeight(byte[] g, int w, int h, int xStep)
        {
            float[] p = new float[h];
            for (int y = 1; y < h; y++)
            {
                long sum = 0;
                int cnt = 0;
                int r0 = (y - 1) * w;
                int r1 = y * w;
                for (int x = 0; x < w; x += xStep)
                {
                    sum += Math.Abs(g[r1 + x] - g[r0 + x]);
                    cnt++;
                }
                p[y] = cnt == 0 ? 0f : (float)((double)sum / cnt);
            }
            if (h > 1) p[0] = p[1];
            for (int y = 0; y < h; y++) if (p[y] < 1f) p[y] = 0f;
            return p;
        }

        static double ShiftCost(byte[] a, byte[] b, int w, int h, float[] wgt, int s, int xStep, int yStep)
        {
            double sum = 0, wsum = 0;
            for (int y = 0; y < h - s; y += yStep)
            {
                float wt = wgt[y];
                if (wt <= 0.2f) continue;
                int r0 = y * w;
                int r1 = (y + s) * w;
                long sad = 0;
                int cnt = 0;
                for (int x = 0; x < w; x += xStep)
                {
                    sad += Math.Abs(a[r0 + x] - b[r1 + x]);
                    cnt++;
                }
                if (cnt == 0) continue;
                sum += wt * ((double)sad / cnt);
                wsum += wt;
            }
            if (wsum <= 0) return double.MaxValue;
            return sum / wsum;
        }

        // 返回“内容上移了多少像素”，0 表示画面没动或无法确信
        static int EstimateShift(Bitmap prev, Bitmap next)
        {
            if (prev.Width != next.Width || prev.Height != next.Height) return 0;
            int w, h;
            byte[] a = Gray(prev, out w, out h);
            byte[] b = Gray(next, out w, out h);
            if (h < 96 || w < 32) return 0;

            int xStep = Math.Max(1, w / 120);
            float[] wgt = RowWeight(a, w, h, xStep);
            double wsum = 0;
            for (int y = 0; y < h; y++) wsum += wgt[y];
            if (wsum < h * 0.6) return 0; // 几乎全是平坦区域，认不出位移

            int maxS = Math.Min(h - 60, (int)(h * 0.75));
            if (maxS < 8) return 0;

            double best = double.MaxValue;
            int bestS = 0;
            for (int s = 2; s <= maxS; s += 4)
            {
                if (OverlapWeight(wgt, h, s) < 0.3) continue;
                double c = ShiftCost(a, b, w, h, wgt, s, xStep, 3);
                if (c < best) { best = c; bestS = s; }
            }
            if (bestS == 0) return 0;

            double best2 = double.MaxValue;
            int fine = bestS;
            for (int s = Math.Max(2, bestS - 4); s <= Math.Min(maxS, bestS + 4); s++)
            {
                if (OverlapWeight(wgt, h, s) < 0.3) continue;
                double c = ShiftCost(a, b, w, h, wgt, s, xStep, 1);
                if (c < best2) { best2 = c; fine = s; }
            }

            // 置信度门槛：匹配得不够好就当“没滚动”，宁可少拼一帧也不要拼错
            if (best2 > 9.0) return 0;
            return fine;
        }

        static double OverlapWeight(float[] wgt, int h, int s)
        {
            double tot = 0, ov = 0;
            for (int y = 0; y < h; y++) tot += wgt[y];
            if (tot <= 0) return 0;
            for (int y = 0; y < h - s; y++) ov += wgt[y];
            return ov / tot;
        }
    }

    // 截图历史：记最近保存的 20 个文件路径，存在 config.ini 旁边的 history.txt
    static class History
    {
        static string dir;
        public const int Max = 20;

        public static void Init(string cfgPath)
        {
            try
            {
                dir = Path.GetDirectoryName(Path.GetFullPath(cfgPath));
            }
            catch
            {
                dir = AppDomain.CurrentDomain.BaseDirectory;
            }
            if (dir == null || dir.Length == 0) dir = AppDomain.CurrentDomain.BaseDirectory;
        }

        static string FilePath
        {
            get { return Path.Combine(dir, "history.txt"); }
        }

        public static List<string> Load()
        {
            List<string> list = new List<string>();
            try
            {
                if (dir == null || !File.Exists(FilePath)) return list;
                string[] lines = File.ReadAllLines(FilePath, Encoding.UTF8);
                foreach (string raw in lines)
                {
                    string p = raw.Trim();
                    if (p.Length == 0) continue;
                    if (!File.Exists(p)) continue;   // 文件被删了就不再列出来
                    bool dup = false;
                    for (int i = 0; i < list.Count; i++)
                        if (string.Equals(list[i], p, StringComparison.OrdinalIgnoreCase)) { dup = true; break; }
                    if (dup) continue;
                    list.Add(p);
                    if (list.Count >= Max) break;
                }
            }
            catch (Exception ex) { TrayContext.Log("history load failed: " + ex.Message); }
            return list;
        }

        public static void Record(string path)
        {
            try
            {
                if (dir == null || path == null || path.Trim().Length == 0) return;
                string full;
                try { full = Path.GetFullPath(path); }
                catch { full = path; }
                List<string> list = Load();
                for (int i = list.Count - 1; i >= 0; i--)
                    if (string.Equals(list[i], full, StringComparison.OrdinalIgnoreCase)) list.RemoveAt(i);
                list.Insert(0, full);
                while (list.Count > Max) list.RemoveAt(list.Count - 1);
                StringBuilder sb = new StringBuilder();
                foreach (string p in list) sb.AppendLine(p);
                File.WriteAllText(FilePath, sb.ToString(), new UTF8Encoding(false));
            }
            catch (Exception ex) { TrayContext.Log("history record failed: " + ex.Message); }
        }

        public static void Clear()
        {
            try
            {
                if (dir != null && File.Exists(FilePath)) File.Delete(FilePath);
            }
            catch (Exception ex) { TrayContext.Log("history clear failed: " + ex.Message); }
        }
    }

    // 关于：项目简介 + 仓库地址 + 作者
    class AboutForm : Form
    {
        public const string AppName = "SnapPaste · 截图快存";
        public const string AppVersion = "v1.3.1";
        public const string RepoUrl = "https://github.com/penjw/snap-paste";
        public const string Author = "penjw";

        Label status;

        public AboutForm()
        {
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            Text = "关于 " + AppName;
            ClientSize = new Size(600, 486);
            BackColor = Color.FromArgb(30, 30, 30);
            ForeColor = Color.White;
            Font = new Font("Microsoft YaHei", 9f);

            Panel logo = new Panel();
            logo.Location = new Point(28, 24);
            logo.Size = new Size(64, 64);
            logo.Paint += delegate(object s, PaintEventArgs e) { DrawLogo(e.Graphics, 64); };
            Controls.Add(logo);

            Label t = new Label();
            t.AutoSize = true;
            t.Location = new Point(108, 26);
            t.Font = new Font("Microsoft YaHei", 15f, FontStyle.Bold);
            t.Text = AppName;
            Controls.Add(t);

            Label v = new Label();
            v.AutoSize = true;
            v.Location = new Point(112, 62);
            v.ForeColor = Color.FromArgb(0, 200, 160);
            v.Font = new Font("Consolas", 10f);
            v.Text = AppVersion + "　·　MIT License";
            Controls.Add(v);

            Label desc = new Label();
            desc.AutoSize = false;
            desc.Location = new Point(28, 104);
            desc.Size = new Size(544, 62);
            desc.ForeColor = Color.FromArgb(210, 210, 210);
            desc.Text = "常驻托盘的 Windows 截图小工具：全局快捷键框选、复制图片直接存成文件、"
                + "截图后标注编辑、滚动长图拼接、调大模型识别文字与翻译。\r\n"
                + "单个 exe、无需安装运行库，配置全部走设置窗口。";
            Controls.Add(desc);

            Label caps = new Label();
            caps.AutoSize = false;
            caps.Location = new Point(28, 174);
            caps.Size = new Size(544, 132);
            caps.ForeColor = Color.FromArgb(185, 185, 185);
            caps.Text = "主要功能\r\n"
                + "· 框选截图（带放大镜、方向键微调、窗口自动识别、延时 3/5/10 秒）\r\n"
                + "· 剪贴板里的图片一键落盘，之后 Ctrl+V 贴出来的就是文件\r\n"
                + "· 标注：矩形、椭圆、箭头、画笔、高亮、马赛克、文字、序号、取色器\r\n"
                + "　（框线可拖动挪位、可再选中改色改粗细、可复制粘贴）\r\n"
                + "· 滚动长图自动拼接（可续拍、可重来、自动裁白边）、贴图对照、最近截图\r\n"
                + "· 大模型识别文字 / 翻译，支持本机 ollama 离线跑";
            Controls.Add(caps);

            Panel line = new Panel();
            line.Location = new Point(28, 316);
            line.Size = new Size(544, 1);
            line.BackColor = Color.FromArgb(60, 60, 60);
            Controls.Add(line);

            AddInfoRow("项目地址", RepoUrl, 330);
            AddInfoRow("作者 ID", Author + "（GitHub）", 360);
            AddInfoRow("许可证", "MIT License", 390);

            status = new Label();
            status.AutoSize = false;
            status.Location = new Point(28, 420);
            status.Size = new Size(280, 24);
            status.ForeColor = Color.FromArgb(160, 160, 160);
            status.Text = "";
            Controls.Add(status);

            AddButton("打开项目主页", 210, 442, 140, Color.FromArgb(0, 150, 110), delegate
            {
                try
                {
                    System.Diagnostics.Process.Start(RepoUrl);
                    status.Text = "已在浏览器中打开项目主页";
                }
                catch (Exception ex)
                {
                    status.Text = "打开失败：" + ex.Message;
                    TrayContext.Log("about open url failed: " + ex.Message);
                }
            });
            AddButton("复制地址", 358, 442, 100, Color.FromArgb(58, 58, 58), delegate
            {
                try
                {
                    Clipboard.SetText(RepoUrl);
                    status.Text = "项目地址已复制";
                }
                catch (Exception ex)
                {
                    status.Text = "复制失败：" + ex.Message;
                }
            });
            AddButton("关闭", 466, 442, 100, Color.FromArgb(58, 58, 58), delegate { Close(); });
        }

        void AddInfoRow(string key, string val, int y)
        {
            Label k = new Label();
            k.AutoSize = true;
            k.Location = new Point(28, y);
            k.ForeColor = Color.FromArgb(140, 140, 140);
            k.Text = key;
            Controls.Add(k);

            Label v = new Label();
            v.AutoSize = true;
            v.Location = new Point(104, y);
            v.ForeColor = Color.White;
            v.Text = val;
            Controls.Add(v);
        }

        void AddButton(string txt, int x, int y, int w, Color bg, EventHandler onClick)
        {
            Button b = new Button();
            b.Text = txt;
            b.Location = new Point(x, y);
            b.Size = new Size(w, 34);
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 0;
            b.BackColor = bg;
            b.ForeColor = Color.White;
            b.Cursor = Cursors.Hand;
            b.Click += onClick;
            Controls.Add(b);
        }

        // 程序标记：绿色圆角框 + 白色取景角 + 中间一条斜切的“剪”线
        static void DrawLogo(Graphics g, int size)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle r = new Rectangle(0, 0, size - 1, size - 1);
            using (GraphicsPath p = ToolbarForm.RoundRect(r, 14))
            using (LinearGradientBrush br = new LinearGradientBrush(r,
                Color.FromArgb(0, 190, 140), Color.FromArgb(0, 132, 255), 45f))
            {
                g.FillPath(br, p);
            }
            using (Pen w = new Pen(Color.White, Math.Max(2f, size / 20f)))
            {
                float m = size * 0.22f;
                float L = size * 0.16f;
                g.DrawLine(w, m, m, m + L, m);
                g.DrawLine(w, m, m, m, m + L);
                g.DrawLine(w, size - m, m, size - m - L, m);
                g.DrawLine(w, size - m, m, size - m, m + L);
                g.DrawLine(w, m, size - m, m + L, size - m);
                g.DrawLine(w, m, size - m, m, size - m - L);
                g.DrawLine(w, size - m, size - m, size - m - L, size - m);
                g.DrawLine(w, size - m, size - m, size - m, size - m - L);
            }
            using (Pen cut = new Pen(Color.FromArgb(235, 255, 255, 255), Math.Max(2f, size / 16f)))
            {
                cut.StartCap = LineCap.Round;
                cut.EndCap = LineCap.Round;
                g.DrawLine(cut, size * 0.36f, size * 0.64f, size * 0.64f, size * 0.36f);
                g.DrawLine(cut, size * 0.36f, size * 0.36f, size * 0.64f, size * 0.64f);
            }
        }
    }

    class TrayContext : ApplicationContext
    {
        const string RunKey = @"Software\Microsoft\Windows\CurrentVersion\Run";
        const string RunName = "SnapPaste";

        Config cfg;
        string cfgPath;
        NotifyIcon ni;
        HotkeyHost host;
        Icon icon;
        ToolStripMenuItem miShot;
        ToolStripMenuItem miClip;
        ToolStripMenuItem miDelay;
        ToolStripMenuItem miStartup;
        ToolStripMenuItem miHistory;
        bool busy;
        Bitmap clipKeepAlive;

        public TrayContext(string cfgPath)
        {
            this.cfgPath = cfgPath;
            this.cfg = Config.Load(cfgPath);
            History.Init(cfgPath);

            icon = BuildIcon();
            ni = new NotifyIcon();
            ni.Icon = icon;
            ni.Text = "截图快存 SnapPaste";
            ni.Visible = true;

            host = new HotkeyHost();
            host.Hotkey += OnHotkey;

            ContextMenuStrip menu = new ContextMenuStrip();

            miShot = new ToolStripMenuItem("截屏", null, delegate { DoScreenshot(); });
            miClip = new ToolStripMenuItem("剪贴板图片存成文件", null, delegate { DoSaveClipboard(); });
            miDelay = new ToolStripMenuItem("延时截图");
            miDelay.DropDownItems.Add(new ToolStripMenuItem("3 秒后", null, delegate { DelayScreenshot(3); }));
            miDelay.DropDownItems.Add(new ToolStripMenuItem("5 秒后", null, delegate { DelayScreenshot(5); }));
            miDelay.DropDownItems.Add(new ToolStripMenuItem("10 秒后", null, delegate { DelayScreenshot(10); }));
            menu.Items.Add(new ToolStripMenuItem("设置", null, delegate { OpenSettings(); }));
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(miShot);
            menu.Items.Add(miDelay);
            menu.Items.Add(miClip);
            miHistory = new ToolStripMenuItem("最近截图");
            menu.Items.Add(miHistory);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(new ToolStripMenuItem("打开保存文件夹", null, delegate { OpenFolder(); }));
            menu.Items.Add(new ToolStripSeparator());
            miStartup = new ToolStripMenuItem("开机自启动", null, delegate { ToggleStartup(); });
            miStartup.CheckOnClick = false;
            miStartup.Checked = IsStartupEnabled();
            menu.Items.Add(miStartup);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(new ToolStripMenuItem("关于", null, delegate { ShowAbout(); }));
            menu.Items.Add(new ToolStripMenuItem("退出", null, delegate { Quit(); }));

            // 菜单每次弹出时按磁盘上的记录重建，删掉文件或别处新存的图都能反映出来
            menu.Opening += delegate { RebuildHistoryMenu(); };
            ni.ContextMenuStrip = menu;
            StringBuilder mb = new StringBuilder();
            foreach (ToolStripItem it in menu.Items)
            {
                mb.Append(it is ToolStripSeparator ? " | " : ("[" + it.Text + "] "));
            }
            Log("tray menu: " + mb.ToString());

            if (IsStartupEnabled()) SetStartup(true);

            string warn = RegisterHotkeys();
            if (warn != null)
            {
                ni.ShowBalloonTip(3000, "部分快捷键不可用", warn, ToolTipIcon.Warning);
            }
            else
            {
                ni.ShowBalloonTip(2500, "截图快存已启动", DescribeHotkeys(), ToolTipIcon.Info);
            }
        }

        string DescribeHotkeys()
        {
            return "截屏：" + cfg.hotkeyScreenshot + "　剪贴板存文件：" + cfg.hotkeySaveClipboard;
        }

        string RegisterHotkeys()
        {
            HotkeyDef a = HotkeyDef.Parse(cfg.hotkeyScreenshot);
            HotkeyDef b = HotkeyDef.Parse(cfg.hotkeySaveClipboard);
            if (miShot != null) miShot.Text = "截屏　" + cfg.hotkeyScreenshot;
            if (miClip != null) miClip.Text = "剪贴板图片存成文件　" + cfg.hotkeySaveClipboard;

            bool okA = false, okB = false;
            if (a != null) okA = Native.RegisterHotKey(host.Handle, 1, a.Modifiers, a.Key);
            if (b != null) okB = Native.RegisterHotKey(host.Handle, 2, b.Modifiers, b.Key);

            string warn = null;
            if (a == null || !okA)
            {
                TrayContext.Log("hotkey A register FAILED: " + cfg.hotkeyScreenshot);
                warn = "截屏快捷键 " + cfg.hotkeyScreenshot + " 注册失败（已被其他程序占用）";
            }
            else TrayContext.Log("hotkey A ok: " + cfg.hotkeyScreenshot);
            if (b == null || !okB)
            {
                TrayContext.Log("hotkey B register FAILED: " + cfg.hotkeySaveClipboard);
                warn = (warn == null ? "" : warn + "；") + "剪贴板快捷键 " + cfg.hotkeySaveClipboard + " 注册失败（已被其他程序占用）";
            }
            else TrayContext.Log("hotkey B ok: " + cfg.hotkeySaveClipboard);
            return warn;
        }

        public string ApplyConfig(Config c)
        {
            UnregisterHotkeys();
            cfg = c;
            string warn = RegisterHotkeys();
            Notify("设置已保存", warn == null ? DescribeHotkeys() : warn);
            return warn == null ? "ok" : "!" + warn;
        }

        public void OpenSettings()
        {
            using (SettingsForm f = new SettingsForm(cfg, cfgPath, ApplyConfig))
            {
                f.ShowDialog();
            }
        }

        void UnregisterHotkeys()
        {
            Native.UnregisterHotKey(host.Handle, 1);
            Native.UnregisterHotKey(host.Handle, 2);
        }

        void OnHotkey(int id)
        {
            if (id == 1) DoScreenshot();
            else if (id == 2) DoSaveClipboard();
        }

        void DoScreenshot()
        {
            if (busy) return;
            busy = true;
            try
            {
                Rectangle screenRect = Engine.SelectRegion(cfg);
                if (screenRect.Width < 2 || screenRect.Height < 2) return;
                Thread.Sleep(140);

                Bitmap result = null;
                using (Bitmap shot = Engine.CaptureRect(screenRect))
                {
                    if (!cfg.showEditor)
                    {
                        result = new Bitmap(shot);
                    }
                    else
                    {
                        using (EditorForm ed = new EditorForm(shot, screenRect))
                        {
                            ed.AppConfig = cfg;
                            ed.ShowDialog();
                            if (!ed.Cancelled && ed.Output != null) result = ed.Output;
                        }
                    }
                }
                if (result == null) return;

                using (result)
                {
                    string path = Engine.SaveImage(cfg, result);
                    if (cfg.copyFileToClipboard)
                    {
                        if (clipKeepAlive != null) clipKeepAlive.Dispose();
                        clipKeepAlive = new Bitmap(result);
                        Engine.PutOnClipboard(clipKeepAlive, path);
                    }
                    Notify("已保存", Path.GetFileName(path) + "　（" + result.Width + "×" + result.Height + "）");
                }
            }
            catch (Exception ex)
            {
                Log("capture error: " + ex.ToString());
                Notify("截图失败", ex.Message);
            }
            finally
            {
                busy = false;
            }
        }

        // 延时截图：先倒数，倒完再走正常框选流程
        void DelayScreenshot(int sec)
        {
            if (busy) return;
            busy = true;
            bool go = false;
            try
            {
                using (CountdownForm cd = new CountdownForm(sec))
                {
                    cd.ShowDialog();
                    go = !cd.Cancelled;
                }
            }
            catch (Exception ex)
            {
                Log("delay countdown failed: " + ex.ToString());
            }
            finally
            {
                busy = false;
            }
            if (!go)
            {
                Log("delay capture cancelled (" + sec + "s)");
                return;
            }
            Log("delay capture go after " + sec + "s");
            DoScreenshot();
        }

        void DoSaveClipboard()
        {
            if (busy) return;
            busy = true;
            try
            {
                if (!Clipboard.ContainsImage())
                {
                    Notify("剪贴板里没有图片", "先复制一张图片或截个图，再按快捷键。");
                    return;
                }
                using (Image img = Clipboard.GetImage())
                {
                    if (img == null)
                    {
                        Notify("剪贴板里没有图片", "先复制一张图片或截个图，再按快捷键。");
                        return;
                    }
                    using (Bitmap bmp = new Bitmap(img))
                    {
                        string path = Engine.SaveImage(cfg, bmp);
                        if (cfg.copyFileToClipboard)
                        {
                            if (clipKeepAlive != null) clipKeepAlive.Dispose();
                            clipKeepAlive = new Bitmap(bmp);
                            Engine.PutOnClipboard(clipKeepAlive, path);
                        }
                        Notify("已保存", Path.GetFileName(path) + "　（" + bmp.Width + "×" + bmp.Height + "）");
                    }
                }
            }
            catch (Exception ex)
            {
                Log("clipboard error: " + ex.ToString());
                Notify("存文件失败", ex.Message);
            }
            finally
            {
                busy = false;
            }
        }

        void RebuildHistoryMenu()
        {
            if (miHistory == null) return;
            miHistory.DropDownItems.Clear();
            List<string> list = History.Load();
            if (list.Count == 0)
            {
                ToolStripMenuItem empty = new ToolStripMenuItem("（还没有截图记录）");
                empty.Enabled = false;
                miHistory.DropDownItems.Add(empty);
                return;
            }
            for (int i = 0; i < list.Count; i++)
            {
                string p = list[i];
                string label = Path.GetFileName(p);
                try { label = (i + 1) + ". " + label + "   " + File.GetLastWriteTime(p).ToString("MM-dd HH:mm"); }
                catch { }
                ToolStripMenuItem it = new ToolStripMenuItem(label, null, delegate { OpenFromHistory(p); });
                it.ToolTipText = p;
                miHistory.DropDownItems.Add(it);
            }
            miHistory.DropDownItems.Add(new ToolStripSeparator());
            miHistory.DropDownItems.Add(new ToolStripMenuItem("清空记录", null, delegate { History.Clear(); }));
        }

        // 从历史记录重新打开：直接进标注编辑器，可以补标注、识别、贴图或另存
        void OpenFromHistory(string path)
        {
            if (busy) return;
            busy = true;
            Bitmap img = null;
            try
            {
                // 复制一份再进编辑器，避免 Bitmap 一直占着原文件（否则删不掉、也覆盖不了）
                using (Image src = Image.FromFile(path))
                {
                    img = new Bitmap(src);
                }
                using (EditorForm ed = new EditorForm(img, Rectangle.Empty, false))
                {
                    ed.AppConfig = cfg;
                    ed.ShowDialog();
                    if (!ed.Cancelled && ed.Output != null)
                    {
                        using (ed.Output)
                        {
                            string saved = Engine.SaveImage(cfg, ed.Output);
                            if (cfg.copyFileToClipboard)
                            {
                                if (clipKeepAlive != null) clipKeepAlive.Dispose();
                                clipKeepAlive = new Bitmap(ed.Output);
                                Engine.PutOnClipboard(clipKeepAlive, saved);
                            }
                            Notify("已保存", Path.GetFileName(saved) + "　（" + ed.Output.Width + "×" + ed.Output.Height + "）");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Log("open history failed: " + ex.ToString());
                Notify("打开失败", ex.Message);
            }
            finally
            {
                if (img != null) img.Dispose();
                busy = false;
            }
        }

        void Notify(string title, string text)
        {
            if (!cfg.showBalloon) return;
            ni.ShowBalloonTip(1800, title, text, ToolTipIcon.Info);
        }

        void OpenFolder()
        {
            try
            {
                System.Diagnostics.Process.Start("explorer.exe", "\"" + cfg.ResolveSaveFolder() + "\"");
            }
            catch (Exception ex) { Log("open folder: " + ex.Message); }
        }

        public void ShowAbout()
        {
            try
            {
                using (AboutForm f = new AboutForm())
                {
                    f.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                Log("about open failed: " + ex);
            }
        }

        void ToggleStartup()
        {
            bool on = !IsStartupEnabled();
            SetStartup(on);
            miStartup.Checked = IsStartupEnabled();
        }

        public static bool IsStartupEnabled()
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(RunKey, false))
                {
                    if (k == null) return false;
                    return k.GetValue(RunName) != null;
                }
            }
            catch { return false; }
        }

        public static void SetStartup(bool on)
        {
            using (RegistryKey k = Registry.CurrentUser.OpenSubKey(RunKey, true))
            {
                if (k == null) return;
                if (on) k.SetValue(RunName, "\"" + Application.ExecutablePath + "\"");
                else k.DeleteValue(RunName, false);
            }
        }

        void Quit()
        {
            UnregisterHotkeys();
            ni.Visible = false;
            ni.Dispose();
            if (host != null) host.DestroyHandle();
            if (clipKeepAlive != null) clipKeepAlive.Dispose();
            ExitThread();
        }

        static Icon BuildIcon()
        {
            Bitmap b = new Bitmap(32, 32);
            using (Graphics g = Graphics.FromImage(b))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                using (SolidBrush br = new SolidBrush(Color.FromArgb(0, 122, 204)))
                {
                    g.FillEllipse(br, 1, 1, 30, 30);
                }
                using (Pen p = new Pen(Color.White, 2.2f))
                {
                    p.DashStyle = DashStyle.Dash;
                    p.DashPattern = new float[] { 2f, 1.4f };
                    g.DrawRectangle(p, 8.5f, 10.5f, 15, 11);
                }
                using (SolidBrush br2 = new SolidBrush(Color.White))
                {
                    g.FillEllipse(br2, 13, 13, 6, 6);
                }
            }
            IntPtr h = b.GetHicon();
            Icon tmp = Icon.FromHandle(h);
            Icon result = (Icon)tmp.Clone();
            Native.DestroyIcon(h);
            b.Dispose();
            return result;
        }

        public static void Log(string msg)
        {
            try
            {
                string p = Path.Combine(Path.GetDirectoryName(Application.ExecutablePath), "SnapPaste.log");
                File.AppendAllText(p, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + msg + Environment.NewLine, Encoding.UTF8);
            }
            catch { }
        }
    }

    class ScrollTestForm : Form
    {
        public Rectangle CaptureRect;
        public Panel Scroller;

        public ScrollTestForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            Location = new Point(280, 180);
            Size = new Size(720, 520);
            BackColor = Color.FromArgb(70, 70, 70);
            TopMost = true;
            ShowInTaskbar = false;

            Panel p = new Panel();
            p.Location = new Point(10, 10);
            p.Size = new Size(700, 500);
            p.AutoScroll = true;
            p.BackColor = Color.White;

            PictureBox pb = new PictureBox();
            pb.Size = new Size(680, 3000);
            pb.Location = new Point(0, 0);
            pb.Image = MakeTall();
            p.Controls.Add(pb);
            Controls.Add(p);
            Scroller = p;

            CaptureRect = new Rectangle(Location.X + 10, Location.Y + 10, 680, 500);
        }

        // 模拟一份真实的长文页面：每段标题和正文都不一样，没有周期性重复
        Bitmap MakeTall()
        {
            Bitmap b = new Bitmap(700, 3000);
            Random rnd = new Random(20261215);
            string pool = "的一是在不了有和人这中大为上个国我以要他时来用们生到作地于出就分对成会可主发年动同工也能下过子说产种面而方后多定行学法所民得经十三之进着等部度家电力里如水化高自二理起小物现实加量都两体制机当使点从业本去把性好应开它合还因由其些然前外天政四日那社义事平形相全表间样与关各重新线内数正心反你明看原又么利比或但质气第向道命此变条只没结解问意建月公无系军很情者最立代想已通并提直题党程展五果料象员革位入常文总次品式活设及管特件长求老头基资边流路级少图山统接知较将组见计别她手角期根论运农指几九区强放决西被干做必战先回则任取据处队南给色光门即保治北造百规热领七海口东导器压志世金增争济阶油思术极交受联什认六共权收证改清己美再采转更单风切打白教速花带安场身车例真务具万每目至达走积示议声报斗完类八离华名确才科张信马节话米整空元况今集温传土许步群广石记需段研界拉林律叫且究观越织装影算低持音众书布复容儿须际商非验连断深难近矿千周委素技备半办青省列习响约支般史感劳便团往酸历市克何除消构府称太准精值号率族维划选标写存候毛亲快效斯院查江型眼王按格养易置派层片始却专状育厂京识适属圆包火住调满县局照参红细引听该铁价严龙飞";
            char[] chars = pool.ToCharArray();

            using (Graphics g = Graphics.FromImage(b))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.White);

                int y = 18;
                int section = 1;
                while (y < 2940)
                {
                    StringBuilder sb = new StringBuilder();
                    int n = 6 + rnd.Next(5);
                    for (int i = 0; i < n; i++) sb.Append(chars[rnd.Next(chars.Length)]);
                    using (Font fh = new Font("Microsoft YaHei", 13f, FontStyle.Bold))
                    using (SolidBrush bh = new SolidBrush(Color.FromArgb(30, 60, 110)))
                        g.DrawString(section + "、" + sb.ToString(), fh, bh, 20, y);
                    y += 34;

                    int lines = 3 + rnd.Next(4);
                    for (int i = 0; i < lines && y < 2940; i++)
                    {
                        StringBuilder ln = new StringBuilder();
                        int cn = 16 + rnd.Next(14);
                        for (int k = 0; k < cn; k++) ln.Append(chars[rnd.Next(chars.Length)]);
                        using (Font fb = new Font("Microsoft YaHei", 9.5f))
                        using (SolidBrush bb = new SolidBrush(Color.FromArgb(45, 45, 45)))
                            g.DrawString(ln.ToString(), fb, bb, 32, y);
                        y += 20;
                    }
                    y += 8;

                    if (rnd.Next(10) < 4 && y < 2880)
                    {
                        int bw = 120 + rnd.Next(260);
                        int bh2 = 40 + rnd.Next(70);
                        using (SolidBrush bi = new SolidBrush(Color.FromArgb(rnd.Next(60, 220), rnd.Next(60, 200), rnd.Next(80, 210))))
                            g.FillRectangle(bi, 32, y, bw, bh2);
                        using (Pen pi = new Pen(Color.FromArgb(120, 120, 120)))
                            g.DrawRectangle(pi, 32, y, bw, bh2);
                        y += bh2 + 12;
                    }
                    y += 10;
                    section++;
                }

                using (Font ff = new Font("Consolas", 8f))
                using (SolidBrush bf = new SolidBrush(Color.FromArgb(170, 170, 170)))
                    g.DrawString("scroll selftest page", ff, bf, 20, 2976);
            }
            return b;
        }
    }

    static class Program
    {
        // 自测用的示例截图
        static Bitmap MakeDemoShot()
        {
            Bitmap b = new Bitmap(680, 360);
            using (Graphics g = Graphics.FromImage(b))
            {
                g.Clear(Color.White);
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
                using (Font f1 = new Font("Microsoft YaHei", 15f, FontStyle.Bold))
                using (Font f2 = new Font("Microsoft YaHei", 10.5f))
                using (SolidBrush br = new SolidBrush(Color.FromArgb(30, 30, 30)))
                {
                    g.DrawString("会议通知", f1, br, 24, 18);
                    g.DrawString("请各部门于 2026 年 12 月 20 日前提交年度总结材料，", f2, br, 24, 64);
                    g.DrawString("逾期未交的部门将在下周例会上通报。", f2, br, 24, 94);
                    g.DrawString("Contact: office@example.com  /  Tel: 0791-8888 6666", f2, br, 24, 130);
                }
                using (Pen p = new Pen(Color.FromArgb(220, 220, 220))) g.DrawLine(p, 24, 170, 656, 170);
                using (Font f3 = new Font("Consolas", 10f))
                using (SolidBrush b2 = new SolidBrush(Color.FromArgb(90, 90, 90)))
                {
                    g.DrawString("Order #A20261215   Total: 1,280.00 CNY", f3, b2, 24, 192);
                    g.DrawString("Status: pending review", f3, b2, 24, 216);
                }
                using (Pen p2 = new Pen(Color.FromArgb(0, 132, 255)))
                    g.DrawRectangle(p2, 380, 250, 240, 70);
            }
            return b;
        }

        // 框选 -> 截图 -> 编辑器 -> 保存，命令行与延时截图共用的流程
        static void CaptureCli(Config c)
        {
            Rectangle r = Engine.SelectRegion(c);
            if (r.Width < 2 || r.Height < 2)
            {
                TrayContext.Log("cli capture cancelled");
                return;
            }
            Thread.Sleep(140);
            using (Bitmap shot = Engine.CaptureRect(r))
            {
                if (c.showEditor)
                {
                    using (EditorForm ed = new EditorForm(shot, r))
                    {
                        ed.AppConfig = c;
                        ed.ShowDialog();
                        if (!ed.Cancelled && ed.Output != null)
                        {
                            using (Bitmap o = ed.Output)
                            {
                                string p = Engine.SaveImage(c, o);
                                if (c.copyFileToClipboard) Engine.PutOnClipboard(new Bitmap(o), p);
                                TrayContext.Log("cli capture saved: " + p);
                            }
                        }
                        else TrayContext.Log("cli capture cancelled in editor");
                    }
                }
                else
                {
                    string p = Engine.SaveImage(c, shot);
                    TrayContext.Log("cli capture saved: " + p);
                }
            }
        }

        [STAThread]
        static void Main(string[] args)
        {
            Native.SetProcessDPIAware();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string exeDir = Path.GetDirectoryName(Application.ExecutablePath);
            string cfgPath = Path.Combine(exeDir, "config.ini");

            string mode = args.Length > 0 ? args[0].ToLowerInvariant() : "";

            if (mode == "--install-startup")
            {
                TrayContext.SetStartup(true);
                return;
            }
            if (mode == "--remove-startup")
            {
                TrayContext.SetStartup(false);
                return;
            }
            if (mode == "--status")
            {
                Console.WriteLine("startup=" + (TrayContext.IsStartupEnabled() ? "on" : "off"));
                return;
            }
            if (mode == "--ai-test")
            {
                // 自测：--ai-test ocr|translate|empty|badformat|nolang|noconfig|timeout
                Config c = Config.Load(cfgPath);
                string kind = args.Length > 1 ? args[1].ToLowerInvariant() : "ocr";
                if (kind == "timeout")
                {
                    c.aiTimeoutSec = 2;
                    AiClient.TimeoutMs = 2000;
                }
                if (kind == "textmodel")
                {
                    // 只走“翻译用文本模型”这条路，验证它确实被用上
                    TrayContext.Log("ai-test textmodel: model=" + (c.aiTextModel == null ? "" : c.aiTextModel)
                        + " fallback=" + c.aiModel);
                }
                Bitmap demo = MakeDemoShot();
                AiResult r = null;
                try
                {
                    if (kind == "translate")
                        r = AiClient.Translate(c, "识别到的示例文字：请在 12 月 20 日前提交材料。", c.aiTargetLang);
                    else if (kind == "nolang")
                        r = AiClient.Translate(c, "一些文字", "火星文");
                    else if (kind == "noconfig")
                        r = AiClient.Recognize(new Config(), demo);
                    else if (kind == "empty")
                        r = AiClient.Recognize(c, null);
                    else if (kind == "badformat")
                    {
                        using (Bitmap bad = new Bitmap(40, 20, PixelFormat.Format8bppIndexed))
                            r = AiClient.Recognize(c, bad);
                    }
                    else
                        r = AiClient.Recognize(c, demo);
                }
                finally
                {
                    demo.Dispose();
                }
                string txt = r.Text == null ? "" : r.Text.Replace("\r", " ").Replace("\n", " ");
                if (txt.Length > 200) txt = txt.Substring(0, 200);
                TrayContext.Log("ai-test " + kind + ": ok=" + r.Ok + " code=" + r.Code
                    + " text=[" + txt + "] msg=[" + r.Message + "]");
                return;
            }
            if (mode == "--ai-demo")
            {
                // 自测：直接打开结果窗口（--ai-demo [translate]）
                Config c = Config.Load(cfgPath);
                bool tr = args.Length > 1 && args[1].ToLowerInvariant() == "translate";
                using (Bitmap demo = MakeDemoShot())
                using (AiPanelForm f = new AiPanelForm(demo, tr, c))
                {
                    f.ShowDialog();
                }
                return;
            }
            if (mode == "--delay")
            {
                // 自测/脚本用：先倒计时 N 秒，再走正常框选流程
                int sec = 5;
                if (args.Length > 1) { int tmp; if (int.TryParse(args[1], out tmp)) sec = Math.Max(1, Math.Min(60, tmp)); }
                Config c = Config.Load(cfgPath);
                bool go = false;
                using (CountdownForm cd = new CountdownForm(sec))
                {
                    cd.ShowDialog();
                    go = !cd.Cancelled;
                }
                if (!go)
                {
                    TrayContext.Log("cli delay cancelled");
                    return;
                }
                TrayContext.Log("cli delay done after " + sec + "s, starting capture");
                CaptureCli(c);
                return;
            }
            if (mode == "--capture")
            {
                Config c = Config.Load(cfgPath);
                CaptureCli(c);
                return;
            }
            if (mode == "--capture-full")
            {
                Config c = Config.Load(cfgPath);
                Rectangle r = SystemInformation.VirtualScreen;
                using (Bitmap bmp = Engine.CaptureRect(r))
                {
                    string p = Engine.SaveImage(c, bmp);
                    TrayContext.Log("cli full capture saved: " + p);
                }
                return;
            }
            if (mode == "--save-clipboard")
            {
                Config c = Config.Load(cfgPath);
                if (!Clipboard.ContainsImage())
                {
                    TrayContext.Log("cli save-clipboard: no image");
                    return;
                }
                using (Image img = Clipboard.GetImage())
                using (Bitmap bmp = new Bitmap(img))
                {
                    string p = Engine.SaveImage(c, bmp);
                    TrayContext.Log("cli save-clipboard saved: " + p);
                }
                return;
            }
            if (mode == "--editor-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                Rectangle r = new Rectangle(SystemInformation.VirtualScreen.Left + 80, SystemInformation.VirtualScreen.Top + 80, 700, 400);
                using (Bitmap shot = Engine.CaptureRect(r))
                {
                    CanvasBox cv = new CanvasBox(shot);
                    cv.Ink = Color.FromArgb(255, 59, 48);
                    cv.InkWidth = 4;

                    cv.Tool = Tool.Rect;
                    cv.SimDown(new Point(40, 40));
                    cv.SimMove(new Point(200, 130));
                    cv.SimUp(new Point(200, 130));

                    cv.Tool = Tool.Ellipse;
                    cv.SimDown(new Point(240, 40));
                    cv.SimMove(new Point(400, 130));
                    cv.SimUp(new Point(400, 130));

                    cv.Tool = Tool.Arrow;
                    cv.SimDown(new Point(430, 130));
                    cv.SimMove(new Point(600, 40));
                    cv.SimUp(new Point(600, 40));

                    cv.Tool = Tool.Pen;
                    cv.SimDown(new Point(40, 220));
                    int px = 40;
                    for (px = 40; px <= 300; px += 8)
                    {
                        cv.SimMove(new Point(px, 220 + (int)(40 * Math.Sin((px - 40) / 30.0))));
                    }
                    cv.SimUp(new Point(px - 8, 220));

                    cv.Tool = Tool.Mosaic;
                    cv.SimDown(new Point(30, 30));
                    cv.SimMove(new Point(60, 55));
                    cv.SimMove(new Point(90, 70));
                    cv.SimUp(new Point(90, 70));

                    bool uniform = true;
                    Color baseC = cv.Image.GetPixel(32, 32);
                    for (int yy = 32; yy < 40; yy++)
                    {
                        for (int xx = 32; xx < 40; xx++)
                        {
                            if (cv.Image.GetPixel(xx, yy).ToArgb() != baseC.ToArgb()) { uniform = false; }
                        }
                    }
                    TrayContext.Log("mosaic block uniform=" + uniform);

                    cv.Tool = Tool.Text;
                    cv.SimDown(new Point(60, 320));
                    cv.SimText("测试文字 Test 123");
                    Rectangle tb0 = cv.TextBoundsAt(0);

                    cv.Tool = Tool.Rect;
                    cv.SimDown(new Point(400, 300));
                    cv.SimMove(new Point(620, 370));
                    cv.SimUp(new Point(620, 370));

                    // 文本拖动验证：抓住文字中心拖到右下 120,60
                    cv.Tool = Tool.Text;
                    Point grab = new Point(tb0.Left + tb0.Width / 2, tb0.Top + tb0.Height / 2);
                    bool dragged = cv.SimDragText(grab, new Point(grab.X + 120, grab.Y + 60));
                    Rectangle tb1 = cv.TextBoundsAt(0);
                    TrayContext.Log("text drag: ok=" + dragged + " from=" + tb0 + " to=" + tb1
                        + " delta=" + (tb1.X - tb0.X) + "," + (tb1.Y - tb0.Y));

                    using (Bitmap rend = cv.Render())
                    {
                        string outPath = Path.Combine(dir, "selftest_editor.png");
                        rend.Save(outPath, ImageFormat.Png);
                        TrayContext.Log("editor selftest saved: " + outPath + " (含文本层)");
                    }

                    int before = cv.Image.GetPixel(400, 335).ToArgb();
                    cv.Undo();
                    int after = cv.Image.GetPixel(400, 335).ToArgb();
                    Rectangle tb2 = cv.TextBoundsAt(0);
                    bool undoOk = (tb2.X == tb0.X && tb2.Y == tb0.Y);
                    TrayContext.Log("undo ok=" + undoOk + " text=" + tb2 + " expect=" + tb0
                        + " pixelChanged=" + (before != after));
                    TrayContext.Log("text count after undo=" + cv.TextCount + " bounds=" + cv.TextBoundsAt(0));
                    cv.ClearUndo();
                }
                return;
            }
            if (mode == "--scroll-test")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (ScrollTestForm tf = new ScrollTestForm())
                {
                    tf.Show();
                    tf.Activate();
                    Application.DoEvents();
                    Thread.Sleep(500);
                    Application.DoEvents();
                    int frames = 0;
                    Bitmap big = Engine.ScrollCapture(tf.CaptureRect, 10, out frames);
                    if (big == null)
                    {
                        TrayContext.Log("scroll-test: failed (no scroll detected)");
                    }
                    else
                    {
                        string p = Path.Combine(dir, "selftest_scroll.png");
                        big.Save(p, ImageFormat.Png);
                        TrayContext.Log("scroll-test: frames=" + frames + " size=" + big.Width + "x" + big.Height + " saved=" + p);
                        big.Dispose();
                    }
                    tf.Close();
                }
                return;
            }
            if (mode == "--scroll-confirm-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (ScrollTestForm tf = new ScrollTestForm())
                {
                    tf.Show();
                    tf.Activate();
                    Application.DoEvents();
                    Thread.Sleep(400);
                    Rectangle cr = tf.CaptureRect;
                    Native.SetCursorPos(cr.Left + cr.Width / 2, cr.Top + cr.Height / 2);

                    Thread pusher = new Thread(delegate()
                    {
                        for (int i = 0; i < 12; i++)
                        {
                            Native.mouse_event(Native.MOUSEEVENTF_WHEEL, 0, 0, -120, UIntPtr.Zero);
                            Thread.Sleep(300);
                        }
                    });
                    pusher.IsBackground = true;
                    pusher.Start();

                    int f1 = 0, f2 = 0;
                    Bitmap big1 = Engine.ScrollCaptureManual(cr, 20, out f1,
                        delegate(int f, int h) { Application.DoEvents(); });
                    if (big1 == null)
                    {
                        TrayContext.Log("scroll confirm selftest: first run got nothing");
                        tf.Close();
                        return;
                    }

                    // 续拍：拿第一段当底，再滚一段接着接
                    Thread pusher2 = new Thread(delegate()
                    {
                        for (int i = 0; i < 10; i++)
                        {
                            Native.mouse_event(Native.MOUSEEVENTF_WHEEL, 0, 0, -120, UIntPtr.Zero);
                            Thread.Sleep(300);
                        }
                    });
                    pusher2.IsBackground = true;
                    pusher2.Start();
                    Native.SetCursorPos(cr.Left + cr.Width / 2, cr.Top + cr.Height / 2);

                    Bitmap big2 = Engine.ScrollCaptureManual(cr, 20, out f2,
                        delegate(int f, int h) { Application.DoEvents(); }, big1);
                    TrayContext.Log("scroll confirm selftest: first=" + big1.Width + "x" + big1.Height
                        + " frames=" + f1 + " resume=" + (big2 == null ? "null" : big2.Width + "x" + big2.Height)
                        + " frames=" + f2 + " (续拍后应变长)");

                    Bitmap show = big2 != null ? big2 : big1;
                    using (ScrollConfirmForm dlg = new ScrollConfirmForm(show, Math.Max(f1, f2), ""))
                    {
                        dlg.Show();
                        Application.DoEvents();
                        Thread.Sleep(400);
                        Application.DoEvents();
                        using (Bitmap grab = Engine.CaptureRect(dlg.Bounds))
                        {
                            string p = Path.Combine(dir, "效果_滚动确认.png");
                            grab.Save(p, ImageFormat.Png);
                            TrayContext.Log("scroll confirm selftest: saved=" + p + " size=" + grab.Width + "x" + grab.Height);
                        }
                        dlg.Close();
                    }
                    if (big2 != null && big2 != big1) big2.Dispose();
                    big1.Dispose();
                    tf.Close();
                }
                return;
            }
            if (mode == "--scroll-test2")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (ScrollTestForm tf = new ScrollTestForm())
                {
                    tf.Show();
                    tf.Activate();
                    Application.DoEvents();
                    Thread.Sleep(400);
                    Rectangle cr = tf.CaptureRect;
                    Native.SetCursorPos(cr.Left + cr.Width / 2, cr.Top + cr.Height / 2);
                    Thread pusher = new Thread(delegate()
                    {
                        for (int i = 0; i < 26; i++)
                        {
                            Native.mouse_event(Native.MOUSEEVENTF_WHEEL, 0, 0, -120, UIntPtr.Zero);
                            Thread.Sleep(400);
                        }
                    });
                    pusher.IsBackground = true;
                    pusher.Start();
                    int frames = 0;
                    Bitmap big = Engine.ScrollCaptureManual(cr, 20, out frames,
                        delegate(int f, int h) { Application.DoEvents(); });
                    if (big == null)
                    {
                        TrayContext.Log("scroll-test2: failed (no scroll detected)");
                    }
                    else
                    {
                        string p = Path.Combine(dir, "selftest_scroll2.png");
                        big.Save(p, ImageFormat.Png);
                        int trueOffset = -tf.Scroller.AutoScrollPosition.Y;
                        int expect = cr.Height + trueOffset;
                        TrayContext.Log("scroll-test2: frames=" + frames + " size=" + big.Width + "x" + big.Height
                            + " trueOffset=" + trueOffset + " expectH=" + expect
                            + " ERR=" + (big.Height - expect) + " saved=" + p);
                        big.Dispose();
                    }
                    tf.Close();
                }
                return;
            }
            if (mode == "--editor-demo")
            {
                Config c = Config.Load(cfgPath);
                Rectangle vs = SystemInformation.VirtualScreen;
                int w = 900, h = 560;
                Rectangle r = new Rectangle(vs.Left + (vs.Width - w) / 2, vs.Top + (vs.Height - h) / 2, w, h);
                using (Bitmap bmp = Engine.CaptureRect(r))
                using (EditorForm ed = new EditorForm(bmp, r))
                {
                    ed.AppConfig = c;
                    ed.ShowDialog();
                }
                TrayContext.Log("editor demo closed");
                return;
            }
            if (mode == "--pin-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                Rectangle vs = SystemInformation.VirtualScreen;
                // 用合成图做自测，别把屏幕上真实的窗口内容打进示例图里
                using (Bitmap demo = new Bitmap(520, 320))
                {
                    using (Graphics g = Graphics.FromImage(demo))
                    {
                        using (LinearGradientBrush bg = new LinearGradientBrush(new Rectangle(0, 0, 520, 320),
                            Color.FromArgb(24, 40, 72), Color.FromArgb(15, 22, 40), 45f))
                            g.FillRectangle(bg, 0, 0, 520, 320);
                        using (Pen p = new Pen(Color.FromArgb(0, 184, 110), 3))
                            g.DrawRectangle(p, 30, 60, 200, 120);
                        using (Font f1 = new Font("Microsoft YaHei", 16f, FontStyle.Bold))
                        using (SolidBrush b1 = new SolidBrush(Color.White))
                            g.DrawString("贴图", f1, b1, 34, 14);
                        using (Font f2 = new Font("Microsoft YaHei", 9.5f))
                        using (SolidBrush b2 = new SolidBrush(Color.FromArgb(190, 205, 225)))
                        {
                            g.DrawString("拖动移动　滚轮缩放　Ctrl+C 复制", f2, b2, 100, 26);
                            g.DrawString("双击 / Esc / 右键菜单 关闭", f2, b2, 40, 210);
                            g.DrawString("截图不会再落地成文件，直接钉在屏幕上", f2, b2, 40, 240);
                        }
                    }
                    PinForm pin = new PinForm(demo);
                    pin.Location = new Point(vs.Left + (vs.Width - 520) / 2, vs.Top + (vs.Height - 320) / 2);
                    pin.Show();
                    pin.Activate();
                    Application.DoEvents();
                    Thread.Sleep(400);
                    Application.DoEvents();
                    Rectangle b = pin.Bounds;
                    Thread.Sleep(120);
                    using (Bitmap grab = Engine.CaptureRect(b))
                    {
                        string p = Path.Combine(dir, "效果_贴图.png");
                        grab.Save(p, ImageFormat.Png);
                        TrayContext.Log("pin selftest: bounds=" + b + " win=" + pin.Width + "x" + pin.Height
                            + " topmost=" + pin.TopMost + " saved=" + p);
                    }
                    pin.Close();
                    Application.DoEvents();
                }
                return;
            }
            if (mode == "--toolbar-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (Bitmap canvasImg = new Bitmap(600, 400))
                {
                    using (EditorForm ed = new EditorForm(canvasImg, Rectangle.Empty, false))
                    {
                        ed.AppConfig = Config.Load(cfgPath);
                        ToolbarForm bar = new ToolbarForm(ed);
                        bar.Show();
                        Application.DoEvents();
                        Rectangle b = bar.Bounds;
                        // 工具栏是圆角异形窗，透明处会露出后面的东西；先铺一块中性底色再抓图
                        using (Form bg = new Form())
                        {
                            bg.FormBorderStyle = FormBorderStyle.None;
                            bg.StartPosition = FormStartPosition.Manual;
                            bg.BackColor = Color.FromArgb(237, 239, 242);
                            bg.Bounds = new Rectangle(b.X - 12, b.Y - 12, b.Width + 24, b.Height + 24);
                            bg.TopMost = true;
                            bg.Show();
                            bar.BringToFront();
                            Application.DoEvents();
                            Thread.Sleep(350);
                            Application.DoEvents();
                            using (Bitmap grab = Engine.CaptureRect(bg.Bounds))
                            {
                                string p = Path.Combine(dir, "效果_工具栏.png");
                                grab.Save(p, ImageFormat.Png);
                                TrayContext.Log("toolbar selftest: bounds=" + b + " buttons=" + bar.ButtonCount + " saved=" + p);
                            }
                        }
                        bar.Close();
                    }
                }
                return;
            }
            if (mode == "--mag-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                Rectangle vs = SystemInformation.VirtualScreen;
                // 用合成桌面做样本，示例图里不会混进真实屏幕内容
                int cx = vs.Width / 2, cy = vs.Height / 2;
                using (Bitmap desk = new Bitmap(vs.Width, vs.Height))
                {
                    using (Graphics g = Graphics.FromImage(desk))
                    {
                        using (LinearGradientBrush bg = new LinearGradientBrush(new Rectangle(0, 0, vs.Width, vs.Height),
                            Color.FromArgb(28, 44, 78), Color.FromArgb(16, 22, 40), 30f))
                            g.FillRectangle(bg, 0, 0, vs.Width, vs.Height);
                        using (Font f = new Font("Microsoft YaHei", 16f, FontStyle.Bold))
                        using (SolidBrush b = new SolidBrush(Color.FromArgb(240, 244, 252)))
                        {
                            string s = "放大镜 6× 像素对齐";
                            SizeF sz = g.MeasureString(s, f);
                            g.DrawString(s, f, b, cx - sz.Width / 2, cy - sz.Height / 2);
                        }
                        using (Font f = new Font("Microsoft YaHei", 15f, FontStyle.Bold))
                        using (SolidBrush b = new SolidBrush(Color.White))
                        {
                            string s = "SnapPaste 放大镜 21×21 → 6 倍";
                            SizeF sz = g.MeasureString(s, f);
                            g.DrawString(s, f, b, cx - sz.Width / 2, cy - sz.Height - 60);
                        }
                    }
                    Point hot = new Point(cx, cy);
                    using (MagnifierForm m = new MagnifierForm(desk, vs, 21, 6))
                    {
                        m.Location = new Point(hot.X + 18, hot.Y + 18);
                        m.Show();
                        m.SetHot(hot);
                        Application.DoEvents();
                        Thread.Sleep(350);
                        Application.DoEvents();
                        using (Bitmap grab = Engine.CaptureRect(m.Bounds))
                        {
                            string p = Path.Combine(dir, "效果_放大镜.png");
                            grab.Save(p, ImageFormat.Png);
                            TrayContext.Log("mag selftest: bounds=" + m.Bounds + " hot=" + hot + " saved=" + p);
                        }
                    }
                }
                return;
            }
            if (mode == "--window-selftest")
            {
                List<Rectangle> wins = Engine.EnumTopWindows();
                StringBuilder sb = new StringBuilder();
                for (int i = 0; i < wins.Count && i < 5; i++) sb.Append(wins[i]).Append(" | ");
                TrayContext.Log("window selftest: count=" + wins.Count + " first=" + sb.ToString());
                if (wins.Count > 0)
                {
                    // 取第一个窗口的中心点做命中测试，应该命中它自己
                    Rectangle w0 = wins[0];
                    using (SnipOverlay o = new SnipOverlay(null, wins))
                    {
                        Rectangle vs = SystemInformation.VirtualScreen;
                        Point inside = new Point(w0.Left - vs.Left + w0.Width / 2, w0.Top - vs.Top + w0.Height / 2);
                        Rectangle hit = o.DebugHover(inside);
                        TrayContext.Log("window selftest: hover hit=" + hit + " expect=" + new Rectangle(w0.Left - vs.Left, w0.Top - vs.Top, w0.Width, w0.Height));
                    }
                }
                return;
            }
            if (mode == "--number-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (Bitmap shot = MakeDemoShot())
                {
                    CanvasBox cv = new CanvasBox(shot);
                    cv.Ink = Color.FromArgb(255, 59, 48);
                    cv.InkWidth = 4;
                    cv.Tool = Tool.Number;
                    cv.SimDown(new Point(120, 40));
                    cv.SimUp(new Point(120, 40));
                    cv.SimDown(new Point(300, 110));
                    cv.SimUp(new Point(300, 110));
                    cv.SimDown(new Point(500, 280));
                    cv.SimUp(new Point(500, 280));
                    using (Bitmap r = cv.Render())
                    {
                        string p = Path.Combine(dir, "效果_序号.png");
                        r.Save(p, ImageFormat.Png);
                        TrayContext.Log("number selftest: next=" + cv.NextNumber + " expect=4 saved=" + p);
                    }
                }
                return;
            }
            if (mode == "--highlight-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (Bitmap shot = MakeDemoShot())
                {
                    CanvasBox cv = new CanvasBox(shot);
                    cv.Ink = Color.FromArgb(255, 214, 0);
                    cv.InkWidth = 4;
                    cv.Tool = Tool.Highlight;
                    cv.SimDown(new Point(22, 60));
                    cv.SimMove(new Point(300, 66));
                    cv.SimMove(new Point(560, 62));
                    cv.SimUp(new Point(560, 62));
                    cv.SimDown(new Point(22, 92));
                    cv.SimMove(new Point(300, 96));
                    cv.SimUp(new Point(300, 96));
                    using (Bitmap r = cv.Render())
                    {
                        string p = Path.Combine(dir, "效果_高亮.png");
                        r.Save(p, ImageFormat.Png);
                        TrayContext.Log("highlight selftest: saved=" + p);
                    }
                }
                return;
            }
            if (mode == "--picker-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (Bitmap shot = MakeDemoShot())
                {
                    CanvasBox cv = new CanvasBox(shot);
                    // 取蓝框左上角那一像素
                    cv.Tool = Tool.Picker;
                    cv.SetPickPoint(new Point(430, 250));
                    string hex = cv.PickTextAt(new Point(430, 250), false);
                    string rgb = cv.PickTextAt(new Point(430, 250), true);
                    using (Bitmap r = new Bitmap(cv.Image.Width, cv.Image.Height, PixelFormat.Format32bppArgb))
                    {
                        using (Graphics g = Graphics.FromImage(r))
                        {
                            g.DrawImageUnscaled(cv.Image, 0, 0);
                            cv.DrawPickerHud(g);
                        }
                        string p = Path.Combine(dir, "效果_取色器.png");
                        r.Save(p, ImageFormat.Png);
                        TrayContext.Log("picker selftest: hex=" + hex + " rgb=" + rgb + " saved=" + p);
                    }
                }
                return;
            }
            if (mode == "--tip-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (Bitmap canvasImg = new Bitmap(600, 400))
                {
                    using (EditorForm ed = new EditorForm(canvasImg, Rectangle.Empty, false))
                    {
                        ed.AppConfig = Config.Load(cfgPath);
                        ToolbarForm bar = new ToolbarForm(ed);
                        bar.Show();
                        Application.DoEvents();
                        Rectangle b = bar.Bounds;
                        using (Form bg = new Form())
                        {
                            bg.FormBorderStyle = FormBorderStyle.None;
                            bg.StartPosition = FormStartPosition.Manual;
                            bg.BackColor = Color.FromArgb(237, 239, 242);
                            bg.Bounds = new Rectangle(b.X - 12, b.Y - 12, b.Width + 24, b.Height + 104);
                            bg.TopMost = true;
                            bg.Show();
                            bar.BringToFront();
                            Application.DoEvents();
                            bar.DebugTip("高亮笔", 4);
                            Application.DoEvents();
                            Thread.Sleep(350);
                            Application.DoEvents();
                            using (Bitmap grab = Engine.CaptureRect(bg.Bounds))
                            {
                                string p = Path.Combine(dir, "效果_按钮提示.png");
                                grab.Save(p, ImageFormat.Png);
                                TrayContext.Log("tip selftest: bar=" + b + " saved=" + p);
                            }
                        }
                        bar.Close();
                    }
                }
                return;
            }
            if (mode == "--annot-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (Bitmap shot = MakeDemoShot())
                {
                    CanvasBox cv = new CanvasBox(shot);
                    cv.Ink = Color.FromArgb(255, 59, 48);
                    cv.InkWidth = 4;
                    cv.Tool = Tool.Rect;
                    // 画两个框
                    cv.DebugDragShape(new Point(60, 60), new Point(300, 150));
                    cv.Ink = Color.FromArgb(0, 132, 255);
                    cv.DebugDragShape(new Point(360, 200), new Point(600, 300));
                    int before = cv.ShapeCount;
                    // 点回第一个框的左边线上：应该选中它，而不是新建
                    bool hit = cv.DebugClick(new Point(60, 100));
                    string sel0 = cv.SelectedInfo;
                    int after = cv.ShapeCount;
                    // 改颜色 + 改线宽
                    cv.ApplyColor(Color.FromArgb(0, 190, 120));
                    cv.ApplyWidth(7);
                    string sel1 = cv.SelectedInfo;
                    // 整体拖移：从 (60,100) 按住拖到 (90,140)，整条框线应该 +30,+40
                    string sel2 = cv.DebugMoveShape(new Point(60, 100), new Point(90, 140));
                    // 复制 + 粘贴：贴出来的框线错开 12 像素，不叠在原件上
                    bool copied = cv.CopySelected();
                    bool pasted = cv.PasteClip();
                    cv.ApplyColor(Color.FromArgb(255, 138, 0));   // 贴出来的这份换个色，效果图里一眼能分开
                    string sel3 = cv.SelectedInfo;
                    int afterPaste = cv.ShapeCount;
                    using (Bitmap r = cv.RenderWithSelection())
                    {
                        string p = Path.Combine(dir, "效果_框线编辑.png");
                        r.Save(p, ImageFormat.Png);
                        TrayContext.Log("annot selftest: hit=" + hit + " count " + before + "->" + after
                            + " sel0=[" + sel0 + "] sel1=[" + sel1 + "] moved=[" + sel2 + "]"
                            + " copy=" + copied + " paste=" + pasted + " pasted=[" + sel3 + "] count=" + afterPaste
                            + " saved=" + p);
                    }
                    // 删除 + 撤销
                    bool del = cv.DeleteSelected();
                    int left = cv.ShapeCount;
                    cv.Undo();
                    int back = cv.ShapeCount;
                    TrayContext.Log("annot selftest: delete=" + del + " left=" + left + " undo=" + back + " expect 3/2/3");

                    // 走工具栏：选中框线后点色块 / 线宽点，应该改的是选中对象
                    using (Bitmap shot2 = MakeDemoShot())
                    using (EditorForm ed = new EditorForm(shot2, Rectangle.Empty, false))
                    {
                        ToolbarForm bar = new ToolbarForm(ed);
                        bar.Show();
                        ed.Canvas.Tool = Tool.Rect;
                        ed.Canvas.DebugDragShape(new Point(80, 60), new Point(320, 160));
                        ed.Canvas.DebugClick(new Point(80, 100));
                        ed.Canvas.ApplyColor(Color.FromArgb(255, 59, 48));
                        string s0 = ed.Canvas.SelectedInfo;
                        bar.DebugClickSwatch(2);      // 橙色
                        bar.DebugClickWidth(2);       // 7 像素
                        string s2 = ed.Canvas.SelectedInfo;
                        TrayContext.Log("annot toolbar selftest: before=[" + s0 + "] after=[" + s2 + "]");

                        // 文字同样能复制粘贴
                        ed.Canvas.Tool = Tool.Text;
                        ed.Canvas.SimDown(new Point(200, 330));
                        ed.Canvas.SimText("复制粘贴文字 Test");
                        ed.Canvas.SimUp(new Point(200, 330));
                        Rectangle t0 = ed.Canvas.TextBoundsAt(0);
                        ed.Canvas.SimDown(new Point(t0.Left + 20, t0.Top + 12));
                        ed.Canvas.SimUp(new Point(t0.Left + 20, t0.Top + 12));
                        bool tcopy = ed.Canvas.CopySelected();
                        bool tpaste = ed.Canvas.PasteClip();
                        Rectangle t1 = ed.Canvas.TextBoundsAt(1);
                        TrayContext.Log("annot text selftest: copy=" + tcopy + " paste=" + tpaste
                            + " count=" + ed.Canvas.TextCount + " first=" + t0 + " pasted=" + t1);
                        bar.Close();
                    }
                }
                return;
            }
            if (mode == "--trim-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (Bitmap src = new Bitmap(600, 800))
                {
                    using (Graphics g = Graphics.FromImage(src))
                    {
                        g.Clear(Color.White);
                        using (SolidBrush b = new SolidBrush(Color.FromArgb(30, 60, 110)))
                            g.FillRectangle(b, 80, 140, 440, 520);
                    }
                    int t, b2, l, r;
                    Bitmap tr = Engine.TrimWhiteBorders(src, out t, out b2, out l, out r);
                    string p = Path.Combine(dir, "selftest_trim.png");
                    tr.Save(p, ImageFormat.Png);
                    TrayContext.Log("trim selftest: " + src.Width + "x" + src.Height + " -> " + tr.Width + "x" + tr.Height
                        + " top=" + t + " bottom=" + b2 + " left=" + l + " right=" + r + " expect 440x520 saved=" + p);
                    if (tr != src) tr.Dispose();
                }
                return;
            }
            if (mode == "--split-selftest")
            {
                StringBuilder sb = new StringBuilder();
                foreach (Screen sc in Screen.AllScreens) sb.Append(sc.Bounds).Append(" ");
                TrayContext.Log("split selftest: screens=" + Screen.AllScreens.Length + " " + sb.ToString().Trim());
                using (SnipOverlay ov = new SnipOverlay(null, null, true))
                {
                    Rectangle vs = SystemInformation.VirtualScreen;
                    // 从第一块屏中间往右拖到很远：应该被夹在本屏内，不跨屏
                    Point a = new Point(200, 300);
                    Rectangle got = ov.DebugDrag(a, new Point(vs.Width - 10, 700));
                    Screen first = Screen.FromPoint(new Point(vs.Left + a.X, vs.Top + a.Y));
                    Rectangle expect = Rectangle.FromLTRB(200, 300, first.Bounds.Width - 1, 700);
                    TrayContext.Log("split selftest: drag=" + got + " expect=" + expect + " ok="
                        + (got == expect));
                }
                using (SnipOverlay ov2 = new SnipOverlay(null, null, false))
                {
                    Rectangle vs = SystemInformation.VirtualScreen;
                    Rectangle got2 = ov2.DebugDrag(new Point(200, 300), new Point(vs.Width - 10, 700));
                    TrayContext.Log("split selftest: no-split drag=" + got2 + " (应可跨屏)");
                }
                return;
            }
            if (mode == "--about-selftest")
            {
                string dir = Path.GetDirectoryName(Application.ExecutablePath);
                using (AboutForm f = new AboutForm())
                {
                    f.Show();
                    Application.DoEvents();
                    Application.DoEvents();
                    using (Bitmap b = new Bitmap(f.Width, f.Height))
                    {
                        f.DrawToBitmap(b, new Rectangle(0, 0, f.Width, f.Height));
                        string p = Path.Combine(dir, "效果_关于.png");
                        b.Save(p, ImageFormat.Png);
                        TrayContext.Log("about selftest: " + b.Width + "x" + b.Height + " saved=" + p);
                    }
                    f.Close();
                }
                return;
            }
            if (mode == "--history-selftest")
            {
                History.Init(cfgPath);
                string tmp = Path.Combine(Path.GetTempPath(), "snappaste_hist");
                Directory.CreateDirectory(tmp);
                History.Clear();
                for (int i = 1; i <= 3; i++)
                {
                    string f = Path.Combine(tmp, "h" + i + ".png");
                    using (Bitmap b = new Bitmap(40, 20)) { b.Save(f, ImageFormat.Png); }
                    History.Record(f);
                }
                // 同一个文件再记一次，应该提到最前而不是出现两次
                History.Record(Path.Combine(tmp, "h1.png"));
                List<string> list = History.Load();
                StringBuilder sb = new StringBuilder();
                foreach (string p in list) sb.Append(Path.GetFileName(p)).Append(" ");
                TrayContext.Log("history selftest: count=" + list.Count + " order=" + sb.ToString().Trim() + " expect=h1 h3 h2");
                History.Clear();
                return;
            }
            if (mode == "--settings-selftest")
            {
                // 自测：直接验证“保存并应用”里的大模型校验与落盘
                string kind = args.Length > 1 ? args[1].ToLowerInvariant() : "ok";
                Config c0 = Config.Load(cfgPath);
                using (SettingsForm f = new SettingsForm(c0, cfgPath, delegate(Config cc)
                {
                    return "ok";
                }))
                {
                    if (kind == "nokey") f.SelfTestApply("https://api.example.com/v1", "", "m", "中文");
                    else if (kind == "badurl") f.SelfTestApply("api.example.com/v1", "k", "m", "中文");
                    else if (kind == "nolang") f.SelfTestApply("https://api.example.com/v1", "k", "m", "火星文");
                    else if (kind == "clear") f.SelfTestApply("", "", "", "中文");
                    else if (kind == "local") f.SelfTestApply("http://127.0.0.1:11434/v1", "ollama", "qwen3-vl:8b", "qwen2.5:7b", 180, "中文");
                    else if (kind == "textonly") f.SelfTestApply("http://127.0.0.1:11434/v1", "ollama", "qwen2.5:7b", "", 180, "中文");
                    else if (kind == "localen") f.SelfTestApply("http://127.0.0.1:11434/v1", "ollama", "qwen3-vl:8b", "qwen2.5:7b", 180, "英文");
                    else f.SelfTestApply("https://api.example.com/v1", "sk-selftest", "vision-model", "英文");
                }
                return;
            }
            if (mode == "--settings")
            {
                Config c = Config.Load(cfgPath);
                using (SettingsForm f = new SettingsForm(c, cfgPath, delegate(Config cc)
                {
                    cc.Save(cfgPath);
                    TrayContext.Log("settings-demo applied: shot=" + cc.hotkeyScreenshot + " clip=" + cc.hotkeySaveClipboard
                        + " format=" + cc.format + " q=" + cc.jpegQuality + " frames=" + cc.scrollFrames
                        + " editor=" + cc.showEditor + " copy=" + cc.copyFileToClipboard + " balloon=" + cc.showBalloon
                        + " folder=" + cc.saveFolder);
                    return "ok";
                }))
                {
                    f.ShowDialog();
                }
                TrayContext.Log("settings demo closed");
                return;
            }

            bool created;
            Mutex mutex = new Mutex(true, "SnapPaste_SingleInstance_v1", out created);
            if (!created)
            {
                return;
            }

            Application.Run(new TrayContext(cfgPath));
            GC.KeepAlive(mutex);
        }
    }
}
