using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace CitationMap.Native
{
    internal static class Program
    {
        private const string MutexName = @"Local\CitationMap.SingleInstance.v1";
        private const string ActivationEventName = @"Local\CitationMap.Activate.v1";
        private static Mutex instanceMutex;
        private static EventWaitHandle activationEvent;

        [STAThread]
        private static void Main()
        {
            AppDomain.CurrentDomain.AssemblyResolve += EmbeddedResources.ResolveAssembly;

            bool createdNew;
            instanceMutex = new Mutex(true, MutexName, out createdNew);
            if (!createdNew)
            {
                SignalExistingInstance();
                return;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            try
            {
                EmbeddedResources.PrepareNativeLoader();
                activationEvent = new EventWaitHandle(false, EventResetMode.AutoReset, ActivationEventName);
                using (CitationMapForm form = new CitationMapForm())
                {
                    StartActivationListener(form);
                    Application.Run(form);
                }
            }
            catch (Exception exception)
            {
                MessageBox.Show(
                    "Citation Map 启动失败。\r\n\r\n" + exception.Message,
                    "Citation Map",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                if (activationEvent != null)
                {
                    activationEvent.Dispose();
                }
                if (instanceMutex != null)
                {
                    instanceMutex.ReleaseMutex();
                    instanceMutex.Dispose();
                }
            }
        }

        private static void SignalExistingInstance()
        {
            try
            {
                using (EventWaitHandle existing = EventWaitHandle.OpenExisting(ActivationEventName))
                {
                    existing.Set();
                }
            }
            catch
            {
                // The first process may still be creating its window.
            }
        }

        private static void StartActivationListener(CitationMapForm form)
        {
            Thread listener = new Thread(delegate()
            {
                while (!form.IsDisposed && activationEvent.WaitOne())
                {
                    if (form.IsDisposed)
                    {
                        return;
                    }
                    try
                    {
                        form.BeginInvoke((Action)delegate()
                        {
                            if (form.WindowState == FormWindowState.Minimized)
                            {
                                form.WindowState = FormWindowState.Normal;
                            }
                            form.Show();
                            form.Activate();
                            form.BringToFront();
                        });
                    }
                    catch
                    {
                        return;
                    }
                }
            });
            listener.IsBackground = true;
            listener.Name = "Citation Map activation listener";
            listener.Start();
        }
    }

    internal static class EmbeddedResources
    {
        private const string ResourcePrefix = "CitationMap.Resources.";
        private const string LoaderResource = ResourcePrefix + "WebView2Loader.dll";
        private static readonly string CacheRoot = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "CitationMap");

        public static Assembly ResolveAssembly(object sender, ResolveEventArgs args)
        {
            string simpleName = new AssemblyName(args.Name).Name;
            if (simpleName != "Microsoft.Web.WebView2.Core" && simpleName != "Microsoft.Web.WebView2.WinForms")
            {
                return null;
            }

            string resourceName = ResourcePrefix + simpleName + ".dll";
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
            {
                if (stream == null)
                {
                    return null;
                }
                byte[] bytes = ReadAllBytes(stream);
                return Assembly.Load(bytes);
            }
        }

        public static void PrepareNativeLoader()
        {
            string runtimeDirectory = Path.Combine(CacheRoot, "runtime", "1.0.2365.46", "x64");
            Directory.CreateDirectory(runtimeDirectory);
            string loaderPath = Path.Combine(runtimeDirectory, "WebView2Loader.dll");

            byte[] embeddedLoader;
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(LoaderResource))
            {
                if (stream == null)
                {
                    throw new InvalidOperationException("程序中缺少 WebView2Loader.dll。");
                }
                embeddedLoader = ReadAllBytes(stream);
            }

            if (!File.Exists(loaderPath) || !HashesMatch(loaderPath, embeddedLoader))
            {
                string temporaryPath = loaderPath + ".tmp";
                File.WriteAllBytes(temporaryPath, embeddedLoader);
                if (File.Exists(loaderPath))
                {
                    File.Delete(loaderPath);
                }
                File.Move(temporaryPath, loaderPath);
            }

            if (LoadLibrary(loaderPath) == IntPtr.Zero)
            {
                throw new InvalidOperationException("无法加载 WebView2 原生组件，请确认当前系统为 Windows x64。");
            }
        }

        public static Stream Open(string name)
        {
            return Assembly.GetExecutingAssembly().GetManifestResourceStream(ResourcePrefix + name);
        }

        public static string UserDataDirectory
        {
            get { return Path.Combine(CacheRoot, "WebView2"); }
        }

        private static bool HashesMatch(string path, byte[] expected)
        {
            using (SHA256 sha256 = SHA256.Create())
            using (FileStream stream = File.OpenRead(path))
            {
                byte[] actualHash = sha256.ComputeHash(stream);
                byte[] expectedHash = sha256.ComputeHash(expected);
                return actualHash.SequenceEqual(expectedHash);
            }
        }

        public static byte[] ReadAllBytes(Stream stream)
        {
            using (MemoryStream memory = new MemoryStream())
            {
                stream.CopyTo(memory);
                return memory.ToArray();
            }
        }

        [DllImport("kernel32", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern IntPtr LoadLibrary(string fileName);
    }

    internal sealed class CitationMapForm : Form
    {
        private readonly WebView2 webView;
        private readonly WordStaDispatcher wordDispatcher;
        private readonly NativeApiRouter router;
        private readonly Dictionary<string, byte[]> webFiles;

        public CitationMapForm()
        {
            Text = "Citation Map 引用地图";
            Width = 1280;
            Height = 820;
            MinimumSize = new Size(960, 640);
            StartPosition = FormStartPosition.CenterScreen;
            Icon = LoadWindowIcon();

            webFiles = LoadWebFiles();
            wordDispatcher = new WordStaDispatcher();
            router = new NativeApiRouter(wordDispatcher);
            webView = new WebView2();
            webView.Dock = DockStyle.Fill;
            Controls.Add(webView);

            Shown += OnShown;
            FormClosed += OnFormClosed;
        }

        private async void OnShown(object sender, EventArgs eventArgs)
        {
            Shown -= OnShown;
            try
            {
                Directory.CreateDirectory(EmbeddedResources.UserDataDirectory);
                CoreWebView2Environment environment = await CoreWebView2Environment.CreateAsync(
                    null,
                    EmbeddedResources.UserDataDirectory,
                    null);
                await webView.EnsureCoreWebView2Async(environment);

                webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;
                webView.CoreWebView2.Settings.AreDevToolsEnabled = false;
                webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
                webView.CoreWebView2.AddWebResourceRequestedFilter(
                    "https://citation-map.local/*",
                    CoreWebView2WebResourceContext.All);
                webView.CoreWebView2.WebResourceRequested += OnWebResourceRequested;
                webView.CoreWebView2.DownloadStarting += OnDownloadStarting;
                webView.CoreWebView2.Navigate("https://citation-map.local/");
            }
            catch (WebView2RuntimeNotFoundException)
            {
                ShowStartupError(
                    "未检测到 Microsoft Edge WebView2 Runtime。\r\n\r\n" +
                    "请安装或修复 Microsoft Edge WebView2 Runtime 后重新打开 Citation Map。");
            }
            catch (Exception exception)
            {
                ShowStartupError("网页界面加载失败。\r\n\r\n" + exception.Message);
            }
        }

        private async void OnWebResourceRequested(
            object sender,
            CoreWebView2WebResourceRequestedEventArgs eventArgs)
        {
            CoreWebView2Deferral deferral = eventArgs.GetDeferral();
            try
            {
                Uri uri = new Uri(eventArgs.Request.Uri);
                NativeResponse response;
                if (uri.AbsolutePath.StartsWith("/api/", StringComparison.OrdinalIgnoreCase))
                {
                    string requestBody = ReadRequestBody(eventArgs.Request.Content);
                    response = await router.RouteAsync(eventArgs.Request.Method, uri, requestBody);
                }
                else
                {
                    response = ResolveStaticFile(uri.AbsolutePath);
                }

                MemoryStream body = new MemoryStream(response.Body, false);
                string headers = "Content-Type: " + response.ContentType + "\r\nCache-Control: no-store";
                eventArgs.Response = webView.CoreWebView2.Environment.CreateWebResourceResponse(
                    body,
                    response.StatusCode,
                    response.ReasonPhrase,
                    headers);
            }
            catch (Exception exception)
            {
                NativeResponse error = NativeResponse.Json(
                    500,
                    NativeApiRouter.SerializeError("本地请求处理失败：" + exception.Message));
                eventArgs.Response = webView.CoreWebView2.Environment.CreateWebResourceResponse(
                    new MemoryStream(error.Body, false),
                    error.StatusCode,
                    error.ReasonPhrase,
                    "Content-Type: application/json; charset=utf-8\r\nCache-Control: no-store");
            }
            finally
            {
                deferral.Complete();
            }
        }

        private void OnDownloadStarting(object sender, CoreWebView2DownloadStartingEventArgs eventArgs)
        {
            CoreWebView2Deferral deferral = eventArgs.GetDeferral();
            try
            {
                string suggestedName = Path.GetFileName(eventArgs.ResultFilePath);
                using (SaveFileDialog dialog = new SaveFileDialog())
                {
                    dialog.FileName = suggestedName;
                    dialog.Filter = BuildDownloadFilter(Path.GetExtension(suggestedName));
                    dialog.AddExtension = true;
                    dialog.OverwritePrompt = true;
                    if (dialog.ShowDialog(this) == DialogResult.OK)
                    {
                        eventArgs.ResultFilePath = dialog.FileName;
                        eventArgs.Handled = true;
                    }
                    else
                    {
                        eventArgs.Cancel = true;
                        eventArgs.Handled = true;
                    }
                }
            }
            finally
            {
                deferral.Complete();
            }
        }

        private NativeResponse ResolveStaticFile(string absolutePath)
        {
            string path = Uri.UnescapeDataString(absolutePath).TrimStart('/');
            if (string.IsNullOrEmpty(path))
            {
                path = "index.html";
            }

            byte[] content;
            if (!webFiles.TryGetValue(path, out content))
            {
                if (!Path.HasExtension(path) && webFiles.TryGetValue("index.html", out content))
                {
                    return NativeResponse.Bytes(200, "text/html; charset=utf-8", content);
                }
                return NativeResponse.Text(404, "text/plain; charset=utf-8", "Not found");
            }
            return NativeResponse.Bytes(200, MimeType(path), content);
        }

        private static Dictionary<string, byte[]> LoadWebFiles()
        {
            Dictionary<string, byte[]> files = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            using (Stream stream = EmbeddedResources.Open("WebApp.zip"))
            {
                if (stream == null)
                {
                    throw new InvalidOperationException("程序中缺少网页资源。");
                }
                using (ZipArchive archive = new ZipArchive(stream, ZipArchiveMode.Read, false))
                {
                    foreach (ZipArchiveEntry entry in archive.Entries)
                    {
                        if (string.IsNullOrEmpty(entry.Name))
                        {
                            continue;
                        }
                        using (Stream entryStream = entry.Open())
                        {
                            files[entry.FullName.Replace('\\', '/')] = EmbeddedResources.ReadAllBytes(entryStream);
                        }
                    }
                }
            }
            return files;
        }

        private static string ReadRequestBody(Stream stream)
        {
            if (stream == null)
            {
                return "{}";
            }
            if (stream.CanSeek)
            {
                stream.Position = 0;
            }
            using (StreamReader reader = new StreamReader(stream, Encoding.UTF8, true, 1024, true))
            {
                string body = reader.ReadToEnd();
                return string.IsNullOrEmpty(body) ? "{}" : body;
            }
        }

        private static Icon LoadWindowIcon()
        {
            try
            {
                using (Stream stream = EmbeddedResources.Open("AppIcon.png"))
                using (Bitmap bitmap = new Bitmap(stream))
                {
                    IntPtr handle = bitmap.GetHicon();
                    try
                    {
                        return (Icon)Icon.FromHandle(handle).Clone();
                    }
                    finally
                    {
                        DestroyIcon(handle);
                    }
                }
            }
            catch
            {
                return SystemIcons.Application;
            }
        }

        private void ShowStartupError(string message)
        {
            MessageBox.Show(this, message, "Citation Map", MessageBoxButtons.OK, MessageBoxIcon.Error);
            Close();
        }

        private void OnFormClosed(object sender, FormClosedEventArgs eventArgs)
        {
            if (webView.CoreWebView2 != null)
            {
                webView.CoreWebView2.WebResourceRequested -= OnWebResourceRequested;
                webView.CoreWebView2.DownloadStarting -= OnDownloadStarting;
            }
            wordDispatcher.Dispose();
            router.Dispose();
        }

        private static string MimeType(string path)
        {
            switch (Path.GetExtension(path).ToLowerInvariant())
            {
                case ".html": return "text/html; charset=utf-8";
                case ".js": return "text/javascript; charset=utf-8";
                case ".css": return "text/css; charset=utf-8";
                case ".json": return "application/json; charset=utf-8";
                case ".png": return "image/png";
                case ".svg": return "image/svg+xml";
                case ".ico": return "image/x-icon";
                case ".woff2": return "font/woff2";
                default: return "application/octet-stream";
            }
        }

        private static string BuildDownloadFilter(string extension)
        {
            switch (extension.ToLowerInvariant())
            {
                case ".md": return "Markdown 报告 (*.md)|*.md|所有文件 (*.*)|*.*";
                case ".xlsx": return "Excel 工作簿 (*.xlsx)|*.xlsx|所有文件 (*.*)|*.*";
                case ".html": return "HTML 报告 (*.html)|*.html|所有文件 (*.*)|*.*";
                case ".docx": return "Word 文档 (*.docx)|*.docx|所有文件 (*.*)|*.*";
                default: return "所有文件 (*.*)|*.*";
            }
        }

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern bool DestroyIcon(IntPtr handle);
    }

    internal sealed class NativeApiRouter : IDisposable
    {
        private static readonly JavaScriptSerializer Serializer = CreateSerializer();
        private static readonly TimeSpan WordTimeout = TimeSpan.FromSeconds(120);
        private readonly WordStaDispatcher word;
        private readonly ZoteroLocalClient zotero;

        public NativeApiRouter(WordStaDispatcher wordDispatcher)
        {
            word = wordDispatcher;
            zotero = new ZoteroLocalClient();
        }

        public async Task<NativeResponse> RouteAsync(string method, Uri uri, string body)
        {
            try
            {
                if (method == "GET" && uri.AbsolutePath == "/api/word/status")
                {
                    Dictionary<string, object> status = await WithWordTimeout(word.Invoke(WordComBridge.GetStatus));
                    return JsonResponse(200, status);
                }
                if (method == "POST" && uri.AbsolutePath == "/api/word/scan")
                {
                    Dictionary<string, object> scan = await WithWordTimeout(word.Invoke(WordComBridge.Scan));
                    return JsonResponse(IsFalse(scan, "ok") ? 400 : 200, scan);
                }
                if (method == "POST" && uri.AbsolutePath == "/api/word/navigate")
                {
                    Dictionary<string, object> payload = DeserializeObject(body);
                    Dictionary<string, object> result = await WithWordTimeout(
                        word.Invoke(delegate() { return WordComBridge.Navigate(payload); }));
                    return JsonResponse(IsFalse(result, "ok") ? 400 : 200, result);
                }
                if (method == "GET" && uri.AbsolutePath == "/api/zotero/status")
                {
                    return JsonResponse(200, await zotero.GetStatusAsync());
                }
                if (method == "GET" && uri.AbsolutePath == "/api/zotero/raw/collections")
                {
                    return JsonResponse(200, new Dictionary<string, object>
                    {
                        { "ok", true },
                        { "collections", await zotero.GetAllAsync("/api/users/0/collections") }
                    });
                }

                Match itemsMatch = Regex.Match(
                    uri.AbsolutePath,
                    @"^/api/zotero/raw/collections/([^/]+)/items$",
                    RegexOptions.IgnoreCase);
                if (method == "GET" && itemsMatch.Success)
                {
                    string collectionKey = Uri.UnescapeDataString(itemsMatch.Groups[1].Value);
                    string endpoint = "/api/users/0/collections/" + Uri.EscapeDataString(collectionKey) + "/items";
                    return JsonResponse(200, new Dictionary<string, object>
                    {
                        { "ok", true },
                        { "items", await zotero.GetAllAsync(endpoint) }
                    });
                }

                return NativeResponse.Json(404, SerializeError("请求的本地接口不存在。"));
            }
            catch (TimeoutException exception)
            {
                return NativeResponse.Json(504, SerializeError(exception.Message));
            }
            catch (Exception exception)
            {
                return NativeResponse.Json(500, SerializeError(exception.Message));
            }
        }

        public static string SerializeError(string message)
        {
            return Serializer.Serialize(new Dictionary<string, object>
            {
                { "ok", false },
                { "message", message }
            });
        }

        private static NativeResponse JsonResponse(int statusCode, object payload)
        {
            return NativeResponse.Json(statusCode, Serializer.Serialize(payload));
        }

        private static Dictionary<string, object> DeserializeObject(string json)
        {
            object value = Serializer.DeserializeObject(string.IsNullOrEmpty(json) ? "{}" : json);
            Dictionary<string, object> dictionary = value as Dictionary<string, object>;
            return dictionary ?? new Dictionary<string, object>();
        }

        private static bool IsFalse(Dictionary<string, object> value, string key)
        {
            object result;
            return value.TryGetValue(key, out result) && result is bool && !(bool)result;
        }

        private static async Task<T> WithWordTimeout<T>(Task<T> task)
        {
            Task delay = Task.Delay(WordTimeout);
            Task completed = await Task.WhenAny(task, delay);
            if (completed != task)
            {
                throw new TimeoutException("Word 操作超过 120 秒仍未完成。请确认 Word 没有打开对话框后重试。");
            }
            return await task;
        }

        private static JavaScriptSerializer CreateSerializer()
        {
            JavaScriptSerializer serializer = new JavaScriptSerializer();
            serializer.MaxJsonLength = int.MaxValue;
            serializer.RecursionLimit = 256;
            return serializer;
        }

        public void Dispose()
        {
            zotero.Dispose();
        }
    }

    internal sealed class NativeResponse
    {
        public int StatusCode;
        public string ReasonPhrase;
        public string ContentType;
        public byte[] Body;

        public static NativeResponse Json(int statusCode, string json)
        {
            return Text(statusCode, "application/json; charset=utf-8", json);
        }

        public static NativeResponse Text(int statusCode, string contentType, string text)
        {
            return Bytes(statusCode, contentType, Encoding.UTF8.GetBytes(text));
        }

        public static NativeResponse Bytes(int statusCode, string contentType, byte[] bytes)
        {
            NativeResponse response = new NativeResponse();
            response.StatusCode = statusCode;
            response.ReasonPhrase = statusCode >= 200 && statusCode < 300 ? "OK" : "Error";
            response.ContentType = contentType;
            response.Body = bytes;
            return response;
        }
    }

    internal sealed class WordStaDispatcher : IDisposable
    {
        private readonly BlockingCollection<Action> queue = new BlockingCollection<Action>();
        private readonly Thread thread;

        public WordStaDispatcher()
        {
            thread = new Thread(Run);
            thread.IsBackground = true;
            thread.Name = "Citation Map Word COM";
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
        }

        public Task<T> Invoke<T>(Func<T> action)
        {
            TaskCompletionSource<T> completion = new TaskCompletionSource<T>();
            try
            {
                queue.Add(delegate()
                {
                    try
                    {
                        completion.SetResult(action());
                    }
                    catch (Exception exception)
                    {
                        completion.SetException(exception);
                    }
                });
            }
            catch (InvalidOperationException)
            {
                completion.SetException(new ObjectDisposedException("WordStaDispatcher"));
            }
            return completion.Task;
        }

        private void Run()
        {
            foreach (Action action in queue.GetConsumingEnumerable())
            {
                action();
            }
        }

        public void Dispose()
        {
            queue.CompleteAdding();
        }
    }

    internal static class WordComBridge
    {
        public static Dictionary<string, object> GetStatus()
        {
            object word = null;
            object documents = null;
            object document = null;
            object paragraphs = null;
            object fields = null;
            try
            {
                word = TryGetWord();
                if (word == null)
                {
                    return Result(true,
                        "wordRunning", false,
                        "hasDocument", false,
                        "message", "Word is not running.");
                }

                dynamic wordObject = word;
                documents = wordObject.Documents;
                int documentCount = Convert.ToInt32(((dynamic)documents).Count);
                if (documentCount < 1)
                {
                    return Result(true,
                        "wordRunning", true,
                        "hasDocument", false,
                        "message", "Word is running, but no document is open.");
                }

                document = wordObject.ActiveDocument;
                paragraphs = ((dynamic)document).Paragraphs;
                fields = ((dynamic)document).Fields;
                return Result(true,
                    "wordRunning", true,
                    "hasDocument", true,
                    "documentName", SafeString(delegate() { return ((dynamic)document).Name; }),
                    "documentTitle", GetDocumentTitle(document),
                    "paragraphCount", Convert.ToInt32(((dynamic)paragraphs).Count),
                    "fieldCount", Convert.ToInt32(((dynamic)fields).Count));
            }
            finally
            {
                Release(fields);
                Release(paragraphs);
                Release(document);
                Release(documents);
                Release(word);
            }
        }

        public static Dictionary<string, object> Scan()
        {
            Stopwatch stopwatch = Stopwatch.StartNew();
            object word = null;
            object documents = null;
            object document = null;
            object content = null;
            object paragraphs = null;
            object fields = null;
            try
            {
                word = TryGetWord();
                if (word == null)
                {
                    return Result(false, "message", "Word is not running. Open a Word document, then scan again.");
                }

                dynamic wordObject = word;
                documents = wordObject.Documents;
                if (Convert.ToInt32(((dynamic)documents).Count) < 1)
                {
                    return Result(false, "message", "Word is running, but no document is open.");
                }

                document = wordObject.ActiveDocument;
                content = ((dynamic)document).Content;
                string xml = Convert.ToString(((dynamic)content).WordOpenXML);
                paragraphs = ((dynamic)document).Paragraphs;
                fields = ((dynamic)document).Fields;
                string documentName = SafeString(delegate() { return ((dynamic)document).Name; });
                string documentKey = SafeString(delegate() { return ((dynamic)document).FullName; });
                if (string.IsNullOrEmpty(documentKey))
                {
                    documentKey = documentName;
                }

                long snapshotMs = stopwatch.ElapsedMilliseconds;
                Dictionary<string, object> result = Result(true,
                    "documentName", documentName,
                    "documentTitle", GetDocumentTitle(document),
                    "documentKey", documentKey,
                    "documentSaved", SafeBoolean(delegate() { return ((dynamic)document).Saved; }),
                    "paragraphCount", Convert.ToInt32(((dynamic)paragraphs).Count),
                    "fieldCount", Convert.ToInt32(((dynamic)fields).Count),
                    "documentXml", xml,
                    "contentHash", Sha256(xml));
                result["scanMeta"] = ResultWithoutOk(
                    "mode", "word_open_xml",
                    "cached", false,
                    "snapshotMs", snapshotMs,
                    "parseMs", 0,
                    "totalMs", stopwatch.ElapsedMilliseconds);
                return result;
            }
            finally
            {
                Release(fields);
                Release(paragraphs);
                Release(content);
                Release(document);
                Release(documents);
                Release(word);
            }
        }

        public static Dictionary<string, object> Navigate(Dictionary<string, object> payload)
        {
            object word = null;
            object documents = null;
            object document = null;
            try
            {
                word = TryGetWord();
                if (word == null)
                {
                    return Result(false, "message", "Word is not running.");
                }

                dynamic wordObject = word;
                documents = wordObject.Documents;
                if (Convert.ToInt32(((dynamic)documents).Count) < 1)
                {
                    return Result(false, "message", "Word is running, but no document is open.");
                }
                document = wordObject.ActiveDocument;

                string locatorId = GetString(payload, "locatorId");
                int paragraphIndex = GetInt(payload, "paragraphIndex");
                string formattedCitation = Normalize(GetString(payload, "formattedCitation"));

                if (NavigateZoteroField(word, document, locatorId, formattedCitation) ||
                    NavigateSavedRange(word, document, locatorId) ||
                    NavigateParagraph(word, document, paragraphIndex))
                {
                    return Result(true);
                }

                return Result(false,
                    "message",
                    "The saved Word location is no longer valid. Scan again, then retry.");
            }
            finally
            {
                Release(document);
                Release(documents);
                Release(word);
            }
        }

        private static bool NavigateZoteroField(
            object word,
            object document,
            string locatorId,
            string formattedCitation)
        {
            Match match = Regex.Match(locatorId ?? "", @"^zotero:(\d+):(\d+)(?::(.+))?$");
            if (!match.Success)
            {
                return false;
            }

            int targetIndex = int.Parse(match.Groups[1].Value);
            string targetCitationId = match.Groups[3].Success
                ? Uri.UnescapeDataString(match.Groups[3].Value)
                : "";
            object fields = null;
            try
            {
                fields = ((dynamic)document).Fields;
                int zoteroIndex = 0;
                int count = Convert.ToInt32(((dynamic)fields).Count);
                for (int index = 1; index <= count; index++)
                {
                    object field = null;
                    object codeRange = null;
                    object resultRange = null;
                    try
                    {
                        field = ((dynamic)fields).Item(index);
                        codeRange = ((dynamic)field).Code;
                        string code = SafeString(delegate() { return ((dynamic)codeRange).Text; });
                        if (!code.Contains("ZOTERO_ITEM") && !code.Contains("CSL_CITATION"))
                        {
                            continue;
                        }

                        zoteroIndex++;
                        bool citationIdMatches = !string.IsNullOrEmpty(targetCitationId) && code.Contains(targetCitationId);
                        bool ordinalMatches = zoteroIndex == targetIndex;
                        bool resultMatches = false;
                        resultRange = ((dynamic)field).Result;
                        if (ordinalMatches && string.IsNullOrEmpty(targetCitationId))
                        {
                            string result = Normalize(SafeString(delegate() { return ((dynamic)resultRange).Text; }));
                            resultMatches = string.IsNullOrEmpty(formattedCitation) || result == formattedCitation;
                        }

                        if (citationIdMatches || (ordinalMatches && resultMatches))
                        {
                            ((dynamic)resultRange).Select();
                            ((dynamic)word).Activate();
                            return true;
                        }
                    }
                    catch
                    {
                    }
                    finally
                    {
                        Release(resultRange);
                        Release(codeRange);
                        Release(field);
                    }
                }
            }
            finally
            {
                Release(fields);
            }
            return false;
        }

        private static bool NavigateSavedRange(object word, object document, string locatorId)
        {
            Match match = Regex.Match(locatorId ?? "", @"^field:\d+:(\d+):(\d+):(\d+)$");
            if (!match.Success)
            {
                return false;
            }

            object range = null;
            try
            {
                range = ((dynamic)document).Range(
                    int.Parse(match.Groups[1].Value),
                    int.Parse(match.Groups[2].Value));
                ((dynamic)range).Select();
                ((dynamic)word).Activate();
                return true;
            }
            catch
            {
                return false;
            }
            finally
            {
                Release(range);
            }
        }

        private static bool NavigateParagraph(object word, object document, int paragraphIndex)
        {
            if (paragraphIndex < 1)
            {
                return false;
            }

            object paragraphs = null;
            object paragraph = null;
            object range = null;
            try
            {
                paragraphs = ((dynamic)document).Paragraphs;
                if (paragraphIndex > Convert.ToInt32(((dynamic)paragraphs).Count))
                {
                    return false;
                }
                paragraph = ((dynamic)paragraphs).Item(paragraphIndex);
                range = ((dynamic)paragraph).Range;
                ((dynamic)range).Select();
                ((dynamic)word).Activate();
                return true;
            }
            catch
            {
                return false;
            }
            finally
            {
                Release(range);
                Release(paragraph);
                Release(paragraphs);
            }
        }

        private static object TryGetWord()
        {
            try
            {
                return Marshal.GetActiveObject("Word.Application");
            }
            catch (COMException)
            {
                return null;
            }
        }

        private static string GetDocumentTitle(object document)
        {
            object properties = null;
            object titleProperty = null;
            try
            {
                properties = ((dynamic)document).BuiltInDocumentProperties;
                titleProperty = ((dynamic)properties).Item("Title");
                string title = Convert.ToString(((dynamic)titleProperty).Value);
                if (!string.IsNullOrWhiteSpace(title))
                {
                    return title;
                }
            }
            catch
            {
            }
            finally
            {
                Release(titleProperty);
                Release(properties);
            }
            return SafeString(delegate() { return ((dynamic)document).Name; });
        }

        private static string Sha256(string value)
        {
            using (SHA256 hash = SHA256.Create())
            {
                byte[] bytes = hash.ComputeHash(Encoding.UTF8.GetBytes(value ?? ""));
                StringBuilder result = new StringBuilder(bytes.Length * 2);
                foreach (byte item in bytes)
                {
                    result.Append(item.ToString("x2"));
                }
                return result.ToString();
            }
        }

        private static string Normalize(string value)
        {
            return Regex.Replace(value ?? "", @"\s+", " ").Trim();
        }

        private static string GetString(Dictionary<string, object> value, string key)
        {
            object result;
            return value.TryGetValue(key, out result) && result != null ? Convert.ToString(result) : "";
        }

        private static int GetInt(Dictionary<string, object> value, string key)
        {
            object result;
            int number;
            return value.TryGetValue(key, out result) && int.TryParse(Convert.ToString(result), out number)
                ? number
                : 0;
        }

        private static string SafeString(Func<object> reader)
        {
            try { return Convert.ToString(reader()) ?? ""; }
            catch { return ""; }
        }

        private static bool SafeBoolean(Func<object> reader)
        {
            try { return Convert.ToBoolean(reader()); }
            catch { return false; }
        }

        private static Dictionary<string, object> Result(bool ok, params object[] values)
        {
            Dictionary<string, object> result = new Dictionary<string, object>();
            result["ok"] = ok;
            AddValues(result, values);
            return result;
        }

        private static Dictionary<string, object> ResultWithoutOk(params object[] values)
        {
            Dictionary<string, object> result = new Dictionary<string, object>();
            AddValues(result, values);
            return result;
        }

        private static void AddValues(Dictionary<string, object> result, object[] values)
        {
            for (int index = 0; index + 1 < values.Length; index += 2)
            {
                result[Convert.ToString(values[index])] = values[index + 1];
            }
        }

        private static void Release(object value)
        {
            if (value == null || !Marshal.IsComObject(value))
            {
                return;
            }
            try { Marshal.FinalReleaseComObject(value); }
            catch { }
        }
    }

    internal sealed class ZoteroLocalClient : IDisposable
    {
        private readonly HttpClient client;
        private readonly JavaScriptSerializer serializer;

        public ZoteroLocalClient()
        {
            HttpClientHandler handler = new HttpClientHandler();
            handler.UseProxy = false;
            client = new HttpClient(handler);
            client.BaseAddress = new Uri("http://127.0.0.1:23119");
            client.Timeout = TimeSpan.FromSeconds(10);
            client.DefaultRequestHeaders.Add("Zotero-API-Version", "3");
            serializer = new JavaScriptSerializer();
            serializer.MaxJsonLength = int.MaxValue;
            serializer.RecursionLimit = 256;
        }

        public async Task<Dictionary<string, object>> GetStatusAsync()
        {
            try
            {
                using (HttpResponseMessage response = await client.GetAsync("/api/users/0/collections?limit=1"))
                {
                    response.EnsureSuccessStatusCode();
                    string version = Header(response, "X-Zotero-Version");
                    string apiVersion = Header(response, "Zotero-API-Version");
                    return new Dictionary<string, object>
                    {
                        { "ok", true },
                        { "running", true },
                        { "version", version },
                        { "apiVersion", string.IsNullOrEmpty(apiVersion) ? "3" : apiVersion }
                    };
                }
            }
            catch (Exception exception)
            {
                return new Dictionary<string, object>
                {
                    { "ok", true },
                    { "running", false },
                    { "message", "Zotero 本地 API 不可用。请启动 Zotero 并确认本地 API 已启用。" },
                    { "detail", exception.Message }
                };
            }
        }

        public async Task<List<object>> GetAllAsync(string endpoint)
        {
            const int limit = 100;
            List<object> result = new List<object>();
            int start = 0;
            int total = int.MaxValue;

            while (start < total)
            {
                string separator = endpoint.Contains("?") ? "&" : "?";
                string requestUri = endpoint + separator + "limit=" + limit + "&start=" + start + "&include=data";
                using (HttpResponseMessage response = await client.GetAsync(requestUri))
                {
                    string json = await response.Content.ReadAsStringAsync();
                    if (!response.IsSuccessStatusCode)
                    {
                        throw new InvalidOperationException(
                            "Zotero 本地 API 返回 HTTP " + (int)response.StatusCode + "。");
                    }

                    object[] page = serializer.DeserializeObject(json) as object[];
                    if (page == null)
                    {
                        page = new object[0];
                    }
                    result.AddRange(page);
                    int parsedTotal;
                    total = int.TryParse(Header(response, "Total-Results"), out parsedTotal)
                        ? parsedTotal
                        : result.Count;
                    if (page.Length == 0)
                    {
                        break;
                    }
                    start += page.Length;
                }
            }
            return result;
        }

        private static string Header(HttpResponseMessage response, string name)
        {
            IEnumerable<string> values;
            return response.Headers.TryGetValues(name, out values) ? values.FirstOrDefault() ?? "" : "";
        }

        public void Dispose()
        {
            client.Dispose();
        }
    }
}
