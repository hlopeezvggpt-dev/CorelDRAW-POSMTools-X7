using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

internal sealed class PackageInfo {
    public string version { get; set; }
    public string path { get; set; }
    public string sha256 { get; set; }
    public string changes { get; set; }
}

internal sealed class Setup : Form {
    const string BundledVersion = "1.11";
    const string Repository = "hlopeezvggpt-dev/CorelDRAW-POSMTools-X7";
    const string GmsName = "POSMToolsX7.gms";
    static readonly string AppDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "POSMToolsX7");
    static readonly string GmsDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"Corel\CorelDRAW Graphics Suite X7\Draw\GMS");
    static readonly string Target = Path.Combine(GmsDir, GmsName);
    static readonly string State = Path.Combine(AppDir, "installed.json"), TokenFile = Path.Combine(AppDir, "github-token.dat");
    static readonly string Backups = Path.Combine(AppDir, "backups");
    readonly JavaScriptSerializer json = new JavaScriptSerializer();
    readonly Label installed = new Label(), status = new Label();
    readonly TextBox token = new TextBox(), notes = new TextBox();
    readonly CheckBox remember = new CheckBox();
    readonly Button install = new Button(), check = new Button(), rollback = new Button(), remove = new Button();
    bool busy;

    [STAThread] static void Main(string[] args) {
        if (args.Length == 1 && args[0] == "--self-test") { SelfTest(); return; }
        Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new Setup());
    }

    Setup() {
        Text = "POSMTools X7 — установка и обновление"; ClientSize = new Size(630, 462);
        MinimumSize = new Size(646, 501); StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 10); BackColor = Color.White;
        var title = new Label { Text = "POSMTools X7", Font = new Font("Segoe UI Semibold", 23), AutoSize = true, Location = new Point(22, 17) };
        Controls.Add(title);
        LabelAt("Макросы для CorelDRAW X7 • установка для текущего пользователя", 22, 62, 580);
        installed.SetBounds(22, 94, 586, 24); Controls.Add(installed);
        LabelAt("Обновления из приватного GitHub", 22, 130, 580);
        LabelAt("Личный токен с правом Contents: Read (необязательно для установки)", 22, 155, 580);
        token.SetBounds(22, 181, 586, 29); token.UseSystemPasswordChar = true; Controls.Add(token);
        remember.Text = "Запомнить токен на этом ПК (защищено Windows)"; remember.SetBounds(22, 218, 586, 27); Controls.Add(remember);
        ButtonAt(install, "Установить 1.11", 22, 256, 176, delegate { RunAction(InstallBundled); });
        ButtonAt(check, "Проверить обновления", 216, 256, 200, delegate { CheckUpdates(false); });
        ButtonAt(rollback, "Откатить версию", 22, 303, 176, delegate { RunAction(Rollback); });
        ButtonAt(remove, "Удалить макрос", 216, 303, 200, delegate { RunAction(Remove); });
        var hotkeys = new Button(); ButtonAt(hotkeys, "Горячие клавиши", 430, 303, 178, delegate { ShowHotkeys(); });
        status.SetBounds(22, 352, 586, 28); status.AutoEllipsis = true; Controls.Add(status);
        notes.SetBounds(22, 384, 586, 59); notes.Multiline = true; notes.ReadOnly = true; notes.ScrollBars = ScrollBars.Vertical;
        notes.Text = "При первой установке назначьте Alt+Q, Alt+E, Alt+R, Alt+T в CorelDRAW. При обновлениях имя проекта сохраняется; другие макросы не изменяются."; Controls.Add(notes);
        LoadToken(); RefreshState();
        Shown += delegate { if (token.TextLength > 0) CheckUpdates(true); };
    }

    void LabelAt(string text, int x, int y, int width) { Controls.Add(new Label { Text = text, Bounds = new Rectangle(x, y, width, 25), AutoEllipsis = true }); }
    void ButtonAt(Button b, string label, int x, int y, int w, EventHandler handle) { b.Text = label; b.SetBounds(x,y,w,37); b.Click += handle; Controls.Add(b); }
    void SetStatus(string s) { status.Text = s; }
    void ShowHotkeys() { MessageBox.Show(this,"Один раз после установки откройте CorelDRAW X7 → Ctrl+J → Рабочее пространство → Настройка → Команды → Макросы. Выберите проект POSMToolsX7 и функции:\r\n\r\nAlt+Q — POSMTools.RotateLeft90\r\nAlt+E — POSMTools.RotateRight90\r\nAlt+R — POSMTools.ResizeAndCenterSheet\r\nAlt+T — POSMTools.OptimizeStockSheet\r\n\r\nПроверьте конфликты и назначьте только нужные клавиши. Существующие макросы и рабочее пространство установщик не меняет.",Text,MessageBoxButtons.OK,MessageBoxIcon.Information); }
    void RefreshState() {
        var current = InstalledInfo();
        installed.Text = "Установлено: " + (current != null ? current.version : File.Exists(Target) ? "неизвестная версия" : "нет") + "   |   В комплекте: " + BundledVersion;
        rollback.Enabled = !busy && Directory.Exists(Backups) && Directory.GetFiles(Backups, "*.gms").Length > 0;
        remove.Enabled = !busy && File.Exists(Target);
        install.Enabled = check.Enabled = !busy;
    }
    void RunAction(Action action) { try { action(); } catch (Exception ex) { SetStatus("Ошибка: " + ex.Message); MessageBox.Show(this, ex.Message, "POSMTools", MessageBoxButtons.OK, MessageBoxIcon.Warning); } finally { RefreshState(); } }
    bool IsCorelInstalled() { return Type.GetTypeFromProgID("CorelDRAW.Application.17") != null || Directory.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"Corel\CorelDRAW Graphics Suite X7")); }
    static void RequireClosedCorel() { if (Process.GetProcessesByName("CorelDRW").Length > 0) throw new InvalidOperationException("Сохраните работу и закройте CorelDRAW перед изменением макроса."); }
    static string Hash(byte[] b) { using (SHA256 h = SHA256.Create()) return String.Concat(h.ComputeHash(b).Select(x=>x.ToString("x2"))); }
    static byte[] EmbeddedGms() { using(Stream s=Assembly.GetExecutingAssembly().GetManifestResourceStream("POSMToolsX7.gms")) { if(s==null)throw new InvalidOperationException("Встроенный макрос отсутствует."); using(var m=new MemoryStream()){s.CopyTo(m);return m.ToArray();} } }
    static bool IsGms(byte[] data) { byte[] sig={0x47,0x4d,0x53,0x01}; return data!=null && data.Length>=1024 && sig.SequenceEqual(data.Take(4)); }
    static void ValidatePackage(PackageInfo info, byte[] data) { Version v; if(info==null || !Version.TryParse(info.version,out v) || !IsGms(data) || String.IsNullOrEmpty(info.sha256) || !String.Equals(Hash(data),info.sha256,StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Пакет макроса не прошёл проверку целостности."); }
    PackageInfo InstalledInfo() { try { if(!File.Exists(State)||!File.Exists(Target))return null;var p=json.Deserialize<PackageInfo>(File.ReadAllText(State));Version version;return p!=null&&Version.TryParse(p.version,out version)&&String.Equals(p.sha256,Hash(File.ReadAllBytes(Target)),StringComparison.OrdinalIgnoreCase)?p:null; } catch { return null; } }
    void WriteInfo(PackageInfo p) { Directory.CreateDirectory(AppDir); File.WriteAllText(State,json.Serialize(p),new UTF8Encoding(false)); }
    void BackupCurrent() {
        if(!File.Exists(Target))return;
        Directory.CreateDirectory(Backups); var previous=InstalledInfo();
        string file=Path.Combine(Backups,DateTime.UtcNow.ToString("yyyyMMdd-HHmmss-fffffff")+".gms");
        File.Copy(Target,file,false);
        if(previous!=null)File.WriteAllText(file+".json",json.Serialize(previous),new UTF8Encoding(false));
    }
    static void Replace(string target, byte[] data) {
        Directory.CreateDirectory(Path.GetDirectoryName(target)); string temp=target+"."+Guid.NewGuid().ToString("N")+".tmp";
        try { File.WriteAllBytes(temp,data); if(File.Exists(target))File.Replace(temp,target,null);else File.Move(temp,target); } finally { if(File.Exists(temp))File.Delete(temp); }
    }
    void InstallPackage(PackageInfo info, byte[] gms) {
        ValidatePackage(info,gms); if(!IsCorelInstalled())throw new InvalidOperationException("CorelDRAW X7 не найден на этом компьютере."); RequireClosedCorel();
        if(File.Exists(Target)&&InstalledInfo()==null&&MessageBox.Show(this,"Файл POSMToolsX7.gms уже существует, его версия неизвестна. Создать резервную копию и заменить только этот файл?",Text,MessageBoxButtons.OKCancel,MessageBoxIcon.Warning)!=DialogResult.OK)return;
        BackupCurrent(); Replace(Target,gms); WriteInfo(info); SetStatus("Установлена версия "+info.version+". Можно запускать CorelDRAW."); notes.Text=info.changes??""; TryInstallLauncher(); RefreshState();
    }
    void InstallBundled() {
        var old=InstalledInfo(); if(old!=null && new Version(old.version)>new Version(BundledVersion)){SetStatus("Уже установлена более свежая версия. Используйте откат при необходимости.");return;}
        var gms=EmbeddedGms(); InstallPackage(new PackageInfo{version=BundledVersion,path="installer/POSMToolsX7.gms",sha256=Hash(gms),changes="Версия 1.11: отдельное окно выбора отступов и разгруппировки. При первой установке назначьте горячие клавиши в CorelDRAW."},gms);
    }
    void TryInstallLauncher() {
        try {
            Directory.CreateDirectory(AppDir); string launcher=Path.Combine(AppDir,"POSMTools_X7_Setup.exe");
            if(!String.Equals(Path.GetFullPath(Application.ExecutablePath),Path.GetFullPath(launcher),StringComparison.OrdinalIgnoreCase)) File.Copy(Application.ExecutablePath,launcher,true);
            string programs=Environment.GetFolderPath(Environment.SpecialFolder.Programs); if(!Directory.Exists(programs))return;
            dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell")); dynamic link=shell.CreateShortcut(Path.Combine(programs,"POSMTools X7 - Обновление.lnk")); link.TargetPath=launcher;link.WorkingDirectory=AppDir;link.Save();
        }catch{ /* Macro installation succeeded even if a launcher could not be registered. */ }
    }
    void Rollback() {
        RequireClosedCorel(); if(!Directory.Exists(Backups))return;
        string file=Directory.GetFiles(Backups,"*.gms").OrderByDescending(x=>x,StringComparer.Ordinal).FirstOrDefault(); if(file==null){SetStatus("Резервных копий нет.");return;}
        byte[] data=File.ReadAllBytes(file); if(!IsGms(data))throw new InvalidDataException("Резервная копия повреждена.");
        PackageInfo info=null;if(File.Exists(file+".json")){info=json.Deserialize<PackageInfo>(File.ReadAllText(file+".json"));ValidatePackage(info,data);}
        if(MessageBox.Show(this,"Восстановить последнюю резервную копию "+(info!=null?info.version:"")+"? Текущий файл также будет сохранён.",Text,MessageBoxButtons.OKCancel)!=DialogResult.OK)return;
        BackupCurrent();Replace(Target,data);if(info!=null)WriteInfo(info);else if(File.Exists(State))File.Delete(State);SetStatus("Предыдущая версия восстановлена.");
    }
    void Remove() {
        RequireClosedCorel();if(!File.Exists(Target))return;
        if(MessageBox.Show(this,"Удалить только POSMToolsX7.gms? Резервная копия сохранится; остальные макросы не затрагиваются.",Text,MessageBoxButtons.OKCancel,MessageBoxIcon.Warning)!=DialogResult.OK)return;
        BackupCurrent();File.Delete(Target);if(File.Exists(State))File.Delete(State);SetStatus("Макрос удалён. Резервные копии сохранены.");
    }
    void LoadToken() { try { if(File.Exists(TokenFile)){token.Text=Encoding.UTF8.GetString(ProtectedData.Unprotect(File.ReadAllBytes(TokenFile),null,DataProtectionScope.CurrentUser));remember.Checked=true;} }catch{SetStatus("Сохранённый токен недоступен.");} }
    void SaveToken(string secret) { Directory.CreateDirectory(AppDir); if(remember.Checked && secret.Length>0)File.WriteAllBytes(TokenFile,ProtectedData.Protect(Encoding.UTF8.GetBytes(secret),null,DataProtectionScope.CurrentUser));else if(File.Exists(TokenFile))File.Delete(TokenFile); }
    sealed class TimedClient:WebClient { protected override WebRequest GetWebRequest(Uri u){var r=base.GetWebRequest(u);r.Timeout=20000;return r;} }
    static byte[] GetFromGitHub(string path,string secret) {
        if(!path.StartsWith("installer/",StringComparison.Ordinal) || path.Contains("..") || path.Contains("\\"))throw new InvalidDataException("Недопустимый путь пакета.");
        ServicePointManager.SecurityProtocol=(SecurityProtocolType)3072;
        using(var client=new TimedClient()) { client.Headers[HttpRequestHeader.UserAgent]="POSMToolsX7-Installer";client.Headers[HttpRequestHeader.Accept]="application/vnd.github.raw+json";if(secret.Length>0)client.Headers[HttpRequestHeader.Authorization]="Bearer "+secret;
            return client.DownloadData("https://api.github.com/repos/"+Repository+"/contents/"+path+"?ref=main"); }
    }
    void CheckUpdates(bool automatic) {
        if(busy)return;string secret=token.Text.Trim();if(!automatic){try{SaveToken(secret);}catch{SetStatus("Не удалось сохранить токен.");}}
        busy=true;RefreshState();SetStatus("Проверяю наличие новой версии…");
        Task.Factory.StartNew(delegate{var raw=GetFromGitHub("installer/update.json",secret);return json.Deserialize<PackageInfo>(Encoding.UTF8.GetString(raw));}).ContinueWith(t=>{
            busy=false;RefreshState();if(t.IsFaulted){SetStatus("Обновления недоступны. Проверьте интернет и доступ к GitHub.");if(!automatic)MessageBox.Show(this,"Для приватного репозитория нужен личный токен GitHub с правом чтения содержимого. Офлайн-установка по-прежнему доступна.",Text);return;}
            var p=t.Result;Version latest;if(p==null||!Version.TryParse(p.version,out latest)||p.path!="installer/POSMToolsX7.gms"||p.sha256==null||p.sha256.Length!=64){SetStatus("Получены неверные сведения об обновлении.");return;}
            var current=InstalledInfo();Version installedVersion=current!=null?new Version(current.version):new Version("0.0");notes.Text=p.changes??"";
            if(latest<=installedVersion){SetStatus("Установлена актуальная версия "+current.version+".");return;}
            SetStatus("Доступна версия "+p.version+".");if(MessageBox.Show(this,"Доступна версия "+p.version+".\r\n\r\n"+p.changes+"\r\n\r\nСкачать и установить?",Text,MessageBoxButtons.OKCancel,MessageBoxIcon.Information)!=DialogResult.OK)return;
            try{RequireClosedCorel();}catch(Exception ex){SetStatus(ex.Message);return;}
            busy=true;RefreshState();SetStatus("Скачиваю и проверяю пакет…");Task.Factory.StartNew(delegate{var bytes=GetFromGitHub(p.path,secret);ValidatePackage(p,bytes);return bytes;}).ContinueWith(download=>{
                busy=false;RefreshState();if(download.IsFaulted){SetStatus("Ошибка скачивания или проверки целостности. Текущая версия не изменена.");return;}RunAction(()=>InstallPackage(p,download.Result));
            },TaskScheduler.FromCurrentSynchronizationContext());
        },TaskScheduler.FromCurrentSynchronizationContext());
    }
    static void SelfTest() { var data=EmbeddedGms();var info=new PackageInfo{version=BundledVersion,sha256=Hash(data)};ValidatePackage(info,data);bool rejected=false;data[30]^=1;try{ValidatePackage(info,data);}catch(InvalidDataException){rejected=true;}if(!rejected)throw new Exception("Corrupt package accepted");var target=Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location),"POSMTools-selftest-"+Guid.NewGuid().ToString("N")+".tmp");try{Replace(target,new byte[]{1,2,3});Replace(target,new byte[]{4,5,6});if(!File.ReadAllBytes(target).SequenceEqual(new byte[]{4,5,6}))throw new Exception("Atomic replacement failed");}finally{if(File.Exists(target))File.Delete(target);} }
}
