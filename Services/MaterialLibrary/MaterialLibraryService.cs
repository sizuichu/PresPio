using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading;
using PresPio.MaterialLibrary;

namespace PresPio.MaterialLibrary
{
    /// <summary>
    /// 素材库本地文件存储服务（核心后端）。移植自 PPTShapeLibrary.ShapeLibraryService。
    /// 目录布局：%APPDATA%\iDeskPlus\MaterialLibrary\items\{id}\
    ///   meta.json      元数据
    ///   shape.pptx     Shape 收藏（单页演示文稿）
    ///   style.json     Style 收藏（样式属性）
    ///   preview.png    缩略图
    /// 设计要点（与源插件一致）：
    ///   - 跨进程 Mutex 串行化复合写操作；
    ///   - 原子写（写临时文件→File.Replace）防半写损坏；
    ///   - 2 秒 TTL 进程内缓存 + 任意写失效；
    ///   - 目录名即唯一身份，LoadMeta 强制以目录名覆盖 meta.Id（防导入数据重定向）；
    ///   - id 白名单校验杜绝路径穿越。
    /// </summary>
    public static class MaterialLibraryService
    {
        private const string MutexName = @"Local\iDeskPlus.MaterialLibraryMutation";

        /// <summary>跨进程串行化素材库的复合写操作。</summary>
        public static T WithLock<T>(Func<T> operation)
        {
            if (operation == null) throw new ArgumentNullException(nameof(operation));
            using (var mutex = new Mutex(false, MutexName))
            {
                bool acquired = false;
                try
                {
                    try { acquired = mutex.WaitOne(TimeSpan.FromSeconds(30)); }
                    catch (AbandonedMutexException) { acquired = true; }
                    if (!acquired) throw new TimeoutException("素材库正被另一个 PowerPoint 实例占用，请稍后重试。");
                    return operation();
                }
                finally
                {
                    if (acquired) mutex.ReleaseMutex();
                }
            }
        }

        /// <summary>库结构即将变更（删除/恢复/覆盖）时触发，用于关闭库文稿句柄池避免文件占用。</summary>
        public static event Action LibraryWillMutate;

        private static void RaiseWillMutate()
        {
            try { LibraryWillMutate?.Invoke(); } catch { }
        }

        private static void Log(string msg)
        {
            try
            {
                var line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " [MaterialLibrary] " + msg;
                File.AppendAllText(Path.Combine(Path.GetTempPath(), "idesk-plus-error.log"), line + Environment.NewLine);
            }
            catch { }
        }

        // ---------------- 目录 ----------------

        /// <summary>库根目录。目录名固定英文，避免历史/备份路径问题。</summary>
        public static string RootDir
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "iDeskPlus", "MaterialLibrary");
                Directory.CreateDirectory(dir);
                return dir;
            }
        }

        public static string ItemsDir
        {
            get
            {
                string dir = Path.Combine(RootDir, "items");
                Directory.CreateDirectory(dir);
                return dir;
            }
        }

        public static string TrashDir
        {
            get
            {
                string dir = Path.Combine(RootDir, "trash");
                Directory.CreateDirectory(dir);
                return dir;
            }
        }

        private static string SettingsFile => Path.Combine(RootDir, "settings.json");
        private static string GroupsFile => Path.Combine(RootDir, "usergroups.json");
        private static string CategoriesFile => Path.Combine(RootDir, "usercategories.json");

        public static string CreateItemDir(string id)
        {
            if (!IsSafeId(id)) throw new ArgumentException("素材条目标识无效。", nameof(id));
            return WithLock(() =>
            {
                string dir = Path.Combine(ItemsDir, id);
                Directory.CreateDirectory(dir);
                return dir;
            });
        }

        public static string NewId()
        {
            return WithLock(() =>
            {
                string id;
                do
                {
                    id = DateTime.Now.ToString("yyyyMMdd-HHmmss-") + Guid.NewGuid().ToString("N").Substring(0, 12);
                }
                while (Directory.Exists(Path.Combine(ItemsDir, id)) || Directory.Exists(Path.Combine(TrashDir, id)));
                return id;
            });
        }

        private static readonly System.Text.RegularExpressions.Regex IdSafeRegex =
            new System.Text.RegularExpressions.Regex("^[0-9A-Za-z_\\-]+$");

        /// <summary>id 白名单校验：只允许字母数字下划线连字符，杜绝路径穿越。</summary>
        public static bool IsSafeId(string id)
        {
            if (string.IsNullOrEmpty(id) || id.Length > 80 || !IdSafeRegex.IsMatch(id)) return false;
            string upper = id.ToUpperInvariant();
            if (upper == "CON" || upper == "PRN" || upper == "AUX" || upper == "NUL") return false;
            if (upper.Length == 4 && (upper.StartsWith("COM", StringComparison.Ordinal) || upper.StartsWith("LPT", StringComparison.Ordinal))
                && upper[3] >= '1' && upper[3] <= '9') return false;
            return true;
        }

        public static string ShapeFile(string id) => ItemFile(id, "shape.pptx");
        public static string StyleFile(string id) => ItemFile(id, "style.json");
        public static string PreviewFile(string id) => ItemFile(id, "preview.png");
        public static string MetaFile(string id) => ItemFile(id, "meta.json");

        private static string ItemFile(string id, string fileName)
        {
            if (!IsSafeId(id)) throw new ArgumentException("素材条目标识无效。", nameof(id));
            return Path.Combine(ItemsDir, id, fileName);
        }

        private static void WriteFileAtomically(string path, Action<string> writeTemp)
        {
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                writeTemp(temp);
                if (File.Exists(path)) File.Replace(temp, path, null);
                else File.Move(temp, path);
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
            }
        }

        private static T ReadJson<T>(string path) where T : class
        {
            if (!File.Exists(path)) return null;
            try
            {
                var ser = new DataContractJsonSerializer(typeof(T));
                using (var fs = File.OpenRead(path)) return ser.ReadObject(fs) as T;
            }
            catch { return null; }
        }

        private static void WriteJson<T>(string path, T value)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            WriteFileAtomically(path, temp =>
            {
                var ser = new DataContractJsonSerializer(typeof(T));
                using (var fs = File.Create(temp)) ser.WriteObject(fs, value);
            });
        }

        // ---------------- 元数据 ----------------

        public static void SaveMeta(LibMeta meta)
        {
            if (meta == null || !IsSafeId(meta.Id)) throw new ArgumentException("素材条目标识无效。", nameof(meta));
            WithLock(() =>
            {
                string path = MetaFile(meta.Id);
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                WriteJson(path, meta);
                InvalidateCache();
                return true;
            });
        }

        public static LibMeta LoadMeta(string id)
        {
            if (!IsSafeId(id)) return null;
            string path = MetaFile(id);
            if (!File.Exists(path)) return null;
            var meta = ReadJson<LibMeta>(path);
            if (meta != null) meta.Id = id;   // 目录名是唯一可信身份
            return meta;
        }

        // ---------------- 缓存 ----------------

        private static readonly object CacheLock = new object();
        private static List<LibMeta> _cache;
        private static DateTime _cacheTime;
        private static bool _dirty = true;
        private const int CacheTtlMs = 2000;

        private static void InvalidateCache()
        {
            lock (CacheLock) { _dirty = true; }
        }

        public static void InvalidateCachePublic() => InvalidateCache();

        /// <summary>全部收藏（CreatedAt 倒序），带 2s TTL 缓存，写操作自动失效。返回浅拷贝。</summary>
        public static List<LibMeta> LoadAllItems()
        {
            lock (CacheLock)
            {
                if (!_dirty && _cache != null && (DateTime.UtcNow - _cacheTime).TotalMilliseconds < CacheTtlMs)
                    return new List<LibMeta>(_cache);

                var list = new List<LibMeta>();
                if (Directory.Exists(ItemsDir))
                {
                    foreach (var dir in Directory.GetDirectories(ItemsDir))
                    {
                        string id = Path.GetFileName(dir);
                        if (!IsSafeId(id)) continue;
                        var meta = LoadMeta(id);
                        if (meta != null) list.Add(meta);
                    }
                }
                _cache = list.OrderByDescending(m => m.CreatedAt).ToList();
                _cacheTime = DateTime.UtcNow;
                _dirty = false;
                return new List<LibMeta>(_cache);
            }
        }

        // ---------------- 回收站 / 删除 ----------------

        public static bool DeleteItem(string id)
        {
            return WithLock(() =>
            {
                if (!IsSafeId(id)) return false;
                RaiseWillMutate();
                string dir = Path.Combine(ItemsDir, id);
                if (!Directory.Exists(dir)) return true;
                string trash = Path.Combine(TrashDir, id);
                try
                {
                    if (Directory.Exists(trash)) Directory.Delete(trash, true);
                    Directory.Move(dir, trash);
                    InvalidateCache();
                    return true;
                }
                catch (Exception ex) { Log("DeleteItem " + id + ": " + ex.Message); return false; }
            });
        }

        public static void HardDelete(string id)
        {
            WithLock(() =>
            {
                if (!IsSafeId(id)) return true;
                string dir = Path.Combine(TrashDir, id);
                if (Directory.Exists(dir)) { try { Directory.Delete(dir, true); } catch { } }
                InvalidateCache();
                return true;
            });
        }

        public static bool RestoreTrashItem(string id)
        {
            return WithLock(() =>
            {
                if (!IsSafeId(id)) return false;
                RaiseWillMutate();
                string trash = Path.Combine(TrashDir, id);
                if (!Directory.Exists(trash)) return false;
                string dest = Path.Combine(ItemsDir, id);
                if (Directory.Exists(dest)) dest = Path.Combine(ItemsDir, NewId());
                try
                {
                    Directory.Move(trash, dest);
                    InvalidateCache();
                    string newId = Path.GetFileName(dest);
                    if (newId != id) RewriteMetaIdText(Path.Combine(dest, "meta.json"), newId);
                    return true;
                }
                catch { return false; }
            });
        }

        public static List<LibMeta> ListTrash()
        {
            var list = new List<LibMeta>();
            if (!Directory.Exists(TrashDir)) return list;
            foreach (var dir in Directory.GetDirectories(TrashDir))
            {
                string id = Path.GetFileName(dir);
                var meta = ReadJson<LibMeta>(Path.Combine(dir, "meta.json"));
                if (meta != null) { meta.Id = id; list.Add(meta); }
            }
            return list.OrderByDescending(m => m.CreatedAt).ToList();
        }

        public static int PurgeTrash()
        {
            return WithLock(() =>
            {
                RaiseWillMutate();
                int n = 0;
                if (Directory.Exists(TrashDir))
                {
                    foreach (var dir in Directory.GetDirectories(TrashDir))
                    {
                        try { Directory.Delete(dir, true); n++; } catch { }
                    }
                }
                InvalidateCache();
                return n;
            });
        }

        /// <summary>把 meta.json 文本里的首个 id 字段改写为新 id（目录改名/素材包冲突恢复后同步）。</summary>
        internal static void RewriteMetaIdText(string metaFile, string newId)
        {
            try
            {
                if (!File.Exists(metaFile)) return;
                string text = File.ReadAllText(metaFile, Encoding.UTF8);
                var rx = new System.Text.RegularExpressions.Regex("\"id\"\\s*:\\s*\"[^\"]*\"");
                var m = rx.Match(text);
                if (m.Success)
                {
                    text = text.Substring(0, m.Index) + "\"id\":\"" + newId + "\"" + text.Substring(m.Index + m.Length);
                    File.WriteAllText(metaFile, text, Encoding.UTF8);
                }
            }
            catch { }
        }

        public static int CollectOrphanDirs()
        {
            return WithLock(() =>
            {
                int n = 0;
                try
                {
                    if (!Directory.Exists(ItemsDir)) return 0;
                    foreach (var dir in Directory.GetDirectories(ItemsDir))
                    {
                        string id = Path.GetFileName(dir);
                        if (!IsSafeId(id)) continue;
                        if (File.Exists(Path.Combine(dir, "meta.json"))) continue;
                        string trash = Path.Combine(TrashDir, id);
                        try
                        {
                            if (Directory.Exists(trash)) Directory.Delete(trash, true);
                            Directory.Move(dir, trash);
                            n++;
                        }
                        catch { }
                    }
                    if (n > 0) InvalidateCache();
                }
                catch { }
                return n;
            });
        }

        // ---------------- 字段维护 ----------------

        public static void RenameItem(string id, string newName)
        {
            WithLock(() =>
            {
                var meta = LoadMeta(id);
                if (meta == null || string.IsNullOrWhiteSpace(newName)) return true;
                string name = newName.Trim();
                if (name.Length > 120) name = name.Substring(0, 120);
                meta.Name = name;
                SaveMeta(meta);
                return true;
            });
        }

        public static void SetCategory(string id, string category)
        {
            WithLock(() =>
            {
                var meta = LoadMeta(id);
                if (meta == null) return true;
                meta.Category = string.IsNullOrWhiteSpace(category) ? "未分类" : category.Trim();
                SaveMeta(meta);
                return true;
            });
        }

        public static void SetGroup(string id, string group)
        {
            WithLock(() =>
            {
                var meta = LoadMeta(id);
                if (meta == null) return true;
                meta.Group = string.IsNullOrWhiteSpace(group) ? LibMeta.DefaultGroup : group.Trim();
                SaveMeta(meta);
                return true;
            });
        }

        public static void TouchUsed(string id)
        {
            WithLock(() =>
            {
                var meta = LoadMeta(id);
                if (meta == null) return true;
                meta.LastUsedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                meta.UseCount++;
                SaveMeta(meta);
                return true;
            });
        }

        /// <summary>拖拽/自定义排序：把所有条目按给定 id 顺序重编号 0..N-1，未列出的排末尾（保持原 CreatedAt 序）。</summary>
        public static int ReorderItems(IEnumerable<string> orderedIds)
        {
            return WithLock(() =>
            {
                var order = (orderedIds ?? Enumerable.Empty<string>()).ToList();
                var all = LoadAllItems();
                int index = 0;
                var rank = new Dictionary<string, int>();
                foreach (var id in order) if (!rank.ContainsKey(id)) rank[id] = index++;
                int n = 0;
                foreach (var meta in all)
                {
                    var fresh = LoadMeta(meta.Id);
                    if (fresh == null) continue;
                    fresh.SortOrder = rank.TryGetValue(fresh.Id, out int r) ? r : (10000 + n);
                    SaveMeta(fresh);
                    n++;
                }
                InvalidateCache();
                return n;
            });
        }

        // ---------------- 文件 ----------------

        public static void SaveStyleJson(string id, string json)
        {
            WithLock(() =>
            {
                string path = StyleFile(id);
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                WriteFileAtomically(path, temp => File.WriteAllText(temp, json ?? "", Encoding.UTF8));
                return true;
            });
        }

        public static string LoadStyleJson(string id)
        {
            string path = StyleFile(id);
            return File.Exists(path) ? File.ReadAllText(path, Encoding.UTF8) : null;
        }

        public static void SavePreviewImage(string id, byte[] png)
        {
            WithLock(() =>
            {
                string path = PreviewFile(id);
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                WriteFileAtomically(path, temp => File.WriteAllBytes(temp, png ?? new byte[0]));
                return true;
            });
        }

        public static byte[] LoadPreviewImage(string id)
        {
            string path = PreviewFile(id);
            return File.Exists(path) ? File.ReadAllBytes(path) : null;
        }

        // ---------------- 分类 / 分组 ----------------

        public static readonly string[] PresetGroups = { "我的", "模板", "素材", "文字", "背景", "图例" };

        private static List<string> LoadStringList(string path)
        {
            var list = ReadJson<List<string>>(path);
            return list ?? new List<string>();
        }

        private static void SaveStringList(string path, List<string> list)
        {
            WithLock(() => { WriteJson(path, list); return true; });
        }

        public static List<string> GetUserGroups()
        {
            var list = LoadStringList(GroupsFile);
            var result = new List<string>();
            foreach (var g in PresetGroups) result.Add(g);
            foreach (var g in list) if (!result.Contains(g)) result.Add(g);
            return result;
        }

        public static void CreateUserGroup(string name)
        {
            name = (name ?? "").Trim();
            if (string.IsNullOrWhiteSpace(name)) return;
            var list = LoadStringList(GroupsFile);
            if (!PresetGroups.Contains(name) && !list.Contains(name)) { list.Add(name); SaveStringList(GroupsFile, list); }
        }

        public static void RenameGroup(string oldName, string newName)
        {
            newName = (newName ?? "").Trim();
            if (string.IsNullOrWhiteSpace(newName) || oldName == newName) return;
            WithLock(() =>
            {
                var list = LoadStringList(GroupsFile);
                if (list.Contains(oldName)) { list[list.IndexOf(oldName)] = newName; WriteJson(GroupsFile, list); }
                // 批量刷新组内条目
                foreach (var meta in LoadAllItems())
                {
                    if (meta.GetGroup() != oldName) continue;
                    var fresh = LoadMeta(meta.Id);
                    if (fresh == null) continue;
                    fresh.Group = newName;
                    SaveMeta(fresh);
                }
                InvalidateCache();
                return true;
            });
        }

        public static void DeleteGroup(string name)
        {
            WithLock(() =>
            {
                var list = LoadStringList(GroupsFile);
                if (list.Contains(name)) { list.Remove(name); WriteJson(GroupsFile, list); }
                foreach (var meta in LoadAllItems())
                {
                    if (meta.GetGroup() != name) continue;
                    var fresh = LoadMeta(meta.Id);
                    if (fresh == null) continue;
                    fresh.Group = LibMeta.DefaultGroup;   // 删除组：条目归「我的」，不删条目
                    SaveMeta(fresh);
                }
                InvalidateCache();
                return true;
            });
        }

        public static List<string> GetAllCategories()
        {
            var list = new List<string>();
            foreach (var meta in LoadAllItems())
            {
                string cat = meta.GetCategory();
                if (!list.Contains(cat)) list.Add(cat);
            }
            return list.OrderBy(c => c).ToList();
        }

        // ---------------- 设置 ----------------

        public static LibrarySettings LoadSettings()
        {
            return ReadJson<LibrarySettings>(SettingsFile) ?? new LibrarySettings();
        }

        public static void SaveSettings(LibrarySettings settings)
        {
            if (settings == null) return;
            WithLock(() => { WriteJson(SettingsFile, settings); return true; });
        }

        // ---------------- 查询 / 搜索 / 排序 / 去重 ----------------

        /// <summary>
        /// 统一查询：group/category/kind/filter 过滤 + 6 种排序。移植自 BridgeController.DoList。
        /// sort: 最新/最旧/名称/最近使用/最常用/自定义。
        /// </summary>
        public static List<LibMeta> Query(string group, string category, string kind, string filter, string sort)
        {
            var items = LoadAllItems();
            string g = string.IsNullOrWhiteSpace(group) ? "全部" : group.Trim();
            if (g != "全部") items = items.Where(m => m.GetGroup() == g).ToList();

            if (!string.IsNullOrWhiteSpace(category) && category != "全部")
                items = items.Where(m => m.GetCategory() == category).ToList();

            if (!string.IsNullOrWhiteSpace(kind) && kind != "全部")
                items = items.Where(m => m.Kind == kind).ToList();

            if (!string.IsNullOrWhiteSpace(filter))
            {
                string f = filter.Trim();
                items = items.Where(m =>
                    (m.Name != null && m.Name.IndexOf(f, StringComparison.OrdinalIgnoreCase) >= 0) ||
                    (m.GetCategory().IndexOf(f, StringComparison.OrdinalIgnoreCase) >= 0)).ToList();
            }

            switch (sort ?? "最新")
            {
                case "最旧": items = items.OrderBy(m => m.CreatedAt).ToList(); break;
                case "名称": items = items.OrderBy(m => m.Name ?? "", StringComparer.OrdinalIgnoreCase).ToList(); break;
                case "最近使用": items = items.OrderByDescending(m => m.LastUsedAt ?? "").ToList(); break;
                case "最常用": items = items.OrderByDescending(m => m.UseCount).ThenByDescending(m => m.LastUsedAt ?? "").ToList(); break;
                case "自定义": items = items.OrderBy(m => m.SortOrder).ThenByDescending(m => m.CreatedAt).ToList(); break;
                default: items = items.OrderByDescending(m => m.CreatedAt).ToList(); break;
            }
            return items;
        }

        /// <summary>相似去重检测（收藏前提示）：同 Kind / 同数量 / 宽高±2pt。移植自 FindDuplicate(ShapeRange)。</summary>
        public static string FindDuplicate(string kind, int shapeCount, float width, float height)
        {
            foreach (var m in LoadAllItems())
            {
                if (m.Kind != kind || m.ShapeCount != shapeCount) continue;
                if (Math.Abs(m.Width - width) <= 2f && Math.Abs(m.Height - height) <= 2f) return m.Name;
            }
            return null;
        }

        /// <summary>完全重复扫描：排除整页快照与尺寸≤0 条目，按 Kind|数量|宽高(F1) 分组。移植自 FindExactDuplicates。</summary>
        public static List<List<LibMeta>> FindExactDuplicates()
        {
            var result = new List<List<LibMeta>>();
            var groups = LoadAllItems()
                .Where(m => !m.SnapshotPage && m.Width > 0 && m.Height > 0)
                .GroupBy(m => m.Kind + "|" + m.ShapeCount + "|" + m.Width.ToString("F1") + "|" + m.Height.ToString("F1"))
                .Where(g => g.Count() > 1);
            foreach (var g in groups) result.Add(g.OrderBy(m => m.CreatedAt).ToList());
            return result;
        }
    }
}
