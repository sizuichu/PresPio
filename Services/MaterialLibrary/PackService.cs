using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using Newtonsoft.Json;

namespace PresPio.MaterialLibrary
{
    /// <summary>
    /// 素材包（.ppack.zip）导入导出。移植自 PPTShapeLibrary.PackService。
    /// 包结构：manifest.json（zip 根）+ items/{id}/{meta.json,shape.pptx,style.json,preview.png}，
    /// 与本地库逐文件同构，可与源插件互通。
    /// 导入安全机制全保留：条目三段路径校验、id/文件名白名单、解压大小限额、
    /// 落盘前缀双重校验、冲突 id 自动重写、staging 目录先行 + 全部成功才发布 + 失败回滚。
    /// </summary>
    public static class PackService
    {
        public class PackEntry
        {
            [JsonProperty("id")] public string Id { get; set; }
            [JsonProperty("name")] public string Name { get; set; }
            [JsonProperty("kind")] public string Kind { get; set; }
        }

        public class PackManifest
        {
            [JsonProperty("format")] public string Format { get; set; }
            [JsonProperty("specVersion")] public string SpecVersion { get; set; }
            [JsonProperty("name")] public string Name { get; set; }
            [JsonProperty("author")] public string Author { get; set; }
            [JsonProperty("license")] public string License { get; set; }
            [JsonProperty("sourceUrl")] public string SourceUrl { get; set; }
            [JsonProperty("description")] public string Description { get; set; }
            [JsonProperty("exportedAt")] public string ExportedAt { get; set; }
            [JsonProperty("items")] public List<PackEntry> Items { get; set; }
        }

        private const string PackFormat = "pptshape-pack-v1";
        private const string PackSpecVersion = "1.1";
        private const long MaxPackExpandedBytes = 512L * 1024 * 1024;
        private const long MaxPackEntryBytes = 256L * 1024 * 1024;
        private const int MaxPackEntries = 20004;

        /// <summary>导入后回传的包摘要（来源展示）。</summary>
        public class PackMetaOut
        {
            public string Name;
            public string Author;
            public string License;
            public string SourceUrl;
            public string Description;
            public string SpecVersion;
            public string ExportedAt;
        }

        /// <summary>把指定 id 集合打包为素材包 zip。返回是否成功，失败原因写 error。</summary>
        public static bool ExportPack(IEnumerable<string> ids, string zipPath, out string error)
        {
            string localError = null;
            bool ok = MaterialLibraryService.WithLock(() => ExportPackCore(ids, zipPath, out localError));
            error = localError;
            return ok;
        }

        private static bool ExportPackCore(IEnumerable<string> ids, string zipPath, out string error)
        {
            error = null;
            var idList = (ids ?? Array.Empty<string>()).Distinct().ToList();
            if (idList.Count == 0) { error = "未选择任何收藏"; return false; }
            try
            {
                string dir = Path.GetDirectoryName(zipPath);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                if (File.Exists(zipPath)) File.Delete(zipPath);
                using (var fs = File.Create(zipPath))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    var manifest = new PackManifest
                    {
                        Format = PackFormat,
                        SpecVersion = PackSpecVersion,
                        Name = Path.GetFileNameWithoutExtension(zipPath),
                        License = "CC BY 4.0",
                        ExportedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                        Items = new List<PackEntry>()
                    };

                    foreach (string id in idList)
                    {
                        if (!MaterialLibraryService.IsSafeId(id)) continue;
                        string srcDir = Path.Combine(MaterialLibraryService.ItemsDir, id);
                        if (!Directory.Exists(srcDir)) continue;
                        var meta = MaterialLibraryService.LoadMeta(id);
                        if (meta == null) continue;

                        foreach (string file in Directory.GetFiles(srcDir))
                        {
                            string entryName = "items/" + id + "/" + Path.GetFileName(file);
                            var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
                            using (var es = entry.Open())
                            using (var inFs = File.OpenRead(file))
                            {
                                inFs.CopyTo(es);
                            }
                        }
                        manifest.Items.Add(new PackEntry { Id = id, Name = meta.Name, Kind = meta.Kind });
                    }

                    if (manifest.Items.Count == 0) { error = "选中的收藏均不存在或不可读"; return false; }

                    var me = zip.CreateEntry("manifest.json");
                    using (var es = me.Open())
                    using (var sw = new StreamWriter(es))
                    {
                        sw.Write(JsonConvert.SerializeObject(manifest, Formatting.Indented));
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                error = "导出素材包失败：" + ex.Message;
                return false;
            }
        }

        /// <summary>导入素材包 zip 到本地库。冲突 id 自动重写为新 id。返回导入条目数。</summary>
        public static int ImportPack(string zipPath, out int conflicts, out string error, out PackMetaOut meta)
        {
            int localConflicts = 0;
            string localError = null;
            PackMetaOut localMeta = null;
            int imported = MaterialLibraryService.WithLock(
                () => ImportPackCore(zipPath, out localConflicts, out localError, out localMeta));
            conflicts = localConflicts;
            error = localError;
            meta = localMeta;
            return imported;
        }

        private static int ImportPackCore(string zipPath, out int conflicts, out string error,
            out PackMetaOut meta)
        {
            error = null;
            conflicts = 0;
            meta = new PackMetaOut();
            string stagingRoot = null;
            try
            {
                if (!File.Exists(zipPath)) { error = "素材包文件不存在"; return 0; }

                // 既有 id 集合（含孤儿/损坏目录，防止导入覆盖它们）
                var existingIds = new HashSet<string>(
                    MaterialLibraryService.LoadAllItems().Select(m => m.Id), StringComparer.OrdinalIgnoreCase);
                foreach (string dir in Directory.GetDirectories(MaterialLibraryService.ItemsDir))
                {
                    string folderId = Path.GetFileName(dir);
                    if (MaterialLibraryService.IsSafeId(folderId)) existingIds.Add(folderId);
                }

                stagingRoot = Path.Combine(MaterialLibraryService.RootDir, ".pack_import_" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(stagingRoot);
                var idMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);   // srcId -> destId

                using (var fs = File.OpenRead(zipPath))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Read))
                {
                    if (zip.Entries.Count > MaxPackEntries)
                        throw new InvalidDataException("素材包包含过多文件。");
                    long expandedBytes = 0;
                    foreach (var entry in zip.Entries)
                    {
                        if (entry.Length > MaxPackEntryBytes)
                            throw new InvalidDataException("素材包中的文件过大：" + entry.FullName);
                        expandedBytes += entry.Length;
                        if (expandedBytes > MaxPackExpandedBytes)
                            throw new InvalidDataException("素材包解压后超过允许大小。");
                    }

                    // 读 manifest（可选——缺失也按 items/ 目录结构导入）
                    var manifestEntry = zip.GetEntry("manifest.json");
                    PackManifest manifest = null;
                    if (manifestEntry != null)
                    {
                        if (manifestEntry.Length > 4L * 1024 * 1024)
                            throw new InvalidDataException("素材包清单过大。");
                        try
                        {
                            using (var ms = new MemoryStream())
                            using (var manifestStream = manifestEntry.Open())
                            {
                                manifestStream.CopyTo(ms);
                                ms.Position = 0;
                                manifest = JsonConvert.DeserializeObject<PackManifest>(
                                    new StreamReader(ms).ReadToEnd());
                            }
                        }
                        catch { manifest = null; }
                        if (manifest == null || !string.Equals(manifest.Format, PackFormat, StringComparison.Ordinal))
                            throw new InvalidDataException("素材包清单无效或格式不受支持。");
                    }
                    if (manifest != null)
                    {
                        if (manifest.Items == null)
                            throw new InvalidDataException("素材包清单缺少条目列表。");
                        meta.Name = manifest.Name;
                        meta.Author = manifest.Author;
                        meta.License = manifest.License;
                        meta.SourceUrl = manifest.SourceUrl;
                        meta.Description = manifest.Description;
                        meta.SpecVersion = manifest.SpecVersion;
                        meta.ExportedAt = manifest.ExportedAt;
                    }
                    var validIds = manifest != null && manifest.Items != null
                        ? new HashSet<string>(manifest.Items.Where(i => i != null).Select(i => i.Id), StringComparer.OrdinalIgnoreCase)
                        : null;
                    var seenPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    long extractedBytes = 0;

                    foreach (var entry in zip.Entries)
                    {
                        string path = entry.FullName.Replace('\\', '/');
                        if (!path.StartsWith("items/", StringComparison.OrdinalIgnoreCase)) continue;
                        string[] parts = path.Split('/');
                        // 必须恰为三段 items/{id}/{file}；多余段（含 .. 穿越/嵌套目录）一律拒绝
                        if (parts.Length != 3) throw new InvalidDataException("素材包包含非法条目：" + entry.FullName);
                        if (!seenPaths.Add(path)) throw new InvalidDataException("素材包包含重复文件：" + entry.FullName);
                        string srcId = parts[1];
                        string fileName = parts[2];
                        if (!MaterialLibraryService.IsSafeId(srcId))
                            throw new InvalidDataException("素材包包含非法 id：" + entry.FullName);
                        if (string.IsNullOrWhiteSpace(fileName) || fileName == "." || fileName == ".."
                            || fileName.IndexOf('/') >= 0 || fileName.IndexOf('\\') >= 0 || fileName.IndexOf(':') >= 0)
                            throw new InvalidDataException("素材包包含非法文件名：" + entry.FullName);
                        if (!string.Equals(fileName, "meta.json", StringComparison.OrdinalIgnoreCase)
                            && !string.Equals(fileName, "shape.pptx", StringComparison.OrdinalIgnoreCase)
                            && !string.Equals(fileName, "style.json", StringComparison.OrdinalIgnoreCase)
                            && !string.Equals(fileName, "preview.png", StringComparison.OrdinalIgnoreCase))
                            throw new InvalidDataException("素材包包含不支持的文件：" + entry.FullName);
                        if (validIds != null && !validIds.Contains(srcId)) continue; // 孤儿文件跳过

                        if (!idMap.ContainsKey(srcId))
                        {
                            string destId = srcId;
                            if (existingIds.Contains(destId))
                            {
                                do { destId = MaterialLibraryService.NewId(); }
                                while (existingIds.Contains(destId));
                                existingIds.Add(destId);
                                conflicts++;
                            }
                            else
                            {
                                existingIds.Add(destId);
                            }
                            idMap[srcId] = destId;
                        }

                        // 落盘前双重校验：最终完整路径必须位于 staging 下（防遗漏的穿越向量）
                        string itemsRoot = Path.GetFullPath(stagingRoot) + Path.DirectorySeparatorChar;
                        string destFile = Path.GetFullPath(Path.Combine(stagingRoot, idMap[srcId], fileName));
                        if (!destFile.StartsWith(itemsRoot, StringComparison.OrdinalIgnoreCase))
                            throw new InvalidDataException("素材包条目越出库目录：" + entry.FullName);
                        Directory.CreateDirectory(Path.GetDirectoryName(destFile));
                        using (var es = entry.Open())
                        using (var outFs = File.Create(destFile))
                        {
                            var buffer = new byte[81920];
                            int read;
                            long entryBytes = 0;
                            while ((read = es.Read(buffer, 0, buffer.Length)) > 0)
                            {
                                entryBytes += read;
                                extractedBytes += read;
                                if (entryBytes > MaxPackEntryBytes || extractedBytes > MaxPackExpandedBytes)
                                    throw new InvalidDataException("素材包实际解压大小超过允许限制：" + entry.FullName);
                                outFs.Write(buffer, 0, read);
                            }
                        }
                    }

                    // 第二遍：对冲突重写的条目，同步 meta.json 内 id 字段
                    foreach (var kv in idMap)
                    {
                        if (kv.Key == kv.Value) continue;
                        string metaPath = Path.Combine(stagingRoot, kv.Value, "meta.json");
                        if (File.Exists(metaPath)) MaterialLibraryService.RewriteMetaIdText(metaPath, kv.Value);
                    }
                }

                // 全部解压成功后才发布；发布失败回滚已发布条目
                var committed = new List<KeyValuePair<string, string>>();   // destDir -> stagedDir
                try
                {
                    foreach (var kv in idMap)
                    {
                        string stagedDir = Path.Combine(stagingRoot, kv.Value);
                        if (!Directory.Exists(stagedDir)) continue;
                        string destDir = Path.Combine(MaterialLibraryService.ItemsDir, kv.Value);
                        if (Directory.Exists(destDir))
                            throw new IOException("导入期间素材条目发生冲突：" + kv.Value);
                        Directory.Move(stagedDir, destDir);
                        committed.Add(new KeyValuePair<string, string>(destDir, stagedDir));
                    }
                }
                catch
                {
                    for (int i = committed.Count - 1; i >= 0; i--)
                    {
                        try { Directory.Move(committed[i].Key, committed[i].Value); } catch { }
                    }
                    if (committed.Count > 0) MaterialLibraryService.InvalidateCachePublic();
                    throw;
                }

                MaterialLibraryService.InvalidateCachePublic();

                int imported = 0;
                foreach (var kv in idMap)
                {
                    if (File.Exists(Path.Combine(MaterialLibraryService.ItemsDir, kv.Value, "meta.json"))) imported++;
                }
                return imported;
            }
            catch (Exception ex)
            {
                error = "导入素材包失败：" + ex.Message;
                return 0;
            }
            finally
            {
                if (stagingRoot != null && Directory.Exists(stagingRoot))
                {
                    try { Directory.Delete(stagingRoot, true); } catch { }
                }
            }
        }
    }
}
