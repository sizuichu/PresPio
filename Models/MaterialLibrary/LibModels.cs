using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace PresPio.MaterialLibrary
{
    /// <summary>
    /// 素材条目类型：Shape=形状/整页快照，Style=样式预设。
    /// 移植自 PPTShapeLibrary.LibraryItemKind。
    /// </summary>
    public enum LibraryItemKind
    {
        Shape,
        Style
    }

    /// <summary>
    /// 素材条目元数据。序列化为 items\{id}\meta.json。
    /// 字段与源插件 LibraryMeta 保持一致（JSON 名一致），便于素材包互通与数据兼容。
    /// 移植自 PPTShapeLibrary.ShapeLibraryService.LibraryMeta。
    /// </summary>
    [DataContract]
    public class LibMeta
    {
        [DataMember(Name = "id")]
        public string Id { get; set; }

        [DataMember(Name = "name")]
        public string Name { get; set; }

        [DataMember(Name = "kind")]
        public string Kind { get; set; }

        [DataMember(Name = "createdAt")]
        public string CreatedAt { get; set; }

        [DataMember(Name = "shapeCount")]
        public int ShapeCount { get; set; }

        [DataMember(Name = "sourceSlide")]
        public string SourceSlide { get; set; }

        [DataMember(Name = "category")]
        public string Category { get; set; }

        [DataMember(Name = "group", EmitDefaultValue = false)]
        public string Group { get; set; }

        [DataMember(Name = "lastUsedAt")]
        public string LastUsedAt { get; set; }

        [DataMember(Name = "sortOrder")]
        public int SortOrder { get; set; }

        [DataMember(Name = "useCount")]
        public int UseCount { get; set; }

        [DataMember(Name = "width")]
        public float Width { get; set; }

        [DataMember(Name = "height")]
        public float Height { get; set; }

        [DataMember(Name = "sourceAutoType")]
        public int SourceAutoType { get; set; }

        [DataMember(Name = "snapshotPage", EmitDefaultValue = false)]
        public bool SnapshotPage { get; set; }

        [DataMember(Name = "colorHex", EmitDefaultValue = false)]
        public string ColorHex { get; set; }

        public string GetCategory()
        {
            return string.IsNullOrWhiteSpace(Category) ? "未分类" : Category;
        }

        public const string DefaultGroup = "我的";

        public string GetGroup()
        {
            return string.IsNullOrWhiteSpace(Group) ? DefaultGroup : Group;
        }
    }

    /// <summary>
    /// 素材库设置。存放于 settings.json。
    /// 移植自 PPTShapeLibrary.Settings 的素材相关字段。
    /// </summary>
    [DataContract]
    public class LibrarySettings
    {
        [DataMember(Name = "insertPosition")]
        public string InsertPosition { get; set; } = "center";   // center / original

        [DataMember(Name = "autoName")]
        public bool AutoName { get; set; } = true;

        [DataMember(Name = "clickToInsert")]
        public bool ClickToInsert { get; set; } = true;          // true=单击插入，false=双击插入

        [DataMember(Name = "collectPlaceholderText")]
        public bool CollectPlaceholderText { get; set; } = false;

        [DataMember(Name = "sort")]
        public string Sort { get; set; } = "最新";

        // 收藏落点：最近一次浏览的分组/分类（收藏时写入，等价于源插件的浏览上下文回落）
        [DataMember(Name = "lastGroup")]
        public string LastGroup { get; set; }

        [DataMember(Name = "lastCategory")]
        public string LastCategory { get; set; }

        public static LibrarySettings Load()
        {
            return MaterialLibraryService.LoadSettings();
        }

        public void Save()
        {
            MaterialLibraryService.SaveSettings(this);
        }
    }

    /// <summary>素材库列表视图模型（供 WPF 绑定）。</summary>
    public class LibItemVm
    {
        public LibMeta Meta { get; set; }
        public string Name { get; set; }
        public string Group { get; set; }
        public string Category { get; set; }
        public string KindLabel { get; set; }
        public System.Windows.Media.ImageSource Preview { get; set; }
        public string UseInfo { get; set; }

        public System.Windows.Visibility SnapshotVisibility =>
            Meta != null && Meta.SnapshotPage ? System.Windows.Visibility.Visible : System.Windows.Visibility.Collapsed;
    }
}
