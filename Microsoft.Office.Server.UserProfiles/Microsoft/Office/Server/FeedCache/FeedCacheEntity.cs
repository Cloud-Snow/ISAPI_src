using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "E", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal sealed class FeedCacheEntity : IExtensibleDataObject, IComparable
{
	[DataMember(Name = "ET", EmitDefaultValue = false)]
	private Microsoft.Office.Server.FeedCache.FeedCacheEntityType m_entityType;

	[DataMember(Name = "SID", EmitDefaultValue = false)]
	private Guid m_siteID;

	[DataMember(Name = "WID", EmitDefaultValue = false)]
	private Guid m_webID;

	[DataMember(Name = "LID", EmitDefaultValue = false)]
	private Guid m_listOrUniqueID;

	[DataMember(Name = "PID", EmitDefaultValue = false)]
	private Guid m_partitionID;

	[DataMember(Name = "Url", EmitDefaultValue = false)]
	private string m_parentWebUrl;

	private string m_entityIdentifier;

	private string m_entityCacheRegion;

	private bool m_entityIsRemote;

	private string m_urlAuthority;

	ExtensionDataObject IExtensibleDataObject.ExtensionData { get; set; }

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntityType EntityType => m_entityType;

	internal Guid SiteID => m_siteID;

	internal Guid WebID => m_webID;

	internal Guid ListOrUniqueID => m_listOrUniqueID;

	internal Guid PartitionID => m_partitionID;

	internal string ParentWebUrl => m_parentWebUrl;

	internal bool IsRemote => m_entityIsRemote;

	internal string UrlAuthority
	{
		get
		{
			if (string.IsNullOrEmpty(m_urlAuthority) && !string.IsNullOrEmpty(m_parentWebUrl))
			{
				Uri uri = new Uri(m_parentWebUrl);
				m_urlAuthority = uri.Authority;
			}
			return m_urlAuthority;
		}
	}

	internal string CacheIdentifier
	{
		get
		{
			if (string.IsNullOrEmpty(m_entityIdentifier))
			{
				m_entityIdentifier = GetCacheIdentifier(this);
			}
			return m_entityIdentifier;
		}
	}

	internal string CacheRegionName
	{
		get
		{
			if (string.IsNullOrEmpty(m_entityCacheRegion))
			{
				m_entityCacheRegion = GetEntityRegionName(this);
			}
			return m_entityCacheRegion;
		}
	}

	internal bool UseUniqueRegion => (EntityType & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.UseUniqueRegion) == EntityType;

	internal bool HasNoHomeGeo => (EntityType & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Tag) == EntityType;

	internal FeedCacheEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntityType entityType, Guid siteID, Guid webID, Guid listID, Guid uniqueID, string parentWebUrl, Guid partitionID)
	{
		if (siteID == Guid.Empty && entityType != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Tag)
		{
			throw new ArgumentNullException("siteID");
		}
		if (webID == Guid.Empty && entityType != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Tag)
		{
			throw new ArgumentNullException("webID");
		}
		if (uniqueID == Guid.Empty && (entityType & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.UseUniqueID) != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Unknown)
		{
			throw new ArgumentNullException("uniqueID");
		}
		if (partitionID == Guid.Empty)
		{
			throw new ArgumentNullException("partitionID");
		}
		m_siteID = siteID;
		m_webID = webID;
		m_listOrUniqueID = (((entityType & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.UseUniqueID) != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Unknown) ? uniqueID : listID);
		m_entityType = entityType;
		m_partitionID = partitionID;
		m_parentWebUrl = parentWebUrl;
	}

	internal void SetIsRemote()
	{
		m_entityIsRemote = true;
	}

	private static string GetCacheIdentifier(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		List<string> list = new List<string>();
		list.Add(entity.PartitionID.ToString("N"));
		if ((entity.EntityType & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.UseUniqueID) != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Unknown)
		{
			list.Add(entity.ListOrUniqueID.ToString("N"));
		}
		if (entity.WebID != Guid.Empty)
		{
			list.Add(entity.WebID.ToString("N"));
		}
		if (entity.SiteID != Guid.Empty)
		{
			list.Add(entity.SiteID.ToString("N"));
		}
		return string.Join('-'.ToString(), list);
	}

	private static string GetEntityRegionName(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity.UseUniqueRegion)
		{
			return entity.CacheIdentifier;
		}
		int num = Math.Abs(entity.CacheIdentifier.GetHashCode()) % Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.PredefinedRegionNames.Length;
		return Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.PredefinedRegionNames[num];
	}

	internal static bool IsRegionShared(string regionName)
	{
		return regionName.StartsWith("NonUser_", StringComparison.OrdinalIgnoreCase);
	}

	public override bool Equals(object obj)
	{
		return ((IComparable)this).CompareTo(obj) == 0;
	}

	public override int GetHashCode()
	{
		return CacheIdentifier.GetHashCode();
	}

	int IComparable.CompareTo(object obj)
	{
		if (!(obj is Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity))
		{
			return 1;
		}
		return string.Compare(CacheIdentifier, feedCacheEntity.CacheIdentifier, StringComparison.OrdinalIgnoreCase);
	}
}
