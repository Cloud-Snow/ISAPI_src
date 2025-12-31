using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPListInfoUsageEntry : SPUsageEntry, ISerializableUsageEntry
{
	private Guid m_SiteId;

	private Guid m_WebId;

	private Guid m_ListId;

	private int m_BaseType;

	private int m_ServerTemplate;

	private DateTime m_Created;

	private Guid m_ScopeId;

	private DateTime m_Modified;

	private int m_Version;

	private Guid m_Template;

	private int m_ItemCount;

	private bool m_Followable;

	private int m_SampleType;

	private double m_SamplePercentage;

	private ulong m_Flags;

	private bool m_IrmEnabled;

	private bool m_IrmExpire;

	private bool m_IrmReject;

	private Guid m_ContentDBId;

	public override Type ParentType => typeof(SPListInfoUsageDefinition);

	public Guid SiteId
	{
		get
		{
			return m_SiteId;
		}
		set
		{
			m_SiteId = value;
		}
	}

	public Guid WebId
	{
		get
		{
			return m_WebId;
		}
		set
		{
			m_WebId = value;
		}
	}

	public Guid ListId
	{
		get
		{
			return m_ListId;
		}
		set
		{
			m_ListId = value;
		}
	}

	public int BaseType
	{
		get
		{
			return m_BaseType;
		}
		set
		{
			m_BaseType = value;
		}
	}

	public int ServerTemplate
	{
		get
		{
			return m_ServerTemplate;
		}
		set
		{
			m_ServerTemplate = value;
		}
	}

	public DateTime Created
	{
		get
		{
			return m_Created;
		}
		set
		{
			m_Created = value;
		}
	}

	public Guid ScopeId
	{
		get
		{
			return m_ScopeId;
		}
		set
		{
			m_ScopeId = value;
		}
	}

	public DateTime Modified
	{
		get
		{
			return m_Modified;
		}
		set
		{
			m_Modified = value;
		}
	}

	public int Version
	{
		get
		{
			return m_Version;
		}
		set
		{
			m_Version = value;
		}
	}

	public Guid Template
	{
		get
		{
			return m_Template;
		}
		set
		{
			m_Template = value;
		}
	}

	public int ItemCount
	{
		get
		{
			return m_ItemCount;
		}
		set
		{
			m_ItemCount = value;
		}
	}

	public bool Followable
	{
		get
		{
			return m_Followable;
		}
		set
		{
			m_Followable = value;
		}
	}

	public int SampleType
	{
		get
		{
			return m_SampleType;
		}
		set
		{
			m_SampleType = value;
		}
	}

	public double SamplePercentage
	{
		get
		{
			return m_SamplePercentage;
		}
		set
		{
			m_SamplePercentage = value;
		}
	}

	public ulong Flags
	{
		get
		{
			return m_Flags;
		}
		set
		{
			m_Flags = value;
		}
	}

	public bool IrmEnabled
	{
		get
		{
			return m_IrmEnabled;
		}
		set
		{
			m_IrmEnabled = value;
		}
	}

	public bool IrmExpire
	{
		get
		{
			return m_IrmExpire;
		}
		set
		{
			m_IrmExpire = value;
		}
	}

	public bool IrmReject
	{
		get
		{
			return m_IrmReject;
		}
		set
		{
			m_IrmReject = value;
		}
	}

	public Guid ContentDBId
	{
		get
		{
			return m_ContentDBId;
		}
		set
		{
			m_ContentDBId = value;
		}
	}

	internal SPListInfoUsageEntry()
	{
	}

	internal SPListInfoUsageEntry(SPKeyValuePairSerializationInfo info)
		: base(info)
	{
		info.TryGetValue<Guid>("SiteId", out m_SiteId);
		info.TryGetValue<Guid>("WebId", out m_WebId);
		info.TryGetValue<Guid>("ListId", out m_ListId);
		info.TryGetValue<int>("BaseType", out m_BaseType);
		info.TryGetValue<int>("ServerTemplate", out m_ServerTemplate);
		info.TryGetValue<DateTime>("Created", out m_Created);
		info.TryGetValue<Guid>("ScopeId", out m_ScopeId);
		info.TryGetValue<DateTime>("Modified", out m_Modified);
		info.TryGetValue<int>("Version", out m_Version);
		info.TryGetValue<Guid>("Template", out m_Template);
		info.TryGetValue<int>("ItemCount", out m_ItemCount);
		info.TryGetValue<bool>("Followable", out m_Followable);
		info.TryGetValue<int>("SampleType", out m_SampleType);
		info.TryGetValue<double>("SamplePercentage", out m_SamplePercentage);
		info.TryGetValue<ulong>("Flags", out m_Flags);
		info.TryGetValue<bool>("IrmEnabled", out m_IrmEnabled);
		info.TryGetValue<bool>("IrmExpire", out m_IrmExpire);
		info.TryGetValue<bool>("IrmReject", out m_IrmReject);
		info.TryGetValue<Guid>("ContentDBId", out m_ContentDBId);
	}

	public SPListInfoUsageEntry(object[] value)
		: base(value)
	{
		m_SiteId = (Guid)value[SPUsageEntry.CommonColumnCount];
		m_WebId = (Guid)value[SPUsageEntry.CommonColumnCount + 1];
		m_ListId = (Guid)value[SPUsageEntry.CommonColumnCount + 2];
		m_BaseType = (int)value[SPUsageEntry.CommonColumnCount + 3];
		m_ServerTemplate = (int)value[SPUsageEntry.CommonColumnCount + 4];
		m_Created = (DateTime)value[SPUsageEntry.CommonColumnCount + 5];
		m_ScopeId = (Guid)value[SPUsageEntry.CommonColumnCount + 6];
		m_Modified = (DateTime)value[SPUsageEntry.CommonColumnCount + 7];
		m_Version = (int)value[SPUsageEntry.CommonColumnCount + 8];
		m_Template = (Guid)value[SPUsageEntry.CommonColumnCount + 9];
		m_ItemCount = (int)value[SPUsageEntry.CommonColumnCount + 10];
		m_Followable = (bool)value[SPUsageEntry.CommonColumnCount + 11];
		m_SampleType = (int)value[SPUsageEntry.CommonColumnCount + 12];
		m_SamplePercentage = (double)value[SPUsageEntry.CommonColumnCount + 13];
		m_Flags = (ulong)value[SPUsageEntry.CommonColumnCount + 14];
		m_IrmEnabled = (bool)value[SPUsageEntry.CommonColumnCount + 15];
		m_IrmExpire = (bool)value[SPUsageEntry.CommonColumnCount + 16];
		m_IrmReject = (bool)value[SPUsageEntry.CommonColumnCount + 17];
		m_ContentDBId = (Guid)value[SPUsageEntry.CommonColumnCount + 18];
	}

	void ISerializableUsageEntry.GetObjectData(SPKeyValuePairSerializationInfo info)
	{
		info.AddValue("SiteId", m_SiteId);
		info.AddValue("WebId", m_WebId);
		info.AddValue("ListId", m_ListId);
		info.AddValue("BaseType", m_BaseType);
		info.AddValue("ServerTemplate", m_ServerTemplate);
		info.AddValue("Created", m_Created);
		info.AddValue("ScopeId", m_ScopeId);
		info.AddValue("Modified", m_Modified);
		info.AddValue("Version", m_Version);
		info.AddValue("Template", m_Template);
		info.AddValue("ItemCount", m_ItemCount);
		info.AddValue("Followable", m_Followable);
		info.AddValue("SampleType", m_SampleType);
		info.AddValue("SamplePercentage", m_SamplePercentage);
		info.AddValue("Flags", m_Flags);
		info.AddValue("IrmEnabled", m_IrmEnabled);
		info.AddValue("IrmExpire", m_IrmExpire);
		info.AddValue("IrmReject", m_IrmReject);
		info.AddValue("ContentDBId", m_ContentDBId);
	}
}
