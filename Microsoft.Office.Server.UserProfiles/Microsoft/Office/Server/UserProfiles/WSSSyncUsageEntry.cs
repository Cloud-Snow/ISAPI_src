using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WSSSyncUsageEntry : SPUsageEntry, ISerializableUsageEntry
{
	private DateTime m_ImportStartTime;

	private DateTime m_ImportEndTime;

	private short m_SyncType;

	private string m_ServerName;

	private string m_DatabaseName;

	private string m_Message1;

	private string m_Message2;

	private string m_Message3;

	private string m_Message4;

	private string m_Message5;

	private string m_Message6;

	private string m_Message7;

	private string m_Message8;

	private long m_NumTenants;

	private long m_NumModifiedProfiles;

	private long m_NumSitesProcessed;

	private long m_NumSitesSkipped;

	private long m_NumSitesNeedFullSync;

	private long m_NumUsersProcessed;

	private long m_NumUsersFailed;

	private long m_NumSitesFailed;

	public override Type ParentType => typeof(WSSSyncUsageDefinition);

	public DateTime ImportStartTime
	{
		get
		{
			return m_ImportStartTime;
		}
		set
		{
			m_ImportStartTime = value;
		}
	}

	public DateTime ImportEndTime
	{
		get
		{
			return m_ImportEndTime;
		}
		set
		{
			m_ImportEndTime = value;
		}
	}

	public short SyncType
	{
		get
		{
			return m_SyncType;
		}
		set
		{
			m_SyncType = value;
		}
	}

	public string ServerName
	{
		get
		{
			return m_ServerName;
		}
		set
		{
			m_ServerName = value;
		}
	}

	public string DatabaseName
	{
		get
		{
			return m_DatabaseName;
		}
		set
		{
			m_DatabaseName = value;
		}
	}

	public string Message1
	{
		get
		{
			return m_Message1;
		}
		set
		{
			m_Message1 = value;
		}
	}

	public string Message2
	{
		get
		{
			return m_Message2;
		}
		set
		{
			m_Message2 = value;
		}
	}

	public string Message3
	{
		get
		{
			return m_Message3;
		}
		set
		{
			m_Message3 = value;
		}
	}

	public string Message4
	{
		get
		{
			return m_Message4;
		}
		set
		{
			m_Message4 = value;
		}
	}

	public string Message5
	{
		get
		{
			return m_Message5;
		}
		set
		{
			m_Message5 = value;
		}
	}

	public string Message6
	{
		get
		{
			return m_Message6;
		}
		set
		{
			m_Message6 = value;
		}
	}

	public string Message7
	{
		get
		{
			return m_Message7;
		}
		set
		{
			m_Message7 = value;
		}
	}

	public string Message8
	{
		get
		{
			return m_Message8;
		}
		set
		{
			m_Message8 = value;
		}
	}

	public long NumTenants
	{
		get
		{
			return m_NumTenants;
		}
		set
		{
			m_NumTenants = value;
		}
	}

	public long NumModifiedProfiles
	{
		get
		{
			return m_NumModifiedProfiles;
		}
		set
		{
			m_NumModifiedProfiles = value;
		}
	}

	public long NumSitesProcessed
	{
		get
		{
			return m_NumSitesProcessed;
		}
		set
		{
			m_NumSitesProcessed = value;
		}
	}

	public long NumSitesSkipped
	{
		get
		{
			return m_NumSitesSkipped;
		}
		set
		{
			m_NumSitesSkipped = value;
		}
	}

	public long NumSitesNeedFullSync
	{
		get
		{
			return m_NumSitesNeedFullSync;
		}
		set
		{
			m_NumSitesNeedFullSync = value;
		}
	}

	public long NumUsersProcessed
	{
		get
		{
			return m_NumUsersProcessed;
		}
		set
		{
			m_NumUsersProcessed = value;
		}
	}

	public long NumUsersFailed
	{
		get
		{
			return m_NumUsersFailed;
		}
		set
		{
			m_NumUsersFailed = value;
		}
	}

	public long NumSitesFailed
	{
		get
		{
			return m_NumSitesFailed;
		}
		set
		{
			m_NumSitesFailed = value;
		}
	}

	public WSSSyncUsageEntry()
	{
	}

	internal WSSSyncUsageEntry(SPKeyValuePairSerializationInfo info)
	{
		info.TryGetValue<DateTime>("ImportStartTime", out m_ImportStartTime);
		info.TryGetValue<DateTime>("ImportEndTime", out m_ImportEndTime);
		info.TryGetValue<short>("SyncType", out m_SyncType);
		info.TryGetValue<string>("ServerName", out m_ServerName);
		info.TryGetValue<string>("DatabaseName", out m_DatabaseName);
		info.TryGetValue<string>("Message1", out m_Message1);
		info.TryGetValue<string>("Message2", out m_Message2);
		info.TryGetValue<string>("Message3", out m_Message3);
		info.TryGetValue<string>("Message4", out m_Message4);
		info.TryGetValue<string>("Message5", out m_Message5);
		info.TryGetValue<string>("Message6", out m_Message6);
		info.TryGetValue<string>("Message7", out m_Message7);
		info.TryGetValue<string>("Message8", out m_Message8);
		info.TryGetValue<long>("NumTenants", out m_NumTenants);
		info.TryGetValue<long>("NumModifiedProfiles", out m_NumModifiedProfiles);
		info.TryGetValue<long>("NumSitesProcessed", out m_NumSitesProcessed);
		info.TryGetValue<long>("NumSitesSkipped", out m_NumSitesSkipped);
		info.TryGetValue<long>("NumSitesNeedFullSync", out m_NumSitesNeedFullSync);
		info.TryGetValue<long>("NumUsersProcessed", out m_NumUsersProcessed);
		info.TryGetValue<long>("NumUsersFailed", out m_NumUsersFailed);
		info.TryGetValue<long>("NumSitesFailed", out m_NumSitesFailed);
	}

	public WSSSyncUsageEntry(object[] value)
		: base(value)
	{
		m_ImportStartTime = (DateTime)value[SPUsageEntry.CommonColumnCount];
		checked
		{
			m_ImportEndTime = (DateTime)value[SPUsageEntry.CommonColumnCount + 1];
			m_SyncType = (short)value[SPUsageEntry.CommonColumnCount + 2];
			m_ServerName = (string)value[SPUsageEntry.CommonColumnCount + 3];
			m_DatabaseName = (string)value[SPUsageEntry.CommonColumnCount + 4];
			m_Message1 = (string)value[SPUsageEntry.CommonColumnCount + 5];
			m_Message2 = (string)value[SPUsageEntry.CommonColumnCount + 6];
			m_Message3 = (string)value[SPUsageEntry.CommonColumnCount + 7];
			m_Message4 = (string)value[SPUsageEntry.CommonColumnCount + 8];
			m_Message5 = (string)value[SPUsageEntry.CommonColumnCount + 9];
			m_Message6 = (string)value[SPUsageEntry.CommonColumnCount + 10];
			m_Message7 = (string)value[SPUsageEntry.CommonColumnCount + 11];
			m_Message8 = (string)value[SPUsageEntry.CommonColumnCount + 12];
			m_NumTenants = (long)value[SPUsageEntry.CommonColumnCount + 13];
			m_NumModifiedProfiles = (long)value[SPUsageEntry.CommonColumnCount + 14];
			m_NumSitesProcessed = (long)value[SPUsageEntry.CommonColumnCount + 15];
			m_NumSitesSkipped = (long)value[SPUsageEntry.CommonColumnCount + 16];
			m_NumSitesNeedFullSync = (long)value[SPUsageEntry.CommonColumnCount + 17];
			m_NumUsersProcessed = (long)value[SPUsageEntry.CommonColumnCount + 18];
			m_NumUsersFailed = (long)value[SPUsageEntry.CommonColumnCount + 19];
			m_NumSitesFailed = (long)value[SPUsageEntry.CommonColumnCount + 20];
		}
	}

	void ISerializableUsageEntry.GetObjectData(SPKeyValuePairSerializationInfo info)
	{
		info.AddValue("ImportStartTime", m_ImportStartTime);
		info.AddValue("ImportEndTime", m_ImportEndTime);
		info.AddValue("SyncType", m_SyncType);
		info.AddValue("ServerName", m_ServerName);
		info.AddValue("DatabaseName", m_DatabaseName);
		info.AddValue("Message1", m_Message1);
		info.AddValue("Message2", m_Message2);
		info.AddValue("Message3", m_Message3);
		info.AddValue("Message4", m_Message4);
		info.AddValue("Message5", m_Message5);
		info.AddValue("Message6", m_Message6);
		info.AddValue("Message7", m_Message7);
		info.AddValue("Message8", m_Message8);
		info.AddValue("NumTenants", m_NumTenants);
		info.AddValue("NumModifiedProfiles", m_NumModifiedProfiles);
		info.AddValue("NumSitesProcessed", m_NumSitesProcessed);
		info.AddValue("NumSitesSkipped", m_NumSitesSkipped);
		info.AddValue("NumSitesNeedFullSync", m_NumSitesNeedFullSync);
		info.AddValue("NumUsersProcessed", m_NumUsersProcessed);
		info.AddValue("NumUsersFailed", m_NumUsersFailed);
		info.AddValue("NumSitesFailed", m_NumSitesFailed);
	}

	public string AddMessage(string format, params object[] args)
	{
		string text = string.Format(CultureInfo.InvariantCulture, format, args);
		if (string.IsNullOrEmpty(m_Message1))
		{
			m_Message1 = text;
		}
		else if (string.IsNullOrEmpty(m_Message2))
		{
			m_Message2 = text;
		}
		else if (string.IsNullOrEmpty(m_Message3))
		{
			m_Message3 = text;
		}
		else if (string.IsNullOrEmpty(m_Message4))
		{
			m_Message4 = text;
		}
		else if (string.IsNullOrEmpty(m_Message5))
		{
			m_Message5 = text;
		}
		else if (string.IsNullOrEmpty(m_Message6))
		{
			m_Message6 = text;
		}
		else if (string.IsNullOrEmpty(m_Message7))
		{
			m_Message7 = text;
		}
		else if (string.IsNullOrEmpty(m_Message8))
		{
			m_Message8 = text;
		}
		return text;
	}
}
