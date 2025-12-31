using System;

namespace Microsoft.Office.Server.Audience;

internal class AudienceInfo
{
	private Guid m_AudienceID;

	private string m_AudienceName;

	private string m_AudienceDescription;

	private string m_OwnerAccountName;

	private AudienceGroupOperation m_AudienceGroupOperation;

	private AudienceGroupOperation m_NewAudienceGroupOperation;

	private DateTime m_LastCompilation;

	private DateTime m_CreateTime;

	private DateTime m_LastRuleUpdate;

	private DateTime m_LastPropertyUpdate;

	private int m_MemberShipCount;

	private string m_LastError;

	public Guid AudienceID => m_AudienceID;

	public string AudienceName
	{
		get
		{
			return m_AudienceName;
		}
		set
		{
			m_AudienceName = value;
		}
	}

	public string AudienceDescription
	{
		get
		{
			return m_AudienceDescription;
		}
		set
		{
			m_AudienceDescription = value;
		}
	}

	public string OwnerAccountName
	{
		get
		{
			return m_OwnerAccountName;
		}
		set
		{
			m_OwnerAccountName = value;
		}
	}

	public DateTime LastPropertyUpdate
	{
		get
		{
			return m_LastPropertyUpdate;
		}
		set
		{
			m_LastPropertyUpdate = value;
		}
	}

	public DateTime CreateTime
	{
		get
		{
			return m_CreateTime;
		}
		set
		{
			m_CreateTime = value;
		}
	}

	public AudienceGroupOperation GroupOperation => m_AudienceGroupOperation;

	internal AudienceGroupOperation NewGroupOperation
	{
		get
		{
			return m_NewAudienceGroupOperation;
		}
		set
		{
			m_NewAudienceGroupOperation = value;
		}
	}

	public DateTime LastRuleUpdate => m_LastRuleUpdate;

	public DateTime LastCompilation => m_LastCompilation;

	public int MemberShipCount => m_MemberShipCount;

	public string LastError => m_LastError;

	public AudienceInfo(Guid AudienceID, string AudienceName, string AudienceDescription, string OwnerAccountName, AudienceGroupOperation GroupOperation, DateTime LastRuleUpdate, DateTime LastCompilation, int MemberShipCount, string LastError, DateTime LastPropertyUpdate, DateTime CreateTime)
	{
		m_AudienceID = AudienceID;
		m_AudienceName = AudienceName;
		m_AudienceDescription = AudienceDescription;
		m_OwnerAccountName = OwnerAccountName;
		m_AudienceGroupOperation = GroupOperation;
		m_NewAudienceGroupOperation = GroupOperation;
		m_LastRuleUpdate = LastRuleUpdate;
		m_LastCompilation = LastCompilation;
		m_MemberShipCount = MemberShipCount;
		m_LastError = LastError;
		m_LastPropertyUpdate = LastPropertyUpdate;
		m_CreateTime = CreateTime;
	}

	internal void Update(string AudienceName, string AudienceDescription, string OwnerAccountName, AudienceGroupOperation GroupOperation, DateTime LastRuleUpdate, DateTime LastCompilation, int MemberShipCount, DateTime LastPropertyUpdate, DateTime CreateTime)
	{
		m_AudienceName = AudienceName;
		m_AudienceDescription = AudienceDescription;
		m_OwnerAccountName = OwnerAccountName;
		m_AudienceGroupOperation = GroupOperation;
		m_NewAudienceGroupOperation = GroupOperation;
		m_LastRuleUpdate = LastRuleUpdate;
		m_LastCompilation = LastCompilation;
		m_MemberShipCount = MemberShipCount;
		m_LastPropertyUpdate = LastPropertyUpdate;
		m_CreateTime = CreateTime;
	}

	internal void CommitNewGroupOperation()
	{
		m_AudienceGroupOperation = m_NewAudienceGroupOperation;
	}
}
