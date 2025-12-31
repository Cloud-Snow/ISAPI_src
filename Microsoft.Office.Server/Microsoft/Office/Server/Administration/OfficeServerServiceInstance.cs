using System.Runtime.InteropServices;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

[Guid("4274DBC4-7D52-474F-961B-58D84F5C28FF")]
internal sealed class OfficeServerServiceInstance : SPServiceInstance
{
	[Persisted]
	private long m_ExpirationFileTime = long.MinValue;

	[Persisted]
	private int m_DaysLeftWhenTaskWasAdded = int.MaxValue;

	public override string TypeName => StringResourceManager.GetString("OfficeServerServiceTypeName");

	internal long ExpirationFileTime
	{
		get
		{
			return m_ExpirationFileTime;
		}
		set
		{
			m_ExpirationFileTime = value;
		}
	}

	internal int DaysLeftWhenTaskWasAdded
	{
		get
		{
			return m_DaysLeftWhenTaskWasAdded;
		}
		set
		{
			m_DaysLeftWhenTaskWasAdded = value;
		}
	}

	public OfficeServerServiceInstance()
	{
	}

	public OfficeServerServiceInstance(string name, SPServer server, OfficeServerService service)
		: base(name, server, service)
	{
		base.Status = SPObjectStatus.Online;
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole && SPServerRole.Application != serverRole && SPServerRole.WebFrontEnd != serverRole && SPServerRole.DistributedCache != serverRole && SPServerRole.Search != serverRole)
		{
			return SPServerRole.Custom == serverRole;
		}
		return true;
	}
}
