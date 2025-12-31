using System;
using System.Collections;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class VirtualServerCollection : TopologyObjectCollectionBase
{
	/// <summary>Obsolete.</summary>
	/// <param name="virtualServerId"></param>
	public VirtualServer this[Guid virtualServerId]
	{
		get
		{
			if (Guid.Empty == virtualServerId)
			{
				return null;
			}
			VirtualServer result = null;
			SPWebService value = base.Farm.Services.GetValue<SPWebService>(string.Empty);
			SPWebApplication value2 = value.WebApplications.GetValue<SPWebApplication>(virtualServerId);
			if (null != value2)
			{
				result = (VirtualServer)CreateCollectionItem(value2);
			}
			return result;
		}
	}

	internal VirtualServerCollection(TopologyManager tm)
		: base(tm)
	{
	}

	/// <summary>Obsolete.</summary>
	protected override SqlDataReader InitializeSqlCollection()
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="dr"></param>
	protected override object CreateSqlCollectionItem(SqlDataReader dr)
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	protected override IEnumerator InitializeCollection()
	{
		SPWebService spWssService = base.Farm.Services.GetValue<SPWebService>(string.Empty);
		foreach (SPWebApplication webApplication in spWssService.WebApplications)
		{
			yield return webApplication;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="spWssWebApplication"></param>
	protected override object CreateCollectionItem(object spWssWebApplication)
	{
		return new VirtualServer(base.TopologyManager, (SPWebApplication)spWssWebApplication);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="virtualServer"></param>
	public VirtualServer Add(VirtualServer virtualServer)
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="virtualServerId"></param>
	public void Remove(Guid virtualServerId)
	{
		if (Guid.Empty == virtualServerId)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "virtualServerId");
		}
		SPWebService value = base.Farm.Services.GetValue<SPWebService>(string.Empty);
		value.WebApplications.Remove(virtualServerId);
	}
}
