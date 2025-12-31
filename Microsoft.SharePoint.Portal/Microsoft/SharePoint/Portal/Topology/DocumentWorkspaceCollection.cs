using System;
using System.Collections;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DocumentWorkspaceCollection : TopologyObjectCollectionBase
{
	/// <summary>Obsolete.</summary>
	/// <param name="workspaceId"></param>
	public DocumentWorkspace this[Guid workspaceId] => null;

	internal DocumentWorkspaceCollection(TopologyManager tm)
		: base(tm)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	/// <param name="service"></param>
	protected internal DocumentWorkspaceCollection(TopologyManager tm, Service service)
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
		yield break;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="obj"></param>
	protected override object CreateCollectionItem(object obj)
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="documentWorkspace"></param>
	public DocumentWorkspace Add(DocumentWorkspace documentWorkspace)
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="workspaceId"></param>
	public void Remove(Guid workspaceId)
	{
	}
}
