using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DocumentWorkspace : TopologyObjectBase
{
	public Guid PortalUrlId
	{
		get
		{
			return Guid.Empty;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	public string Name
	{
		get
		{
			return null;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	public string Url
	{
		get
		{
			return null;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	public DocumentService DocumentService
	{
		get
		{
			return null;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <param name="name"></param>
	/// <param name="url"></param>
	/// <param name="documentService"></param>
	public DocumentWorkspace(string name, string url, DocumentService documentService)
	{
	}

	/// <param name="force"></param>
	public override void Commit(bool force)
	{
		throw new NotSupportedException();
	}
}
