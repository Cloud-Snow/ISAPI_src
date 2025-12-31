using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DocumentServiceCollection : ServiceCollection
{
	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public new DocumentService this[Guid serviceId] => null;

	internal DocumentServiceCollection(TopologyManager tm)
		: base(tm, DocumentService.ServiceClass)
	{
	}

	internal DocumentServiceCollection(TopologyManager tm, Server server)
		: base(tm, DocumentService.ServiceClass, server)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="documentService"></param>
	public DocumentService Add(DocumentService documentService)
	{
		throw new NotSupportedException();
	}
}
