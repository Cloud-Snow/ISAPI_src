using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Content;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ContentCollection
{
	string Name { get; }

	string Description { get; set; }

	Pipeline Pipeline { get; set; }

	string Created { get; }

	string Cleared { get; }

	int DocumentCount { get; }

	DateTime? LastInput { get; }
}
