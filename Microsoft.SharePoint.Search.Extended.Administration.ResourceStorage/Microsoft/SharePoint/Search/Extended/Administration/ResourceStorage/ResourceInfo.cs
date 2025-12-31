using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ResourceInfo
{
	string ResourceName { get; set; }

	string ResourceType { get; set; }

	DateTime ModifiedTimeStamp { get; set; }

	string Path { get; set; }
}
