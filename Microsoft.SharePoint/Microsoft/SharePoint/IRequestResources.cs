using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Specifies an interface that checks user permissions during operations that may potentially alter content on the Web site. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IRequestResources
{
	/// <summary>Verifies that a user who requests an operation involving the modification of site objects has permissions to complete the specified operation.</summary>
	RequestResources RequestResources { get; }

	Guid RequestViewGuid { get; }
}
