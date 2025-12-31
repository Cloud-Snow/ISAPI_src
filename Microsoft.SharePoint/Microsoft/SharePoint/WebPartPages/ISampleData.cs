using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Required if a Web Part wants to display sample data for data source controls.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISampleData
{
	/// <summary>Gets or sets a value that indicates whether to show sample data.</summary>
	bool ShowSampleData { get; set; }
}
