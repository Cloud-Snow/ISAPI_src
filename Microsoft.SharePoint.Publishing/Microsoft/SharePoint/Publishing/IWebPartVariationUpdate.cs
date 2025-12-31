using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>An interface that is implemented by using Web Parts. Use this interface when you need to update properties for a Web Part control that is copied to a Variation site.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IWebPartVariationUpdate
{
	/// <summary>Updates any properties within a Web Part control that are dependent on the location of the page in the server hierarchy.</summary>
	/// <param name="ownerWeb">Owner of the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /></param>
	void Update(PublishingWeb ownerWeb);
}
