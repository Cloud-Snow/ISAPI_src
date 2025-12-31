using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Defines a property that allows a Web Part to add menu items to the Add Web Parts gallery tool pane.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public interface IAddtoGallery
{
	/// <summary>Gets the XML fragment that defines the menu items added to the menu of the Add Web Parts gallery tool pane.</summary>
	/// <returns>String Contains the options displayed in the Web Part gallery menu.</returns>
	string GalleryOptions { get; }
}
