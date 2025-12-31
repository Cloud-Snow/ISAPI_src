using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Provides methods and properties you must implement when creating a custom tool pane.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public interface ICustomizeToolPane
{
	/// <summary>Gets a String that contains an XML fragment that specifies a template for a custom tool pane.</summary>
	/// <returns>An XML fragment that defines a template for a custom tool pane.</returns>
	string ToolPaneTemplate { get; }

	/// <summary>Activates the display of Web Parts zones (equivalent to selecting the Design this page command on the Modify Page menu) in the Web Part page when a custom tool pane is invoked.</summary>
	/// <returns>Boolean true if displaying Web Part zones is enabled; otherwise false.</returns>
	bool ShowZoneIdentification();

	/// <summary>Creates a custom tool pane's child controls.</summary>
	/// <param name="toolpane">A <see cref="T:Microsoft.SharePoint.WebPartPages.ToolPane" /> object that represents the tool pane for which to create child controls.</param>
	void CreateToolPaneControls(ToolPane toolpane);
}
