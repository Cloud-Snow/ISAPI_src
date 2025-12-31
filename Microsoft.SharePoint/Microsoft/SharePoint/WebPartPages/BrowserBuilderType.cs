using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Used to specify use of the default builder for a custom property or provide a custom builder for the property at run time.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public sealed class BrowserBuilderType
{
	/// <summary>Specifies disabling the default builder for a custom property. Use this as an argument to the HtmlDesigner attribute when using the attribute on the custom property. The HtmlDesigner attribute is defined by the <see cref="T:Microsoft.SharePoint.WebPartPages.HtmlDesignerAttribute" /> class. Currently the text entry builder is provided as a default builder for a custom string property.</summary>
	public const string NoBuilder = "MSO_NoBuilder";

	/// <summary>Specifies that a dynamic URL to a custom builder is provided at run time for a custom property. Use this as an argument to the HtmlDesigner attribute when using the attribute on the custom property. The HtmlDesigner attribute is defined by the <see cref="T:Microsoft.SharePoint.WebPartPages.HtmlDesignerAttribute" /> class.</summary>
	public const string Dynamic = "MSO_DynamicBuilder";

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.BrowserBuilderType" /> class.</summary>
	public BrowserBuilderType()
	{
	}
}
