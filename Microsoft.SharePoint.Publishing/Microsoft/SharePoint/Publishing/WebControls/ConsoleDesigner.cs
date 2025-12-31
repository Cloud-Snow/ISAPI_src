using System.Security.Permissions;
using System.Web.UI.Design;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Extends the design-mode behavior of a Web server control.</summary>
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class ConsoleDesigner : ControlDesigner
{
	/// <summary>Retrieves the HTML markup that is used to represent the control at design time.</summary>
	/// <returns>The HTML markup used to represent the control at design time.</returns>
	public override string GetDesignTimeHtml()
	{
		return "";
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleDesigner" /> class.</summary>
	public ConsoleDesigner()
	{
	}
}
