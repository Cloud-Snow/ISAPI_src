using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a field value. For more information about creating custom field value classes, see Custom Field Value Classes.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class FieldValue : BaseFieldControl
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.FieldValue" /> class.</summary>
	public FieldValue()
	{
		base.DisableInputFieldLabel = true;
		base.ControlMode = SPControlMode.Display;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderFieldForDisplay(HtmlTextWriter output)
	{
		output.Write(Field.GetFieldValueAsHtml(ItemFieldValue));
	}
}
