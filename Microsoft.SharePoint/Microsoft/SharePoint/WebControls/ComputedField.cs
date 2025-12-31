using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a control that provides form behavior for a Computed field.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ComputedField : BaseFieldControl
{
	/// <summary>Gets or sets a value that indicates whether the field is visible.</summary>
	/// <returns>true if the field is visible; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (base.ControlMode == SPControlMode.New)
			{
				return false;
			}
			return base.Visible;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Represents an overridable method to update the field value of the ComputedField component.</summary>
	public override void UpdateFieldValueInItem()
	{
	}

	/// <summary>Renders the ComputedField component.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.
	/// </param>
	protected override void RenderFieldForInput(HtmlTextWriter output)
	{
		RenderFieldForDisplay(output);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.ComputedField" /> class.</summary>
	public ComputedField()
	{
	}
}
