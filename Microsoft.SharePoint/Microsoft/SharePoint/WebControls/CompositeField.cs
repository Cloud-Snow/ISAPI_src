using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a field control along with its label and description.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CompositeField : FieldMetadata
{
	/// <summary>Gets the name of the default rendering template for CompositeField controls.</summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file.</returns>
	protected override string DefaultTemplateName
	{
		get
		{
			if (base.ControlMode == SPControlMode.Display)
			{
				return "DisplayCompositeField";
			}
			return "CompositeField";
		}
	}

	/// <summary>Gets or sets a value that indicates whether the field is visible.</summary>
	/// <returns>true if the field is visible; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (Field == null || Field.Hidden)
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

	/// <summary>Initializes a new instance of the CompositeField component.</summary>
	public CompositeField()
	{
	}
}
