using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a field on a form page (not a list view page) as a single-line text box. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TextField : BaseTextField
{
	/// <summary>Gets the name of the default rendering template for <see cref="T:Microsoft.SharePoint.WebControls.TextField" /> controls. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file in the folder C:\program files\common files\microsoft shared\web server extensions\12\template\controltemplates. </returns>
	protected override string DefaultTemplateName => "TextField";

	public override string CssClass
	{
		get
		{
			if (base.CssClass != null)
			{
				if (base.CssClass.IndexOf("ms-spellcheck-true") != -1)
				{
					return base.CssClass;
				}
				return base.CssClass + " ms-spellcheck-true";
			}
			return "ms-spellcheck-true";
		}
		set
		{
			base.CssClass = value;
		}
	}

	/// <summary>Creates the child text box control of the <see cref="T:Microsoft.SharePoint.WebControls.TextField" /> control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (base.IsFieldValueCached)
		{
			base.CreateChildControls();
			return;
		}
		SPFieldText sPFieldText = (SPFieldText)Field;
		if (sPFieldText == null)
		{
			return;
		}
		base.CreateChildControls();
		if (base.ControlMode != SPControlMode.Display)
		{
			textBox.MaxLength = sPFieldText.MaxLength;
			if (!string.IsNullOrEmpty(sPFieldText.Direction) && !sPFieldText.Direction.Equals("none", StringComparison.OrdinalIgnoreCase))
			{
				textBox.Attributes["dir"] = SPHttpUtility.HtmlEncode(sPFieldText.Direction);
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.TextField" /> class.</summary>
	public TextField()
	{
	}
}
