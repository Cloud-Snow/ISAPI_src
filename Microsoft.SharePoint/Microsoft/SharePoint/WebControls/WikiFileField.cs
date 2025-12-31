using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Contains the file name of a Wiki page in the form for creating or editing Wiki pages.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class WikiFileField : FileField
{
	private bool m_AllowFirstFocus = true;

	/// <summary>Gets a value indicating whether the page, on loading, can set the initial focus to the <see cref="T:Microsoft.SharePoint.WebControls.WikiFileField" /> control.</summary>
	/// <returns>true if the page is allowed to set the initial focus to the <see cref="T:Microsoft.SharePoint.WebControls.WikiFileField" /> control; otherwise, false.</returns>
	protected override bool AllowFirstFocus => m_AllowFirstFocus;

	/// <summary>Creates Literal controls as children.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		object obj = ListItem["BaseName"];
		string localizedString = SPUtility.GetLocalizedString("$Resources:core,WikiPageHomePageName;", "core", Web.Language);
		if (obj != null && SPUtility.StsCompareStrings((string)obj, localizedString))
		{
			TextBox textBox = (TextBox)TemplateContainer.FindControl("onetidIOFile");
			if (textBox != null)
			{
				textBox.Enabled = false;
				m_AllowFirstFocus = false;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.WikiFileField" /> class.</summary>
	public WikiFileField()
	{
	}
}
