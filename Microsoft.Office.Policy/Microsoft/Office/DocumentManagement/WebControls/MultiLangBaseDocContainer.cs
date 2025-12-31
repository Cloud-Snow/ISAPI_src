using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.DocumentManagement.WebControls;

/// <summary>Contains the custom base document control for the MultiLanguage document library.
/// </summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MultiLangBaseDocContainer : BaseFieldControl
{
	/// <summary>Gets the default template for this <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangBaseDocContainer" /> object.</summary>
	/// <returns>The default template for this <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangBaseDocContainer" /> object.</returns>
	protected override string DefaultTemplateName => "MultiLangBaseDocField_Input";

	/// <summary>Gets the display template for this <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangBaseDocContainer" /> object.</summary>
	/// <returns>The display template for this <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangBaseDocContainer" /> object.</returns>
	public override string DisplayTemplateName => "MultiLangBaseDocField_Display";

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangBaseDocContainer" /> object.</summary>
	public MultiLangBaseDocContainer()
	{
	}
}
