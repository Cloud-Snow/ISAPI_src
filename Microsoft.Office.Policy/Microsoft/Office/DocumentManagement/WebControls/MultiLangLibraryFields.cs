using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.DocumentManagement.WebControls;

/// <summary>Renders fields conditionally, depending on file upload or new folder creation.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MultiLangLibraryFields : DocumentLibraryFields
{
	/// <summary>Gets the default template name for this <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangLibraryFields" /> object.</summary>
	/// <returns>The default template name for this <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangLibraryFields" /> object.</returns>
	protected override string DefaultTemplateName => "MultiLangFileFormFields";

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangLibraryFields" /> objects.</summary>
	public MultiLangLibraryFields()
	{
	}
}
