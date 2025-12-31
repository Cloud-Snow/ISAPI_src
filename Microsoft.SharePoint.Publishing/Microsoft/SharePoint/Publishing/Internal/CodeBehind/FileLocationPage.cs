using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class FileLocationPage : BasePublishingPage
{
	protected EncodedLiteral messageText;

	protected override SPBasePermissions RightsRequired => CommonUtilities.DesignerRequiredRightsMask;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
		string valueToEncode = CommonUtilities.ConcatFileSystemPaths("", Page.Request.QueryString["location"]);
		messageText.Text = string.Format(CultureInfo.InvariantCulture, HttpContext.GetGlobalResourceObject("cms", "htmldesignpreviewwithstatus_filelocation_pagetext", CultureInfo.CurrentUICulture).ToString(), new object[1] { SPHttpUtility.HtmlEncode(valueToEncode) });
	}
}
