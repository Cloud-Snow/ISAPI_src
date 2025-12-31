using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Remoting;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class AddFileType : SearchApplicationAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected InputFormTextBox extensionTextBox;

	protected PageLevelError pageLevelError;

	protected InputFormCustomValidator valCustomExtension;

	protected InputFormSectionHelpText addFileTypeHelpText;

	private void Page_PreRender(object sender, EventArgs e)
	{
		string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddFileType_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }));
		pageTitle.Text = text;
		pageHeader.Text = text;
		extensionTextBox.Focus();
		if (!base.IsPostBack)
		{
			Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(GetCurrentSearchApplication(cached: false));
			if (!content.ExtensionList.IsInclusionList)
			{
				addFileTypeHelpText.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddFileType_ExtensionExclusionHelp_Text);
			}
		}
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		Extension extension = null;
		try
		{
			Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(GetCurrentSearchApplication(cached: false));
			extension = content.ExtensionList.Create(extensionTextBox.Text);
		}
		catch (ExternalException ex)
		{
			extension?.Delete();
			valCustomExtension.IsValid = false;
			switch (ex.ErrorCode)
			{
			case -2147218174:
				valCustomExtension.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddFileType_ExtensionExists_Error);
				break;
			case -2147218107:
				valCustomExtension.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddFileType_ExtensionInvalid_Error);
				break;
			default:
				valCustomExtension.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddFileType_AddExtensionUnknown_Error);
				break;
			}
			return;
		}
		catch (RemotingException ex2)
		{
			extension?.Delete();
			valCustomExtension.IsValid = false;
			Exception innerException = ex2.InnerException;
			if (innerException is COMException)
			{
				int errorCode = ((COMException)innerException).ErrorCode;
				if (errorCode == -2147218174)
				{
					valCustomExtension.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddFileType_ExtensionExists_Error);
				}
				else
				{
					valCustomExtension.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddFileType_AddExtensionUnknown_Error);
				}
			}
			else
			{
				valCustomExtension.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddFileType_AddExtensionUnknown_Error);
			}
			return;
		}
		SPUtility.Redirect(FormatPageUrlWithSSAId("managefiletypes.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		SPUtility.Redirect(FormatPageUrlWithSSAId("managefiletypes.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}
}
