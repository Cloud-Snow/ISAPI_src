using System;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CmsSlwpEditView : UnsecuredLayoutsPageBase
{
	protected CheckBox changeExistingLinksCheckBox;

	protected PlaceHolder placeHolderHeaderPageTitle;

	protected override void OnInit(EventArgs e)
	{
		ULS.Initialize();
		ULS.SendTraceTag(913273720u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpEditView.OnInit");
		base.OnInit(e);
		registerForEvents();
	}

	protected override void OnLoad(EventArgs e)
	{
		ULS.SendTraceTag(913273721u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpEditView.OnLoad");
		base.OnLoad(e);
		placeHolderHeaderPageTitle.Controls.Add(new LiteralControl(Resources.GetString("SlwpEditViewTitleText")));
	}

	protected override void OnPreRender(EventArgs e)
	{
		SPPageContentManager.RegisterStartupScript(Page, typeof(CmsSlwpAddEditLink), "enableExistingLinksDropDown", "enableExistingLinksDropDown();");
		base.OnPreRender(e);
	}

	private void registerForEvents()
	{
		ULS.SendTraceTag(913273722u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpEditView.registerForEvents");
		((DialogMaster)Page.Master).OkButton.Click += BtnCmsSlwpEditViewOKClick;
	}

	protected void BtnCmsSlwpEditViewOKClick(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			ULS.SendTraceTag(913273904u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CmsSlwpEditView: Page.IsValid is false");
			return;
		}
		string script = "setModalDialogReturnValue(window,\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(getReturnValue()) + "\"); window.close(); ";
		SPPageContentManager.RegisterStartupScript(Page, typeof(CmsSlwpEditView), "CmsSlwpEditView", script);
	}

	private string getReturnValue()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("SLWP_PARAM");
		stringBuilder.Append(";Action=EditView");
		string keyOrValueToEncode = base.Request.Form["columnsDropDown"];
		stringBuilder.Append(";Columns=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode));
		string keyOrValueToEncode2 = base.Request.Form["itemStylesDropDown"];
		stringBuilder.Append(";LinkStyle=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode2));
		string keyOrValueToEncode3 = base.Request.Form["headerStylesDropDown"];
		stringBuilder.Append(";HeaderStyle=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode3));
		stringBuilder.Append(";UpdateAllLinks=");
		if (changeExistingLinksCheckBox.Checked)
		{
			string keyOrValueToEncode4 = base.Request.Form["changeExistingItemStylesDropDown"];
			stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode4));
		}
		return stringBuilder.ToString();
	}
}
