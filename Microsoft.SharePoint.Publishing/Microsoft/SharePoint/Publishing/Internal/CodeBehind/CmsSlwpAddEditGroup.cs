using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CmsSlwpAddEditGroup : UnsecuredLayoutsPageBase
{
	private enum Mode
	{
		Add,
		Edit
	}

	protected TextBox nameTextBox;

	protected CustomValidator nameCustomValidator;

	private string linkId;

	private List<string> availableGroups = new List<string>();

	private Mode mode;

	protected PlaceHolder placeHolderHeaderPageTitle;

	protected override void OnInit(EventArgs e)
	{
		ULS.Initialize();
		ULS.SendTraceTag(913273712u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpAddEditGroup.OnInit");
		base.OnInit(e);
		registerForEvents();
	}

	protected override void OnLoad(EventArgs e)
	{
		ULS.SendTraceTag(913273713u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpAddEditGroup.OnLoad");
		string strA = Page.Request.QueryString["Mode"];
		if (string.Compare(strA, "Edit", StringComparison.OrdinalIgnoreCase) == 0)
		{
			mode = Mode.Edit;
			string text = Page.Request.QueryString["LinkId"];
			linkId = text;
		}
		if (mode == Mode.Add)
		{
			placeHolderHeaderPageTitle.Controls.Add(new LiteralControl(Resources.GetString("SlwpNewGroupText")));
		}
		else
		{
			placeHolderHeaderPageTitle.Controls.Add(new LiteralControl(Resources.GetString("SlwpEditGroupText")));
		}
		populateAvailableGroups();
		base.OnLoad(e);
	}

	protected void ValidateGroupName(object source, ServerValidateEventArgs args)
	{
		string text = args.Value;
		try
		{
			text = SummaryLinkInputValidator.TrimAndValidateGroupName(text);
			if (mode == Mode.Edit)
			{
				string strB = Page.Request.Form["OriginalName"];
				if (string.Compare(text, strB, StringComparison.OrdinalIgnoreCase) != 0)
				{
					SummaryLinkInputValidator.ValidateGroupNameAgainstAvailableGroups(text, availableGroups);
				}
			}
			else
			{
				SummaryLinkInputValidator.ValidateGroupNameAgainstAvailableGroups(text, availableGroups);
			}
			nameTextBox.Text = text;
		}
		catch (ArgumentException ex)
		{
			nameCustomValidator.ErrorMessage = ex.Message;
			nameTextBox.Text = text;
			args.IsValid = false;
		}
	}

	private void registerForEvents()
	{
		ULS.SendTraceTag(913273714u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpAddEditGroup.registerForEvents");
		((DialogMaster)Page.Master).OkButton.Click += BtnCmsSlwpAddEditGroupOKClick;
	}

	protected void BtnCmsSlwpAddEditGroupOKClick(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			ULS.SendTraceTag(913273715u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpAddEditGroup: Page.IsValid is false");
			return;
		}
		string script = "setModalDialogReturnValue(window,\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(getReturnValue()) + "\"); window.close(); ";
		SPPageContentManager.RegisterStartupScript(Page, typeof(CmsSlwpAddEditGroup), "CmsSlwpAddEditGroup", script);
	}

	private string getReturnValue()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("SLWP_PARAM");
		if (mode == Mode.Add)
		{
			stringBuilder.Append(";Action=AddGroup");
		}
		else
		{
			stringBuilder.Append(";Action=EditGroup");
			stringBuilder.Append(";LinkId=" + SPHttpUtility.UrlKeyValueEncode(linkId));
		}
		stringBuilder.Append(";Name=" + SPHttpUtility.UrlKeyValueEncode(nameTextBox.Text));
		return stringBuilder.ToString();
	}

	private void populateAvailableGroups()
	{
		string text = Page.Request.Form["AvailableGroups"];
		if (text != null)
		{
			string[] array = text.Split('&');
			string[] array2 = array;
			foreach (string keyOrValueToDecode in array2)
			{
				availableGroups.Add(SPHttpUtility.UrlKeyValueDecode(keyOrValueToDecode));
			}
		}
	}
}
