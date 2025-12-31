using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class AssetEditHyperlink : UnsecuredLayoutsPageBase
{
	protected TextBox assetDisplayTextTextbox;

	protected PlaceHolder assetDisplayTextSection;

	protected TextBox assetBookmarkNameTextbox;

	protected RequiredFieldValidator assetBookmarkNameTextboxValidator;

	protected PlaceHolder assetBookmarkNameSection;

	protected AssetUrlSelector assetSelectedUrl;

	protected RequiredFieldValidator assetSelectedUrlValidator;

	protected TextBox assetTooltipTextbox;

	protected CheckBox assetNewWindowCheckbox;

	protected Label assetNewWindowLabel;

	protected CheckBox assetDisplayIconCheckbox;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		((DialogMaster)Page.Master).OkButton.Click += ButtonAssetEditHyperlink_Click;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
		if (!Page.IsPostBack)
		{
			assetSelectedUrl.AssetUrl = base.Request.QueryString["AssetUrl"];
			assetSelectedUrl.ValidateUrl = true;
			if ("false" == Context.Request.QueryString["AllowExternalUrls"])
			{
				assetSelectedUrl.AllowExternalUrls = false;
			}
			assetTooltipTextbox.Text = base.Request.QueryString["TooltipText"];
			string text = base.Request.QueryString["Target"];
			if (!string.IsNullOrEmpty(text) && string.Compare(text, "_blank", StringComparison.OrdinalIgnoreCase) == 0)
			{
				assetNewWindowCheckbox.Checked = true;
			}
			bool flag = false;
			if ("true" != base.Request.QueryString["ManageLinkDisplayText"])
			{
				assetDisplayTextSection.Visible = false;
				assetDisplayTextTextbox.Text = string.Empty;
				assetBookmarkNameSection.Visible = true;
				assetBookmarkNameTextbox.Text = base.Request.QueryString["Name"];
				assetBookmarkNameTextboxValidator.Enabled = true;
				assetSelectedUrlValidator.Text = SPHttpUtility.NoEncode(assetBookmarkNameTextboxValidator.Text);
				ConfigureDisplayTextClientScript();
			}
			else
			{
				assetDisplayTextSection.Visible = true;
				assetDisplayTextTextbox.Text = base.Request.QueryString["AssetText"];
				assetBookmarkNameSection.Visible = false;
				assetBookmarkNameTextbox.Text = string.Empty;
				assetBookmarkNameTextboxValidator.Enabled = false;
				flag = true;
			}
			bool flag2 = !string.IsNullOrEmpty(base.Request.QueryString["IconUrl"]) && !string.IsNullOrEmpty(base.Request.QueryString["AssetUrl"]);
			bool flag3 = string.IsNullOrEmpty(base.Request.QueryString["Name"]) && string.IsNullOrEmpty(base.Request.QueryString["AssetUrl"]);
			assetDisplayIconCheckbox.Checked = flag2 || (flag && flag3);
		}
		if (assetBookmarkNameSection.Visible && (!string.IsNullOrEmpty(assetBookmarkNameTextbox.Text) || !string.IsNullOrEmpty(assetSelectedUrl.AssetUrl)))
		{
			assetBookmarkNameTextboxValidator.Enabled = false;
			assetSelectedUrlValidator.Enabled = false;
		}
	}

	private void ConfigureDisplayTextClientScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n    function ");
		stringBuilder.Append("HandleDisplayTextChange");
		stringBuilder.Append("()\r\n    {\r\n        alert('display text handling');\r\n    }");
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(AssetEditHyperlink), "HandleDisplayTextChange", stringBuilder.ToString());
	}

	private string GetResultClientScript()
	{
		if (!string.IsNullOrEmpty(assetSelectedUrl.AssetUrl) && !CommonUtilities.IsLinkUrlValid(assetSelectedUrl.AssetUrl))
		{
			return "alert('" + SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetString("AssetPickerDialogInvalidUrlErrorMessageText")) + "');";
		}
		string text = assetSelectedUrl.AssetUrl;
		int num = text.IndexOf('?');
		if (num != -1)
		{
			text = text.Substring(0, num);
		}
		string format = "\nvar objLinkAsset = new LinkAsset(\"{0}\");\n\nwith( objLinkAsset )\n";
		string text2 = string.Format(CultureInfo.InvariantCulture, format, new object[1] { SPHttpUtility.EcmaScriptStringLiteralEncode(assetSelectedUrl.AssetUrl) });
		text2 += "{\n";
		text2 = text2 + "  TooltipText = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(assetTooltipTextbox.Text) + "\";\n";
		string scriptLiteralToEncode = "";
		string scriptLiteralToEncode2 = "";
		if (!string.IsNullOrEmpty(text))
		{
			if (assetNewWindowCheckbox.Checked)
			{
				scriptLiteralToEncode2 = "_blank";
			}
			else
			{
				text2 += "  Target = \"\";\n";
			}
			if (assetDisplayIconCheckbox.Checked)
			{
				scriptLiteralToEncode = LinkFieldValue.GetDefaultIconUrl(text, SPContext.Current.Web);
				text2 += "  UseDefaultIcon = true;\n";
			}
		}
		text2 = text2 + "  Target = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode2) + "\";\n";
		text2 = text2 + "  IconUrl = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "\";\n";
		text2 += "  ManageLinkIcon = true;\n";
		if (assetDisplayTextSection.Visible)
		{
			if (string.IsNullOrEmpty(assetDisplayTextTextbox.Text))
			{
				assetDisplayTextTextbox.Text = LinkFieldValue.GetDefaultDisplayText(assetSelectedUrl.AssetUrl);
			}
			text2 = text2 + "  AssetText = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(assetDisplayTextTextbox.Text) + "\";\n";
			text2 += "  ManageLinkDisplayText = true;\n";
		}
		else
		{
			text2 = text2 + "  AssetText = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(LinkFieldValue.GetDefaultDisplayText(assetSelectedUrl.AssetUrl)) + "\";\n";
			text2 += "  ManageLinkDisplayText = false;\n";
		}
		if (assetBookmarkNameSection.Visible)
		{
			text2 = text2 + "  Name = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(assetBookmarkNameTextbox.Text) + "\";\n";
		}
		text2 += "}\n";
		if (SPUtility.ContextCompatibilityLevel < 15)
		{
			text2 += "setModalDialogReturnValue(window,objLinkAsset);\n";
			return text2 + "window.close();\n";
		}
		text2 += "var modalDialog = SP.UI.ModalDialog.get_childDialog();\n";
		text2 += "if(APD_Def(modalDialog))";
		text2 += "{\n";
		text2 += "     modalDialog.set_returnValue(objLinkAsset);";
		text2 += "     modalDialog.close(SP.UI.DialogResult.OK);";
		return text2 + "}\n";
	}

	protected void ButtonAssetEditHyperlink_Click(object sender, EventArgs e)
	{
		if (Page.IsValid)
		{
			SPPageContentManager.RegisterStartupScript(Page, typeof(AssetEditHyperlink), "ButtonAssetEditHyperlinkCloseDialog", GetResultClientScript());
		}
	}
}
