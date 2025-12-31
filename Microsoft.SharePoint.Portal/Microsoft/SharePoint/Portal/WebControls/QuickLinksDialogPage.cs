using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class QuickLinksDialogPage : QuickLinksBasePage
{
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		((DialogMaster)Page.Master).OkButton.Click += OkButton_Click;
		((DialogMaster)Page.Master).OkButton.Attributes.Add("AccessKey", StringResourceManager.GetString(LocStringId.SvrAdminServerAdd_Ok_AccessKey));
		((DialogMaster)Page.Master).StrictMode = true;
		if (base.CurrentLinkType == LinkType.Suggestion)
		{
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "addedcolleagues");
			if (!string.IsNullOrEmpty(value))
			{
				((DialogMaster)Page.Master).OkButton.Text = StringResourceManager.GetString(LocStringId.MyPage_AddColleagueCheckBoxHeader_Text);
				SkipButton.Click += SkipButton_Click;
				SkipButton.Visible = true;
				SPPageContentManager.RegisterStartupScript(Page, GetType(), "__HIDECANCELBUTTON__", "document.getElementById('CancelButton').style.display = 'none';");
			}
		}
	}

	protected void SkipButton_Click(object sender, EventArgs e)
	{
		CloseDialogAndRefreshPage(string.Empty);
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (ButtonSave())
		{
			string strDialogRetval = string.Empty;
			if (base.CurrentLinkType == LinkType.Colleague && !string.IsNullOrEmpty(m_strAddedColleagues))
			{
				strDialogRetval = SPHttpUtility.EcmaScriptStringLiteralEncode(m_strAddedColleagues);
			}
			CloseDialogAndRefreshPage(strDialogRetval);
		}
	}

	private void CloseDialogAndRefreshPage(string strDialogRetval)
	{
		Page.Response.Clear();
		string text = "\r\n                if (window.parent.frameElement && window.parent.frameElement.commitPopup)\r\n                {\r\n                    window.parent.frameElement.commitPopup('" + strDialogRetval + "');\r\n                }\r\n                else if (window.frameElement && window.frameElement.commitPopup)\r\n                {\r\n                    window.frameElement.commitPopup('" + strDialogRetval + "');\r\n                }\r\n                else\r\n                {\r\n                    window.parent.close();\r\n                }";
		Page.Response.Write("<script type='text/javascript'>" + text + "</script>");
		Page.Response.End();
	}
}
