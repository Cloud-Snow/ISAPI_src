using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class FollowMultiplePeopleDialogPage : FollowMultiplePeopleBasePage
{
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		followButton.Text = StringResourceManager.GetString(LocStringId.MyPage_FollowButton_Text);
		followButton.Attributes.Remove("accesskey");
		followButton.Attributes.Add("accesskey", StringResourceManager.GetString(LocStringId.SvrAdminServerAdd_Follow_AccessKey));
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (ButtonSave())
		{
			string strDialogRetval = string.Empty;
			if (!string.IsNullOrEmpty(m_strFollowedPeople))
			{
				strDialogRetval = SPHttpUtility.EcmaScriptStringLiteralEncode(m_strFollowedPeople);
			}
			CloseDialog(strDialogRetval);
		}
	}

	private void CloseDialog(string strDialogRetval)
	{
		Page.Response.Clear();
		string text = "\r\n                if (window.parent.frameElement && window.parent.frameElement.commitPopup)\r\n                {\r\n                    window.parent.frameElement.commitPopup('" + strDialogRetval + "');\r\n                }\r\n                else if (window.frameElement && window.frameElement.commitPopup)\r\n                {\r\n                    window.frameElement.commitPopup('" + strDialogRetval + "');\r\n                }\r\n                else\r\n                {\r\n                    window.parent.close();\r\n                }";
		Page.Response.Write("<script type='text/javascript'>" + text + "</script>");
		Page.Response.End();
	}
}
