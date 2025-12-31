using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CommunityJoinPage : LayoutsPageBase
{
	protected AccessRequestsDialog AccessRequestsDialog;

	protected FormattedString JoinDialogText;

	protected FormattedString ErrorMsgText;

	protected ButtonSection AutoApprovalButtonSection;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (base.Web.Site.ReadOnly)
		{
			ErrorMsgText.Visible = true;
			ErrorMsgText.FormatText = StringResourceManager.GetString(LocStringId.Communities_JoinPage_SiteInReadOnlyMode);
		}
		else if (CommunityUtils.IsAutoApprovalEnabled(base.Web))
		{
			JoinDialogText.FormatText = StringResourceManager.GetString(LocStringId.Communities_JoinPage_Text);
			AccessRequestsDialog.Visible = false;
			AccessRequestsDialog.RedirectToHostPageOnPostback = false;
			AutoApprovalButtonSection.Visible = true;
		}
		else if (!CommunityUtils.IsRequestAccessEnabled(base.Web))
		{
			ErrorMsgText.Visible = true;
			ErrorMsgText.FormatText = StringResourceManager.GetString(LocStringId.Communities_JoinPage_AccessRequestsNotEnabled);
		}
		if (ErrorMsgText.Visible)
		{
			AccessRequestsDialog.Visible = false;
			AccessRequestsDialog.RedirectToHostPageOnPostback = false;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		CssRegistration.Register(CommunitiesConstants.CommunitiesCssFile);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnUnload(EventArgs e)
	{
		if (Page.IsPostBack && !CommunityUtils.IsAutoApprovalEnabled(base.Web))
		{
			CommunityUtils.EnsureCommunityAccessRequestsEventReceiver(base.Web);
		}
		base.OnUnload(e);
	}

	protected void BtnJoinYes_Click(object sender, EventArgs e)
	{
		if (CommunityUtils.IsAutoApprovalEnabled(base.Web))
		{
			CommunityUtils.HandleAutoApprovalRequest(base.Web, base.Web.CurrentUser);
			CommunityJoinUtils.FollowAndNotify(base.Web);
			if (base.IsDialogMode)
			{
				string s = "<script type=\"text/javascript\">window.frameElement.commonModalDialogClose(1, null);</script>";
				base.Response.Clear();
				base.Response.Write(s);
				base.Response.End();
			}
		}
	}
}
