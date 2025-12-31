using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CommunityJoinWebPart : Microsoft.SharePoint.WebPartPages.WebPart, IPostBackEventHandler
{
	private const string strJoinCommunityJSKey = "__CommunityJoinJS_";

	private bool m_hideWebPart;

	private HtmlGenericControl _joinContainer;

	private Label _designTimeMessage;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		m_hideWebPart = true;
		try
		{
			SPWeb web = SPContext.Current.Web;
			if (!CommunityUtils.IsAnonymousAccess() && (CommunityUtils.IsRequestAccessEnabled(web) || CommunityUtils.IsAutoApprovalEnabled(web)))
			{
				EventChangeRecord record = new EventChangeRecord(web);
				SPListItem membersListItemForUser = CommunityUtils.GetMembersListItemForUser(record, web.CurrentUser);
				if (membersListItemForUser == null || !CommunityUtils.IsMemberActive(membersListItemForUser))
				{
					ULS.SendTraceTag(791875u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "The user is not an active member in the community. Making the community join web part visible");
					m_hideWebPart = false;
				}
			}
		}
		catch (ArgumentException)
		{
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		CssRegistration.Register(CommunitiesConstants.CommunitiesCssFile);
		if (!IsInEditMode())
		{
			CommunityUtils.SetWebPartVisibility(m_hideWebPart, this);
		}
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}

	private static string _GenerateJoinCommunityJS(SPWeb web)
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		string text = string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Communities_Join_DialogTitle), new object[1] { web.Title });
		string layoutsPageUrl = CommunityUtils.GetLayoutsPageUrl(web, CommunitiesConstants.CommunityJoinPage);
		stringBuilder.Append("\r\n                    var OnCloseDialogCallback = function(dialogResult, dialogReturnValue)\r\n                    {\r\n                        SP.UI.ModalDialog.RefreshPage(1);\r\n                    }\r\n\r\n                    function ShowCommunityJoinDialog()\r\n                    {\t\r\n                        var options = { \r\n                            url: '" + layoutsPageUrl + "', \r\n                            title: '" + text + "',\r\n                            dialogReturnValueCallback: OnCloseDialogCallback\r\n                        };\r\n\r\n                        SP.UI.ModalDialog.showModalDialog(options);\r\n                    }\r\n\r\n                    function CommunityJoinDelayUntilCoreLoaded()\r\n                    {\r\n                        ExecuteOrDelayUntilScriptLoaded(ShowCommunityJoinDialog, \"sp.ui.dialog.js\");\r\n                    }\r\n\r\n                    _spBodyOnLoadFunctionNames.push('CommunityJoinDelayUntilCoreLoaded');\r\n            ");
		return stringBuilder.ToString();
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (IsInEditMode())
		{
			_designTimeMessage.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Communities_Join_Message));
			_designTimeMessage.Visible = true;
		}
		base.OnPreRender(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == "JoinCommand")
		{
			OnJoinButtonClicked();
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		_designTimeMessage = new Label();
		_designTimeMessage.ID = "DesignTimeMessage";
		_designTimeMessage.Visible = false;
		Controls.Add(_designTimeMessage);
		if (m_hideWebPart)
		{
			return;
		}
		string text = "__doPostBack('" + UniqueID + "','JoinCommand')";
		string text2 = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Communities_Join_Text));
		SPWeb contextWeb = SPControl.GetContextWeb(Context);
		if (!CommunityUtils.IsAutoApprovalEnabled(contextWeb))
		{
			int accessRequestStatusForCurrentUser = CommunityUtils.GetAccessRequestStatusForCurrentUser(contextWeb);
			if (accessRequestStatusForCurrentUser == CommunitiesConstants.AccessRequestsListStatusPending)
			{
				ULS.SendTraceTag(791877u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "There is an access request pending for the current user.");
				text2 = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Communities_Join_WaitingForApproval));
			}
		}
		_joinContainer = new HtmlGenericControl("div");
		_joinContainer.ID = "JoinContainer";
		_joinContainer.Attributes["class"] = "ms-core-defaultFont ms-comm-joinButtonContainer";
		_joinContainer.InnerHtml = "<input type=\"button\" id=\"JoinButton\" class=\"ms-comm-joinButton ms-button-emphasize\" \r\n                                        value=\"" + text2 + "\" \r\n                                        onclick=\"" + text + "\"></input>";
		Controls.Add(_joinContainer);
	}

	protected override void RenderWebPart(HtmlTextWriter output)
	{
		if (!CommunityUtils.IsCommunitySiteFeatureActivated(SPContext.Current.Web))
		{
			output.RenderBeginTag(HtmlTextWriterTag.Div);
			output.WriteEncodedText(StringResourceManager.GetString(LocStringId.Communities_Webpart_Message));
			output.RenderEndTag();
		}
		else
		{
			base.RenderWebPart(output);
		}
	}

	private void OnJoinButtonClicked()
	{
		SPWeb web = SPControl.GetContextWeb(Context);
		bool flag = false;
		if (CommunityUtils.IsAutoApprovalEnabled(web))
		{
			CommunityUtils.HandleAutoApprovalRequest(web, web.CurrentUser);
			flag = true;
		}
		else if (CommunityUtils.DoesUserHavePermissionsToBecomeMember(web, web.CurrentUser))
		{
			if (!SPUtility.ValidateFormDigest())
			{
				throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "PageSecurityValidationFailed"));
			}
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(web.Site.ID);
				using SPWeb web2 = sPSite.OpenWeb(web.ID);
				EventChangeRecord eventChangeRecord = new EventChangeRecord(web2);
				CommunityUtils.EnsureUserInMembersList(eventChangeRecord, web.CurrentUser);
				eventChangeRecord.UpdateDirtyItems();
			});
			flag = true;
		}
		else
		{
			ULS.SendTraceTag(791876u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "The user does not have enough permissions to become a member.");
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), "__CommunityJoinJS_", _GenerateJoinCommunityJS(web));
		}
		if (flag)
		{
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), "__JoinSuccessNotificationJS_", CommunityJoinUtils.GenerateJoinSuccessNotificationJS(web));
			m_hideWebPart = true;
			CommunityJoinUtils.FollowAndNotify(web);
		}
	}

	private bool IsInEditMode()
	{
		bool result = false;
		if (Page is WikiEditPage)
		{
			SPContext current = SPContext.Current;
			result = current.FormContext != null && current.FormContext.FormMode == SPControlMode.Edit;
		}
		else if (base.WebPartManager != null)
		{
			result = base.WebPartManager.DisplayMode != WebPartManager.BrowseDisplayMode;
		}
		return result;
	}
}
