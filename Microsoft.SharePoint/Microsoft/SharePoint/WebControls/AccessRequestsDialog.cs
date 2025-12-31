using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class AccessRequestsDialog : UserControl
{
	private const int _MAX_CONV_INITIAL_DEFAULT = 3;

	private const int _MAX_CONV_MORE_DEFAULT = 50;

	protected Label RequestTitle1;

	protected Label RequestTitle2;

	protected Panel statusTextPanel;

	protected Panel mainControlPanel;

	protected HtmlTextArea txtareaMessage;

	protected HtmlInputButton btnSendRequest3;

	protected Repeater repeaterConvTemplate;

	protected HyperLink showMoreConv;

	protected Panel groupAccessRequestPanel;

	protected Panel groupJoinPanel;

	protected CheckBox groupJoinCheckBox;

	protected Label groupProfileLinkText;

	private bool p_newRequest;

	private bool groupWebChecked;

	private Guid groupId = Guid.Empty;

	protected bool newRequest
	{
		get
		{
			return p_newRequest;
		}
		set
		{
			p_newRequest = value;
		}
	}

	public bool ShowTitle
	{
		get
		{
			object obj = ViewState["ShowTitle"];
			if (obj == null)
			{
				return false;
			}
			if (bool.TryParse(obj.ToString(), out var result))
			{
				return result;
			}
			return false;
		}
		set
		{
			ViewState["ShowTitle"] = value;
		}
	}

	public bool RedirectToHostPageOnPostback
	{
		get
		{
			object obj = ViewState["RedirectToHostPageOnPostback"];
			if (obj == null)
			{
				return true;
			}
			if (bool.TryParse(obj.ToString(), out var result))
			{
				return result;
			}
			return true;
		}
		set
		{
			ViewState["RedirectToHostPageOnPostback"] = value;
		}
	}

	private Guid GroupId
	{
		get
		{
			if (!groupWebChecked)
			{
				groupWebChecked = true;
				if (SPContext.Current != null && SPContext.Current.Web != null && SPUtility.IsCompatibilityLevel15Up && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GroupAccessDenied))
				{
					groupId = SPGroupsUtility.GetGroupId(SPContext.Current.Web);
				}
			}
			return groupId;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		Guid requestedListId = Guid.Empty;
		int listItemId = -1;
		SPObjectType requestedType = SPAccessRequestsUtility.DetermineSPObjectTypeRequested(base.Request, out requestedListId, out listItemId);
		Dictionary<string, object> props = new Dictionary<string, object>();
		props["Type"] = requestedType.ToString();
		SPReliabilityMonitorBase.WriteStartTag(6604610u, "AccessDenied page was rendered", null, default(Guid), SPLogType.Engagement, props);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			SPWeb web = SPContext.GetContext(HttpContext.Current).Web;
			using SPSite sPSite = new SPSite(web.Url);
			using SPWeb webAsSystem = sPSite.OpenWeb();
			SPList requestedListAsSystem = null;
			SPListItem requestedListItemAsSystem = null;
			SPAccessRequestsUtility.GetListAndItemRequested(requestedListId, listItemId, requestedType, webAsSystem, out requestedListAsSystem, out requestedListItemAsSystem);
			bool flag = SPAccessRequestsUtility.ShouldInitAccessRequestsCtrl(ref requestedType, webAsSystem, requestedListAsSystem, requestedListItemAsSystem);
			if (flag)
			{
				if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU25))
				{
					if (Page.IsPostBack)
					{
						SPReliabilityMonitorBase.WriteUsageTag(8915082u, "AccessRequest postback was conducted", null, default(Guid), props);
						if (GroupId != Guid.Empty)
						{
							SPReliabilityMonitorBase.WriteUsageTag(8915083u, "AccessRequest postback was conducted in a group", null, default(Guid), props);
							TryAddToGroupIfNecessary(webAsSystem);
						}
						else
						{
							SPReliabilityMonitorBase.WriteUsageTag(8915084u, "AccessRequest postback was conducted in not in a group", null, default(Guid), props);
						}
						if (RedirectToHostPageOnPostback)
						{
							AddRequestOrUpdateConv(webAsSystem, requestedListAsSystem, requestedListItemAsSystem, requestedType);
							SPUtility.Redirect(base.Request.RawUrl, SPRedirectFlags.Default, HttpContext.Current);
						}
					}
				}
				else if (Page.IsPostBack && RedirectToHostPageOnPostback)
				{
					AddRequestOrUpdateConv(webAsSystem, requestedListAsSystem, requestedListItemAsSystem, requestedType);
					SPUtility.Redirect(base.Request.RawUrl, SPRedirectFlags.Default, HttpContext.Current);
				}
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU23) && !Page.IsPostBack)
				{
					SPReliabilityMonitorBase.WriteStartTag(8271116u, "AccessRequest control was rendered", null, default(Guid), SPLogType.Engagement, props);
				}
				InitControls(webAsSystem, requestedListAsSystem, requestedListItemAsSystem, requestedType);
				txtareaMessage.Attributes.Add("title", txtareaMessage.Value);
				InitializeScriptAndStyleRegistration();
			}
			else
			{
				Visible = false;
			}
			SetTitle(requestedType, web, flag);
		});
	}

	private void SetTitle(SPObjectType requestedType, SPWeb curWeb, bool shouldAllow)
	{
		if (!ShowTitle)
		{
			return;
		}
		if (curWeb.DoesUserHavePermissions(SPBasePermissions.ViewFormPages))
		{
			SetPageTitleInTitleArea(shouldAllow, SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDeniedPage_SomeSiteAccess"), SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDeniedPage_SiteNotShared"));
			return;
		}
		switch (requestedType)
		{
		case SPObjectType.Item:
			SetPageTitleInTitleArea(shouldAllow, SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDeniedPage_ReqAccItem"), SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDeniedPage_ItemNotShared"));
			break;
		case SPObjectType.List:
			SetPageTitleInTitleArea(shouldAllow, SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDeniedPage_ReqAccList"), SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDeniedPage_ListNotShared"));
			break;
		default:
			SetPageTitleInTitleArea(shouldAllow, SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDeniedPage_ReqAccSite"), SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDeniedPage_SiteNotShared"));
			break;
		}
	}

	private Control FindControlOnPage(string id, ControlCollection collection)
	{
		Control control = null;
		foreach (Control item in collection)
		{
			control = ((!(item.ID == id)) ? FindControlOnPage(id, item.Controls) : item);
			if (control != null)
			{
				break;
			}
		}
		return control;
	}

	private void SetPageTitleInTitleArea(bool shouldAllow, string allowTitle, string disallowTitle)
	{
		if (!(FindControlOnPage("LiteralPageTitle", Page.Form.Controls) is Literal literal))
		{
			return;
		}
		if (shouldAllow)
		{
			literal.Text = allowTitle;
			return;
		}
		literal.Text = disallowTitle;
		if (Parent.FindControl("AccessRequestsDialogHr") is HtmlGenericControl htmlGenericControl)
		{
			htmlGenericControl.Visible = false;
		}
	}

	private void InitializeScriptAndStyleRegistration()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "g_defaultTextOnAccRqTxtBxId='{0}';", new object[1] { txtareaMessage.ClientID });
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AccessDeniedPageImprovements) && newRequest)
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "newReqText='{0}';", new object[1] { SPHttpUtility.EcmaScriptStringLiteralEncode(txtareaMessage.Value) });
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "g_defaultTextOnAccRqTxtBx='{0}';", new object[1] { SPHttpUtility.HtmlEncode(SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlTextAreaMsg3")) });
		}
		else
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "g_defaultTextOnAccRqTxtBx='{0}';", new object[1] { txtareaMessage.Value });
		}
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "g_accRqMsgBtnSubmit='{0}';", new object[1] { btnSendRequest3.ClientID.ToString() });
		SPPageContentManager.RegisterStartupScript(Page, typeof(SPRibbon), "clientIdsForAccessRequestsControl", stringBuilder.ToString());
		ScriptLink.RegisterOnDemand(Page, "accessrequestscontrol.js", localizable: false);
		CssRegistration.Register("accessRequestsControl.css");
	}

	private void InitControls(SPWeb webAsSystem, SPList listAsSystem, SPListItem itemAsSystem, SPObjectType requestType)
	{
		bool flag = false;
		SPWeb firstUniqueAncestorWeb = webAsSystem.FirstUniqueAncestorWeb;
		SPUser currentSPUser = GetCurrentSPUser(webAsSystem);
		if (currentSPUser != null)
		{
			SPList reqList = null;
			SPListItem reqItem = null;
			switch (requestType)
			{
			case SPObjectType.Item:
				reqList = listAsSystem;
				reqItem = itemAsSystem;
				break;
			case SPObjectType.List:
				reqList = listAsSystem;
				break;
			}
			SPListItem retItem = null;
			if (SPAccessRequestsUtility.TryGetExistingAccessRequest(firstUniqueAncestorWeb, webAsSystem, reqList, reqItem, currentSPUser.ID, currentSPUser.ID, string.Empty, isInvitation: false, out retItem))
			{
				SetRequestTextBasedOnStatus(retItem);
				CreateConversationView(webAsSystem, retItem);
			}
			else
			{
				SetNewRequestText();
			}
		}
		else
		{
			SetNewRequestText();
		}
	}

	private void SetRequestTextBasedOnStatus(SPListItem retItem)
	{
		int num = 0;
		try
		{
			num = (int)retItem[SPAccessRequestsUtility.FieldIds.Status];
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(292096u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "An error occured while reading status of the item." + ex.Message);
		}
		switch ((SPAccessRequestsUtility.StatusToInt)num)
		{
		case SPAccessRequestsUtility.StatusToInt.Pending:
			txtareaMessage.Value = SPHttpUtility.HtmlEncode(SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlTextAreaMsg1"));
			RequestTitle1.Text = SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlRequestTitle2");
			RequestTitle2.Text = SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlRequestTitle3");
			btnSendRequest3.Value = SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlRequestBtnTitle2");
			statusTextPanel.Visible = true;
			break;
		case SPAccessRequestsUtility.StatusToInt.Denied:
			txtareaMessage.Value = SPHttpUtility.HtmlEncode(SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlTextAreaMsg2"));
			RequestTitle1.Text = SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlRequestTitle1");
			RequestTitle2.Text = string.Empty;
			btnSendRequest3.Value = SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlRequestBtnTitle2");
			statusTextPanel.Visible = true;
			break;
		default:
			SetNewRequestText();
			break;
		}
	}

	private void CreateConversationView(SPWeb webAsSystem, SPListItem retItem)
	{
		try
		{
			bool visible = false;
			int num = (int)retItem[SPAccessRequestsUtility.FieldIds.Status];
			if (num != 1)
			{
				DataTable dataTable = new DataTable();
				dataTable.Locale = CultureInfo.CurrentUICulture;
				dataTable.Columns.Add("name", typeof(string));
				dataTable.Columns.Add("message", typeof(string));
				dataTable.Columns.Add("date", typeof(string));
				if (SPRequestParameterUtility.TryGetValue<bool>(base.Request, "showAll"))
				{
					visible = false;
					AddRequiredMessagesToConversationView(webAsSystem, retItem, dataTable, 50);
				}
				else
				{
					visible = AddRequiredMessagesToConversationView(webAsSystem, retItem, dataTable, 3);
				}
				repeaterConvTemplate.DataSource = dataTable;
				repeaterConvTemplate.DataBind();
			}
			showMoreConv.Visible = visible;
		}
		catch (SPException ex)
		{
			repeaterConvTemplate.Visible = false;
			ULS.SendTraceTag(292097u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "An error occured while reading conversation of the item." + ex.Message);
		}
	}

	private bool AddRequiredMessagesToConversationView(SPWeb webAsSystem, SPListItem reqItem, DataTable dtable, int maxToShow)
	{
		bool result = false;
		SPListItemVersionCollection versions = reqItem.Versions;
		foreach (SPListItemVersion item in versions)
		{
			if (dtable.Rows.Count > maxToShow)
			{
				break;
			}
			try
			{
				if (dtable.Rows.Count < maxToShow)
				{
					AddConversationFromItem(webAsSystem, dtable, item, reqItem);
					continue;
				}
				if (maxToShow == 3)
				{
					result = true;
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(292098u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, ex.Message);
			}
			break;
		}
		return result;
	}

	private void SetNewRequestText()
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AccessDeniedPageImprovements))
		{
			newRequest = true;
			txtareaMessage.Value = SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlTextAreaMsg4");
			btnSendRequest3.Value = SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlRequestBtnTitle3");
			btnSendRequest3.Disabled = false;
		}
		else
		{
			txtareaMessage.Value = SPHttpUtility.HtmlEncode(SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlTextAreaMsg3"));
			btnSendRequest3.Value = SPResource.GetString(CultureInfo.CurrentUICulture, "AccessReqControlRequestBtnTitle1");
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU25))
		{
			SPUser currentSPUser = GetCurrentSPUser(SPContext.Current.Web);
			if (currentSPUser != null && GroupId != Guid.Empty && groupAccessRequestPanel != null)
			{
				ULS.SendTraceTag(8915085u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Groups new access request page rendering");
				bool flag = false;
				if (groupJoinCheckBox != null && groupJoinPanel != null && SPGroupsUtility.GetMembershipStatus(currentSPUser.LoginName, GroupId, out var isMember, out var isOwner) && !isMember && !isOwner)
				{
					groupJoinCheckBox.Text = SPResource.GetString(CultureInfo.CurrentUICulture, "AccReqJoinGroupCheckBoxLabel");
					groupJoinPanel.Visible = true;
					flag = true;
				}
				if (groupProfileLinkText != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWebClientFlight0))
				{
					string mySiteHostUrl = MySiteUtility.GetMySiteHostUrl();
					if (!string.IsNullOrWhiteSpace(mySiteHostUrl))
					{
						string baseUrlPath = SPUrlUtility.CombineUrl(mySiteHostUrl, SPUtility.ContextLayoutsFolder);
						string strUrl = SPUrlUtility.CombineUrl(baseUrlPath, "me.aspx");
						strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "g", GroupId.ToString());
						string format = SPResource.GetString(CultureInfo.CurrentUICulture, "AccReqGroupProfilePageLink");
						string text = string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\">", new object[1] { SPHttpUtility.HtmlEncode(strUrl) });
						string text2 = "</a>";
						groupProfileLinkText.Text = string.Format(CultureInfo.InvariantCulture, format, new object[2] { text, text2 });
						groupProfileLinkText.Visible = true;
						flag = true;
					}
				}
				if (flag)
				{
					groupAccessRequestPanel.Visible = true;
				}
			}
		}
		showMoreConv.Visible = false;
		statusTextPanel.Visible = false;
	}

	private void AddConversationFromItem(SPWeb webAsSystem, DataTable dtable, SPListItemVersion vItem, SPListItem reqItem)
	{
		string valueToEncode = SPAccessRequestsUtility.FindAppropriateDisplayNameForMessage(vItem, reqItem, SPResource.GetString(CultureInfo.CurrentCulture, "AccessReqControlAdminName"));
		valueToEncode = SPHttpUtility.HtmlEncode(valueToEncode);
		if (vItem["Conversation"] != null && valueToEncode != null)
		{
			string text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting((string)vItem["Conversation"]);
			if (!string.IsNullOrWhiteSpace(text))
			{
				DateTime then = DateTime.SpecifyKind(vItem.Created, DateTimeKind.Utc);
				string relativeDateString = SPRelativeDateTime.GetRelativeDateString(webAsSystem, DateTime.UtcNow, then);
				dtable.Rows.Add(valueToEncode, text, relativeDateString);
			}
		}
	}

	private void AddRequestOrUpdateConv(SPWeb webAsSystem, SPList listAsSystem, SPListItem itemAsSystem, SPObjectType requestType)
	{
		bool allowUnsafeUpdates = webAsSystem.FirstUniqueAncestorWeb.AllowUnsafeUpdates;
		webAsSystem.FirstUniqueAncestorWeb.AllowUnsafeUpdates = true;
		SPAccessRequestList arl = new SPAccessRequestList(webAsSystem.FirstUniqueAncestorWeb, createIfAbsent: true);
		SPUser currentSPUser = GetCurrentSPUser(webAsSystem);
		if (currentSPUser != null)
		{
			switch (requestType)
			{
			case SPObjectType.Item:
				AddOrUpdate(webAsSystem, listAsSystem, itemAsSystem, arl, currentSPUser);
				break;
			case SPObjectType.List:
				AddOrUpdate(webAsSystem, listAsSystem, null, arl, currentSPUser);
				break;
			default:
				AddOrUpdate(webAsSystem, null, null, arl, currentSPUser);
				break;
			}
		}
		webAsSystem.FirstUniqueAncestorWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
	}

	private string GetMessageFromTextArea()
	{
		string result = string.Empty;
		try
		{
			result = txtareaMessage.Value;
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(292103u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "An exception occured while encoding the text area message." + ex.Message);
		}
		return result;
	}

	private SPUser GetCurrentSPUser(SPWeb webAsSystem)
	{
		SPUser sPUser = null;
		try
		{
			sPUser = SPContext.Current.Web.CurrentUser;
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(644578u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "An exception occured while adding an access request." + ex.Message);
		}
		if (sPUser == null && base.IsPostBack)
		{
			bool allowUnsafeUpdates = webAsSystem.AllowUnsafeUpdates;
			webAsSystem.AllowUnsafeUpdates = true;
			sPUser = SPMembersCanShareUtility.EnsureUser(webAsSystem);
			webAsSystem.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
		return sPUser;
	}

	private void AddOrUpdate(SPWeb webAsSystem, SPList listAsSystem, SPListItem itemAsSystem, SPAccessRequestList arl, SPUser spUsrReqBy)
	{
		string messageFromTextArea = GetMessageFromTextArea();
		try
		{
			if (spUsrReqBy != null)
			{
				ULS.SendTraceTag(3549337u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "AccessRequestsDialog::AddOrUpdate - Add or update an Access Request through request dialog start.");
				if (arl.AddPendingRequest(webAsSystem, listAsSystem, itemAsSystem, spUsrReqBy, messageFromTextArea, sendWelcomeEmail: false, null, null))
				{
					ULS.SendTraceTag(3549338u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "AccessRequestsDialog::AddOrUpdate - Add or update an Access Request through request dialog success.");
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(292105u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "An exception occured while adding or updating an access request." + ex.Message);
		}
	}

	private void TryAddToGroupIfNecessary(SPWeb webAsSystem)
	{
		if (groupJoinCheckBox == null || !groupJoinCheckBox.Checked)
		{
			return;
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("AccessRequestJoinGroup", TaggingUtilities.ReserveTag(8915086u), TaggingUtilities.ReserveTag(8915087u), TaggingUtilities.ReserveTag(8915088u));
		try
		{
			SPUser currentSPUser = GetCurrentSPUser(webAsSystem);
			if (currentSPUser != null)
			{
				if (SPGroupsUtility.GetMembershipStatus(currentSPUser.LoginName, GroupId, out var isMember, out var isOwner))
				{
					SPGroupsUtility.AddToGroupResult addToGroupResult = SPGroupsUtility.AddToGroupResult.FAILURE;
					if (!isMember && !isOwner)
					{
						addToGroupResult = SPGroupsUtility.TryAddToGroup(currentSPUser.LoginName, GroupId);
					}
					if (!isMember && !isOwner)
					{
						switch (addToGroupResult)
						{
						case SPGroupsUtility.AddToGroupResult.ALREADY_MEMBER:
							break;
						case SPGroupsUtility.AddToGroupResult.SUCCESS:
							sPReliabilityMonitor.Success();
							return;
						default:
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915090u), "AccessRequestJoinGroup:TryAddToGroup failed");
							return;
						}
					}
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8915089u), "AccessRequestJoinGroup:Already member");
				}
				else
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915091u), "AccessRequestJoinGroup:Couldn't retrieve membership status");
				}
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915092u), "AccessRequestJoinGroup:Current user null");
			}
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915093u), ex);
		}
	}
}
