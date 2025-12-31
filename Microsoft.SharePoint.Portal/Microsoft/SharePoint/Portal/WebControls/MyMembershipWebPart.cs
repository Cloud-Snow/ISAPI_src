using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MyMembershipWebPart : Microsoft.SharePoint.WebPartPages.WebPart, IPostBackEventHandler
{
	private const string strLeaveSuccessNotificationJSKey = "__LeaveSuccessNotificationJS_";

	private bool m_hideWebPart;

	private SPListItem m_memberItem;

	private SPList m_membersList;

	private HtmlGenericControl m_leaveContainer;

	private SPWeb m_web;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		m_hideWebPart = true;
		try
		{
			m_web = SPContext.Current.Web;
			if (CommunityUtils.IsCommunitySiteFeatureActivated(m_web))
			{
				EventChangeRecord record = new EventChangeRecord(m_web);
				SPListItem membersListItemForUser = CommunityUtils.GetMembersListItemForUser(record, m_web.CurrentUser);
				if (membersListItemForUser != null && CommunityUtils.IsMemberActive(membersListItemForUser))
				{
					m_memberItem = membersListItemForUser;
					m_membersList = membersListItemForUser.ParentList;
					m_hideWebPart = false;
				}
			}
		}
		catch (ArgumentException)
		{
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		CssRegistration.Register(CommunitiesConstants.CommunitiesCssFile);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		CommunityUtils.SetWebPartVisibility(m_hideWebPart, this);
		if (m_hideWebPart || !CommunityUtils.IsCommunitySiteFeatureActivated(m_web))
		{
			return;
		}
		Controls.Clear();
		if (m_memberItem != null && m_membersList != null)
		{
			SPView viewByBaseViewID = CommunityUtils.GetViewByBaseViewID(m_membersList, "5");
			XsltListViewWebPart xsltListViewWebPart = (XsltListViewWebPart)SPWebPartManager.CreateWebPartFromList(m_membersList);
			xsltListViewWebPart.ID = "idMyMembershipWebPart";
			xsltListViewWebPart.XmlDefinition = viewByBaseViewID.HtmlSchemaXml;
			xsltListViewWebPart.ViewGuid = viewByBaseViewID.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture);
			xsltListViewWebPart.ListDisplayName = m_membersList.Title;
			xsltListViewWebPart.ListUrl = SPUrlUtility.CombineUrl(m_membersList.ParentWeb.ServerRelativeUrl, m_membersList.RootFolder.Url);
			xsltListViewWebPart.ChromeType = PartChromeType.None;
			if (m_web.CurrentUser != null)
			{
				xsltListViewWebPart.ParameterValues.Set("UserID", m_web.CurrentUser.ID.ToString(CultureInfo.InvariantCulture));
			}
			xsltListViewWebPart.DisableColumnFiltering = true;
			xsltListViewWebPart.DisableViewSelectorMenu = true;
			xsltListViewWebPart.InplaceSearchEnabled = false;
			Controls.Add(xsltListViewWebPart);
			string scriptLiteralToEncode = string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Communities_Leave_Warning), new object[1] { m_web.Title });
			scriptLiteralToEncode = SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode);
			string text = "if (!confirm('" + scriptLiteralToEncode + "')) return false; __doPostBack('" + UniqueID + "','LeaveCommand')";
			m_leaveContainer = new HtmlGenericControl("div");
			m_leaveContainer.ID = "LeaveContainer";
			m_leaveContainer.Attributes["class"] = "ms-metadata ms-comm-joinButtonContainer";
			string text2 = "<a id=\"LeaveButton\" class=\"ms-secondaryCommandLink\"\r\n                                        onclick=\"" + text + "\">";
			m_leaveContainer.InnerHtml = string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Communities_Leave_Text), new object[2] { text2, "</a>" });
			Controls.Add(m_leaveContainer);
		}
	}

	protected override void RenderWebPart(HtmlTextWriter output)
	{
		if (!CommunityUtils.IsCommunitySiteFeatureActivated(m_web))
		{
			output.RenderBeginTag(HtmlTextWriterTag.Div);
			output.WriteEncodedText(StringResourceManager.GetString(LocStringId.Communities_Webpart_Message));
			output.RenderEndTag();
			return;
		}
		RenderCustomizedValues(output);
		output.AddAttribute("class", "ms-webpart-titleText");
		output.RenderBeginTag("div");
		output.WriteEncodedText(SPUtility.GetLocalizedString("$Resources:spscore,MyMembership_WebPart_Title", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		output.RenderEndTag();
		base.RenderWebPart(output);
	}

	private static string _GenerateLeaveSuccessNotificationJS()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		string valueToEncode = StringResourceManager.GetString(LocStringId.Communities_Leave_Notification);
		stringBuilder.Append("\r\n                    function ShowCommunityNotification()\r\n                    {\r\n                        SP.UI.Notify.addNotification('" + SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.HtmlEncode(valueToEncode)) + "', false);\r\n                    }\r\n                    function CommunityDelayUntilCoreLoaded()\r\n                    {\r\n                        ExecuteOrDelayUntilScriptLoaded(ShowCommunityNotification, \"core.js\");\r\n                    }\r\n                    _spBodyOnLoadFunctionNames.push('CommunityDelayUntilCoreLoaded');\r\n            ");
		return stringBuilder.ToString();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == "LeaveCommand")
		{
			OnLeaveButtonClicked();
		}
	}

	private void OnLeaveButtonClicked()
	{
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "PageSecurityValidationFailed"));
		}
		CommunityUtils.MarkUserAsInactiveInMembersList(m_web, m_web.CurrentUser);
		CommunityUtils.SetWebPartVisibility(hideWebPart: true, this);
		SPPageContentManager.RegisterClientScriptBlock(this, GetType(), "__LeaveSuccessNotificationJS_", _GenerateLeaveSuccessNotificationJS());
	}

	private void RenderCustomizedValues(HtmlTextWriter output)
	{
		checked
		{
			if (SPContext.Current != null && SPContext.Current.Web != null && m_membersList != null)
			{
				Hashtable properties = m_membersList.RootFolder.Properties;
				bool result = true;
				bool result2 = true;
				int level = CommunitiesConstants.PeopleReputation_Level1;
				int level2 = CommunitiesConstants.PeopleReputation_Level2;
				int level3 = CommunitiesConstants.PeopleReputation_Level3;
				int level4 = CommunitiesConstants.PeopleReputation_Level4;
				int level5 = CommunitiesConstants.PeopleReputation_Level5;
				string scriptLiteralToEncode = SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level1Text", null, (uint)CultureInfo.CurrentUICulture.LCID);
				string scriptLiteralToEncode2 = SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level2Text", null, (uint)CultureInfo.CurrentUICulture.LCID);
				string scriptLiteralToEncode3 = SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level3Text", null, (uint)CultureInfo.CurrentUICulture.LCID);
				string scriptLiteralToEncode4 = SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level4Text", null, (uint)CultureInfo.CurrentUICulture.LCID);
				string scriptLiteralToEncode5 = SPUtility.GetLocalizedString("$Resources:spscore,PeopleReputation_Level5Text", null, (uint)CultureInfo.CurrentUICulture.LCID);
				if (properties.ContainsKey(CommunitiesConstants.displayAchievementAsImage) && !bool.TryParse(properties[CommunitiesConstants.displayAchievementAsImage].ToString(), out result))
				{
					ULS.SendTraceTag(2195910u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Missing or invalid custom property: {0}", CommunitiesConstants.displayAchievementAsImage);
				}
				if (properties.ContainsKey(CommunitiesConstants.achievementPointsEnabled) && !bool.TryParse(properties[CommunitiesConstants.achievementPointsEnabled].ToString(), out result2))
				{
					ULS.SendTraceTag(2404508u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Missing or invalid custom property: {0}", CommunitiesConstants.achievementPointsEnabled);
				}
				ParseLevelThresholds(properties, ref level, ref level2, ref level3, ref level4, ref level5);
				if (properties.ContainsKey(CommunitiesConstants.level1Text) && properties[CommunitiesConstants.level1Text] != null)
				{
					scriptLiteralToEncode = properties[CommunitiesConstants.level1Text].ToString();
				}
				if (properties.ContainsKey(CommunitiesConstants.level2Text) && properties[CommunitiesConstants.level2Text] != null)
				{
					scriptLiteralToEncode2 = properties[CommunitiesConstants.level2Text].ToString();
				}
				if (properties.ContainsKey(CommunitiesConstants.level3Text) && properties[CommunitiesConstants.level3Text] != null)
				{
					scriptLiteralToEncode3 = properties[CommunitiesConstants.level3Text].ToString();
				}
				if (properties.ContainsKey(CommunitiesConstants.level4Text) && properties[CommunitiesConstants.level4Text] != null)
				{
					scriptLiteralToEncode4 = properties[CommunitiesConstants.level4Text].ToString();
				}
				if (properties.ContainsKey(CommunitiesConstants.level5Text) && properties[CommunitiesConstants.level5Text] != null)
				{
					scriptLiteralToEncode5 = properties[CommunitiesConstants.level5Text].ToString();
				}
				string text = "var g_ListReputationProperties = {";
				text += $"{CommunitiesConstants.displayAchievementAsImage}:\"{result.ToString()}\",{CommunitiesConstants.levelThresholds}:\"{level.ToString(CultureInfo.InvariantCulture)};{level2.ToString(CultureInfo.InvariantCulture)};{level3.ToString(CultureInfo.InvariantCulture)};{level4.ToString(CultureInfo.InvariantCulture)};{level5.ToString(CultureInfo.InvariantCulture)}\",{CommunitiesConstants.level1Text}:\"{SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode)}\",{CommunitiesConstants.level2Text}:\"{SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode2)}\",{CommunitiesConstants.level3Text}:\"{SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode3)}\",{CommunitiesConstants.level4Text}:\"{SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode4)}\",{CommunitiesConstants.level5Text}:\"{SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode5)}\",{CommunitiesConstants.achievementPointsEnabled}:\"{result2.ToString(CultureInfo.InvariantCulture)}\"";
				text += "};";
				SPPageContentManager.RegisterClientScriptBlock(this, GetType(), "", text);
			}
		}
	}

	private static void ParseLevelThresholds(Hashtable properties, ref int level1, ref int level2, ref int level3, ref int level4, ref int level5)
	{
		if (!properties.ContainsKey(CommunitiesConstants.levelThresholds) || properties[CommunitiesConstants.levelThresholds] == null)
		{
			return;
		}
		string[] array = properties[CommunitiesConstants.levelThresholds].ToString().Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
		if (array != null && array.Length == 5)
		{
			if (!int.TryParse(array[0], out level1))
			{
				ULS.SendTraceTag(2195911u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Missing or invalid threshold for level 1: {0}", array[0]);
			}
			if (!int.TryParse(array[1], out level2))
			{
				ULS.SendTraceTag(2195912u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Missing or invalid threshold for level 2: {0}", array[1]);
			}
			if (!int.TryParse(array[2], out level3))
			{
				ULS.SendTraceTag(2195913u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Missing or invalid threshold for level 3: {0}", array[2]);
			}
			if (!int.TryParse(array[3], out level4))
			{
				ULS.SendTraceTag(2195914u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Missing or invalid threshold for level 4: {0}", array[3]);
			}
			if (!int.TryParse(array[4], out level5))
			{
				ULS.SendTraceTag(2195915u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Missing or invalid threshold for level 5: {0}", array[4]);
			}
		}
		else
		{
			ULS.SendTraceTag(2195916u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Missing or invalid custom property: {0}", CommunitiesConstants.levelThresholds);
		}
	}
}
