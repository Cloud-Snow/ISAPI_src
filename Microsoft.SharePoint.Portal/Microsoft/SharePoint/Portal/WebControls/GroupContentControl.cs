using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory.SharePoint.Utils;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(ChildrenAsProperties = false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class GroupContentControl : WebControl
{
	[Bindable(true)]
	[Category("Appearance")]
	[DefaultValue("")]
	public string Behavior { get; set; }

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public GroupContentControl()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ScriptLink.RegisterOnDemand(Page, "group.js", localizable: false);
		CssRegistration.Register(this, "QCB.css", enableTheming: false, null);
		CssRegistration.Register("group.css");
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		SPReliabilityMonitorBase.WriteStartTag(7616199u, "GroupContentControl - Start");
		if (string.Equals(Behavior, "GroupHeader", StringComparison.OrdinalIgnoreCase))
		{
			bool flag = SPRequestParameterUtility.TryGetValue<bool>(Page.Request, "NoRedirect");
			bool flag2 = SPRequestParameterUtility.HasParameter(Page.Request, "sharingDialogForListItemId");
			bool flag3 = SPUtility.IsSearchRequest(Page.Request);
			if (!flag && !flag2 && !flag3 && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GroupsDocLibInSites))
			{
				string text = UrlUtility.EnsureNoTrailingSlash(SPAlternateUrl.ContextUri.AbsolutePath);
				if (text.EndsWith("userDisp.aspx", StringComparison.OrdinalIgnoreCase))
				{
					string userSettingsUrl = GroupsUtility.GetUserSettingsUrl(SPAlternateUrl.ContextUri.Query);
					ULS.SendTraceTag(7976321u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupContentControl - Redirecting to user settings page: ", userSettingsUrl);
					SPReliabilityMonitorBase.WriteFailureTag(8192986u, "GroupsDocuments page - Redirecting to user settings page.");
					SPUtility.Redirect(userSettingsUrl, SPRedirectFlags.Static, Context);
				}
				else if (GroupsUtility.ShouldRedirectToGroupDocuments(text))
				{
					string groupDocumentsFullUrl = GroupsUtility.GetGroupDocumentsFullUrl();
					ULS.SendTraceTag(7685064u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupContentControl - Redirecting to Group Documents page: ", groupDocumentsFullUrl);
					SPReliabilityMonitorBase.WriteFailureTag(7685065u, "GroupContentControl - Redirecting to Group Documents page.");
					if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GroupAppRouter))
					{
						ULS.SendTraceTag(8431650u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "Group Home page - Redirecting to Group.aspx page: ", groupDocumentsFullUrl);
						SPReliabilityMonitorBase.WriteFailureTag(8431651u, "Group Home page - Redirecting to Group.aspx page for Files route.");
					}
					else
					{
						ULS.SendTraceTag(8431680u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupsDocuments page - Redirecting to groupsdocuments.aspx page: ", groupDocumentsFullUrl);
						SPReliabilityMonitorBase.WriteFailureTag(8192987u, "GroupsDocuments page - Redirecting to groupsdocuments.aspx page.");
					}
					SPUtility.Redirect(groupDocumentsFullUrl, SPRedirectFlags.Static, Context);
				}
			}
		}
		base.OnLoad(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
		if (SPUtility.IsSearchRequest(Page.Request))
		{
			ULS.SendTraceTag(7685066u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupContentControl - search crawler request. Aborting.", SPAlternateUrl.ContextUri.AbsolutePath);
			SPReliabilityMonitorBase.WriteFailureTag(7685067u, "GroupContentControl - search crawler request. Aborting.");
			return;
		}
		SPWeb sPWeb = null;
		if (SPContext.Current.HasRemoteContext)
		{
			SPContext remoteContext = SPContext.Current.GetRemoteContext();
			sPWeb = remoteContext.Web;
		}
		else
		{
			sPWeb = SPContext.Current.Web;
		}
		if (sPWeb == null)
		{
			ULS.SendTraceTag(7616200u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupContentControl - Web is null. Group url: ", SPAlternateUrl.ContextUri.AbsolutePath);
			SPReliabilityMonitorBase.WriteFailureTag(7616201u, "GroupContentControl - Web is null.");
			return;
		}
		string groupId = string.Empty;
		if (sPWeb.AllProperties.ContainsKey("GroupId"))
		{
			groupId = sPWeb.AllProperties["GroupId"].ToString();
		}
		else
		{
			ULS.SendTraceTag(7399236u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupContentControl - Group ID is not in web property bag and cannot be retrieved from federated directory. Group url: ", SPAlternateUrl.ContextUri.AbsolutePath);
			SPReliabilityMonitorBase.WriteFailureTag(7399237u, "GroupContentControl - Group ID is not in web property bag and cannot be retrieved from federated directory.");
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU27))
		{
			GroupsUtility.EnsureGroupHasCorrectFeaturesAndPermissions(sPWeb);
		}
		string text = OutputGroupContextScript(sPWeb, groupId);
		if (Behavior == "CreateGroup" || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OneJSGroupHeader))
		{
			writer.Write("<div id=\"{0}\" class=\"{1} {2}\"></div>", HttpEncodingUtility.HtmlAttributeEncode("groupHeaderControl"), HttpEncodingUtility.HtmlAttributeEncode("ms-groupheader"), HttpEncodingUtility.HtmlAttributeEncode("ms-dialogHidden"));
			string text2 = "function RenderGroupHeader() {\r\n                    EnsureScript(\r\n                        'group.js',\r\n                        typeof(SP.UI.Group),\r\n                        function() {\r\n                            SP.UI.Group.GroupContentControl.render('" + SPHttpUtility.EcmaScriptStringLiteralEncode(Behavior) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode("groupHeaderControl") + "', ['" + text + "']);\r\n                        }\r\n                    );}";
			string text3 = "\r\n                    if (typeof(_spBodyOnLoadCalled) == 'undefined' || _spBodyOnLoadCalled)\r\n                    {\r\n                        window.setTimeout(RenderGroupHeader, 0);\r\n                    }\r\n                    else\r\n                    {\r\n                        _spBodyOnLoadFunctionNames.push('RenderGroupHeader');\r\n                    }";
			string key = "SP.UI.Group.GroupContentControl" + ClientID;
			if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, typeof(GroupContentControl), key))
			{
				SPPageContentManager.RegisterStartupScript(Page, typeof(GroupContentControl), key, text2 + text3);
			}
		}
		SPReliabilityMonitorBase.WriteSuccessTag(7616202u, "GroupContentControl - Success");
	}

	private static void AppendJSONKeyValuePair(StringBuilder sb, string key, string value)
	{
		sb.AppendFormat("\"{0}\":\"{1}\",", key, SPHttpUtility.EcmaScriptStringLiteralEncode(value));
	}

	private static void AppendJSONKeyValuePair(StringBuilder sb, string key, bool value)
	{
		sb.AppendFormat("\"{0}\":{1},", key, SPHttpUtility.EcmaScriptStringLiteralEncode(value.ToString(CultureInfo.InvariantCulture).ToLowerInvariant()));
	}

	private string OutputGroupContextScript(SPWeb web, string groupId)
	{
		string key = "unifiedgroup-" + groupId;
		string text = HttpContext.Current.Items[key] as string;
		if (text == null)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("var ");
			stringBuilder.Append("groupContextData");
			stringBuilder.Append(" = ");
			stringBuilder.Append("{ ");
			stringBuilder.Append("\"Group\": {");
			if (Behavior == "ResolveGroupSite")
			{
				AppendJSONKeyValuePair(stringBuilder, "SiteUrlPrefix", Microsoft.Office.Server.Directory.SharePoint.Utils.CommonGroupsUtils.GetSharePointSiteLocation(web.Site.SiteSubscription, web.Site, string.Empty));
			}
			else if (Behavior == "CreateGroup")
			{
				AppendJSONKeyValuePair(stringBuilder, "IsPrivateGroupsEnabled", SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PrivateGroups) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.FederatedDirectoryClaimProvider));
			}
			else
			{
				AppendJSONKeyValuePair(stringBuilder, "Id", groupId);
				AppendJSONKeyValuePair(stringBuilder, "DisplayName", web.Title);
				AppendJSONKeyValuePair(stringBuilder, "IsShareByEmailGuestUser", web.CurrentUser.IsShareByEmailGuestUser);
			}
			stringBuilder.Append(" }");
			stringBuilder.Append("};");
			string key2 = "GroupContextScript" + text;
			if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, typeof(GroupContentControl), key2))
			{
				SPPageContentManager.RegisterStartupScript(Page, typeof(GroupContentControl), key2, stringBuilder.ToString());
			}
			HttpContext.Current.Items[key] = text;
		}
		return text;
	}
}
