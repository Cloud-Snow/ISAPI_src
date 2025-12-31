using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory;
using Microsoft.Office.Server.Directory.SharePoint;
using Microsoft.Office.Server.Directory.SharePoint.Provider;
using Microsoft.Office.Server.Directory.SharePoint.Utils;
using Microsoft.Office.Server.Directory.SharePointInterface;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class GroupStatus : UnsecuredLayoutsPageBase
{
	internal const string GroupIdQueryStringParam = "Id";

	internal const string GroupAliasQueryStringParam = "Alias";

	internal const string TargetTypeQueryStringParam = "Target";

	internal const string TargetTypeMailbox = "CONVERSATIONS";

	internal const string TargetTypeCalendar = "CALENDAR";

	internal const string TargetTypeDocuments = "DOCUMENTS";

	internal const string TargetTypeSite = "SITE";

	internal const string TargetTypePeople = "MEMBERS";

	internal const string TargetTypeDetails = "DETAILS";

	internal const string TargetTypeNotebook = "NOTEBOOK";

	internal const string TargetTypeHome = "HOME";

	internal const string TargetTypeProfile = "PROFILE";

	protected GroupContentControl ResolveGroupSite;

	protected Panel GroupStatusPageTitlePanel;

	protected Panel GroupStatusPageMessage;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		SetDocModeToEdge();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		Guid guid = SPRequestParameterUtility.TryGetValue<Guid>(Page.Request, "Id");
		string text = SPRequestParameterUtility.TryGetValue<string>(Page.Request, "Alias");
		string targetType = SPRequestParameterUtility.TryGetValue<string>(Page.Request, "Target");
		targetType = EnsureTargetType(targetType);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GroupStatusPage", TaggingUtilities.ReserveTag(5284693u), TaggingUtilities.ReserveTag(5284694u), TaggingUtilities.ReserveTag(5284695u));
		try
		{
			if (guid == Guid.Empty && text == string.Empty)
			{
				ULS.SendTraceTag(4986203u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "GroupStatusPage: Group query string invalid.");
				throw new SPException(StringResourceManager.GetString(LocStringId.UnifiedGroups_Error_InvalidGroupId));
			}
			string text2 = null;
			bool flag = true;
			Microsoft.Office.Server.Directory.DirectorySession session = new Microsoft.Office.Server.Directory.DirectorySession();
			GroupRequestSchema groupRequestSchema = new GroupRequestSchema();
			SetupRequestSchema(targetType, groupRequestSchema);
			Microsoft.Office.Server.Directory.Group obj = TryGetGroup(guid, text, session, groupRequestSchema);
			switch (targetType)
			{
			case "CONVERSATIONS":
				text2 = obj.InboxUrl;
				break;
			case "CALENDAR":
				text2 = obj.CalendarUrl;
				break;
			case "MEMBERS":
				text2 = obj.PeopleUrl;
				break;
			case "SITE":
			case "DETAILS":
			case "DOCUMENTS":
				if (ShouldRedirectToGroupSite(obj))
				{
					text2 = GetDocumentsRedirectUrlFromGroup(text2, obj);
				}
				flag = !string.IsNullOrEmpty(text2);
				break;
			case "PROFILE":
			case "HOME":
				text2 = GetProfileRedirectUrlFromGroup(obj);
				flag = !string.IsNullOrEmpty(text2);
				break;
			case "NOTEBOOK":
				if (ShouldRedirectToGroupSite(obj))
				{
					text2 = EnsureNotebookRedirectUrl(text2, obj);
				}
				flag = !string.IsNullOrEmpty(text2);
				break;
			}
			if (flag)
			{
				if (groupRequestSchema.Resources.Contains("DocumentsUrl") && string.IsNullOrEmpty(obj.DocumentsUrl))
				{
					try
					{
						ProvisionGroupSite(obj);
					}
					catch (Exception ex)
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7096513u), ex);
					}
				}
				RedirectToSite(text2);
			}
			else
			{
				HandleNoRedirect(obj, sPReliabilityMonitor, targetType);
			}
		}
		catch (ThreadAbortException)
		{
			sPReliabilityMonitor.Success();
			throw;
		}
		catch (Exception ex3)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex3);
			throw;
		}
	}

	private static Microsoft.Office.Server.Directory.Group TryGetGroup(Guid groupId, string groupAlias, Microsoft.Office.Server.Directory.DirectorySession session, GroupRequestSchema requestSchema)
	{
		Microsoft.Office.Server.Directory.Group obj = null;
		string empty = string.Empty;
		if (groupId != Guid.Empty)
		{
			obj = session.GetGroup(groupId, requestSchema);
			empty = $"GroupStatusPage: Failed to get directory group object with group id: {groupId}.";
		}
		else
		{
			List<KeyValuePair<string, object>> list = new List<KeyValuePair<string, object>>();
			list.Add(new KeyValuePair<string, object>(DirectoryObject.BuiltInSchema.Properties.Alias, groupAlias));
			IEnumerable<Microsoft.Office.Server.Directory.Group> groups = session.GetGroups(list, MatchOption.Exact, requestSchema);
			if (groups == null)
			{
				ULS.SendTraceTag(6423895u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "GroupStatusPage: Failed to get directory group object with alias: {0}.", groupAlias);
				throw new SPException(StringResourceManager.GetString(LocStringId.UnifiedGroups_Error_GroupNotFound));
			}
			obj = groups.FirstOrDefault();
			empty = $"GroupStatusPage: Group was not found for alias: {groupAlias}.";
		}
		if (obj == null)
		{
			ULS.SendTraceTag(4986204u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, empty);
			throw new SPException(StringResourceManager.GetString(LocStringId.UnifiedGroups_Error_GroupNotFound));
		}
		return obj;
	}

	private static void SetupRequestSchema(string targetType, GroupRequestSchema requestSchema)
	{
		switch (targetType)
		{
		case "CONVERSATIONS":
			requestSchema.Resources.Add("InboxUrl");
			break;
		case "CALENDAR":
			requestSchema.Resources.Add("CalendarUrl");
			break;
		case "MEMBERS":
			requestSchema.Resources.Add("PeopleUrl");
			break;
		case "DOCUMENTS":
			requestSchema.Resources.Add("SiteUrl");
			requestSchema.Resources.Add("DocumentsUrl");
			break;
		case "SITE":
		case "DETAILS":
		case "NOTEBOOK":
		case "PROFILE":
		case "HOME":
			requestSchema.Resources.Add("SiteUrl");
			break;
		}
	}

	private static string EnsureTargetType(string targetType)
	{
		targetType = ((!string.IsNullOrEmpty(targetType)) ? targetType.ToUpperInvariant() : "SITE");
		return targetType;
	}

	private string EnsureNotebookRedirectUrl(string redirectUrl, Microsoft.Office.Server.Directory.Group group)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GroupNotebookRedirection", TaggingUtilities.ReserveTag(6632096u), TaggingUtilities.ReserveTag(6632097u), TaggingUtilities.ReserveTag(6632098u));
		redirectUrl = GroupSiteManager.GetNotebookUrl(group);
		if (string.IsNullOrEmpty(redirectUrl))
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6632128u), "Group Notebook URL is empty");
			return null;
		}
		sPReliabilityMonitor.Success();
		return redirectUrl;
	}

	private static string GetDocumentsRedirectUrlFromGroup(string redirectUrl, Microsoft.Office.Server.Directory.Group group)
	{
		redirectUrl = ((!string.IsNullOrEmpty(group.DocumentsUrl)) ? group.DocumentsUrl : (string.IsNullOrEmpty(group.SiteUrl) ? null : Microsoft.Office.Server.Directory.SharePoint.Utils.CommonGroupsUtils.GetDocumentsUrl(group.SiteUrl)));
		return redirectUrl;
	}

	private static string GetProfileRedirectUrlFromGroup(Microsoft.Office.Server.Directory.Group group)
	{
		string arg = SPRequestParameterUtility.TryGetValue<string>(HttpContext.Current.Request, "Id");
		string additionalNodes = string.Format("_layouts/15/Group.aspx?{0}={1}", "Id", arg);
		string baseUrlPath = (ShouldRedirectToGroupSite(group) ? group.SiteUrl : SPContext.Current.Web.Url);
		return SPUrlUtility.CombineUrl(baseUrlPath, additionalNodes);
	}

	private void RedirectToSite(string redirectUrl)
	{
		if (!string.IsNullOrEmpty(redirectUrl))
		{
			SPUtility.Redirect(redirectUrl, SPRedirectFlags.Static, Context);
			return;
		}
		ULS.SendTraceTag(4986209u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "GroupStatusPage: redirect URL is null or empty.");
		throw new SPException(StringResourceManager.GetString(LocStringId.UnifiedGroups_Error_InvalidTargetUrl));
	}

	private static bool ShouldRedirectToGroupSite(Microsoft.Office.Server.Directory.Group group)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("GroupID", group.Id);
		Dictionary<string, object> properties = dictionary;
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GroupStatusPageRedirection", TaggingUtilities.ReserveTag(6361673u), TaggingUtilities.ReserveTag(6361674u), TaggingUtilities.ReserveTag(6361675u), SPLogType.Diagnostic, properties))
		{
			try
			{
				if (string.IsNullOrEmpty(group.SiteUrl))
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6361676u), "Urls are empty", properties);
					return false;
				}
				using SPSite sPSite = new SPSite(group.SiteUrl);
				if (sPSite == null)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6361677u), "Group site doesn't exist", properties);
					return false;
				}
				if (!sPSite.RootWeb.Exists)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6361678u), "Group site doesn't have a root web", properties);
					return false;
				}
				SPReliabilityMonitor groupIdMonitor = new SPReliabilityMonitor("GroupStatusPage CheckGroupId", TaggingUtilities.ReserveTag(7963106u), TaggingUtilities.ReserveTag(7963107u), TaggingUtilities.ReserveTag(7963136u), SPLogType.Diagnostic, properties);
				try
				{
					if (sPSite.RootWeb.AllProperties["GroupId"] == null)
					{
						UnifiedGroupData groupData = new UnifiedGroupData
						{
							Id = group.Id,
							Alias = (group.GetProperty(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.Alias).IsInitialized ? group.Alias : string.Empty),
							DisplayName = (group.GetProperty(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.DisplayName).IsInitialized ? group.DisplayName : string.Empty),
							Description = (group.GetProperty(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.Description).IsInitialized ? group.Description : string.Empty),
							IsPublic = (!group.GetProperty(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.IsPublic).IsInitialized || group.IsPublic)
						};
						CommonUtilities.RunWithElevatedSiteAndWebEx(sPSite, sPSite.RootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedGroupSite, SPWeb elevatedWeb, bool refreshSite)
						{
							try
							{
								UnifiedGroupResourceManager.SetupGroupSite(elevatedGroupSite, groupData, null);
							}
							catch (Exception ex2)
							{
								groupIdMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7963138u), ex2);
							}
						});
						groupIdMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7963137u), "Group site is missing GroupId property", properties);
					}
					else
					{
						groupIdMonitor.Success();
					}
				}
				finally
				{
					if (groupIdMonitor != null)
					{
						((IDisposable)groupIdMonitor).Dispose();
					}
				}
			}
			catch (Exception ex)
			{
				string message = $"GroupStatusPage: exception {ex.Message} when trying to figure out if we should redirect to site page at {ex.StackTrace} .";
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6361681u), message, properties);
				return false;
			}
			sPReliabilityMonitor.Success(properties);
		}
		return true;
	}

	private static string GetRedirectUrlFromGroup(string targetType, Microsoft.Office.Server.Directory.Group group)
	{
		string text = group.SiteUrl;
		if (targetType == "DETAILS")
		{
			text = SPUrlUtility.CombineUrl(SPUrlUtility.CombineUrl(text, SPUtility.ContextLayoutsFolder), "/groupdetails.aspx");
		}
		return text;
	}

	private void HandleNoRedirect(Microsoft.Office.Server.Directory.Group group, SPReliabilityMonitor monitor, string targetType)
	{
		IResource resource = group.GetResource("SiteUrl");
		Resource resource2 = resource as Resource;
		ShowError(group, resource2, targetType);
		if (resource.IsInitialized && resource2 != null)
		{
			if (resource2.State == ResourceState.Failure)
			{
				HandleSiteFailureState(group, monitor, resource2);
			}
			else
			{
				string message = $"Expected failure when site has not yet been provisioned with state: {resource2.State}, triggering re-provision on group {group.Id}";
				monitor.ExpectedFailure(TaggingUtilities.ReserveTag(5284697u), message);
			}
			SPWebApplication context = SPWebApplication.Context;
			SPSiteSubscription siteSubscription = SPContext.Current.SiteSubscription;
			int compatibilityLevel = 15;
			bool flag = siteSubscription == null || SPTenantAdmin.GetEffectiveCompatibilityRange(context, siteSubscription).IsValid(compatibilityLevel);
			if (resource2.ErrorCode != 1000 && (resource2.ErrorCode != 2000 || flag))
			{
				ProvisionGroupSite(group, resource2);
			}
		}
		else
		{
			ProvisionGroupSite(group, resource2);
		}
	}

	private static void ProvisionGroupSite(Microsoft.Office.Server.Directory.Group group, Resource site)
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GroupStatusOnDemand))
		{
			return;
		}
		if (site == null)
		{
			ULS.SendTraceTag(6329493u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GroupStatusPage: site resource for group {0} is not available.", group.Id);
			return;
		}
		bool allowUnsafeUpdates = SPContext.Current.Web.AllowUnsafeUpdates;
		SPContext.Current.Web.AllowUnsafeUpdates = true;
		try
		{
			site.Provision();
			group.Commit();
		}
		catch (ResourceConflictException ex)
		{
			ULS.SendExceptionTag(7201247u, ULSCat.msoulscat_SPS_UserProfiles, ex, "ResourceConflictException -- group is probably already provisioning");
		}
		catch (SharePointDirectoryUpdateConcurrencyException ex2)
		{
			ULS.SendExceptionTag(7963139u, ULSCat.msoulscat_SPS_UserProfiles, ex2, "SharePointDirectoryUpdateConcurrencyException -- group is probably already provisioning");
		}
		finally
		{
			SPContext.Current.Web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	private static void ProvisionGroupSite(Microsoft.Office.Server.Directory.Group group)
	{
		IResource resource = group.GetResource("SiteUrl");
		Resource site = resource as Resource;
		ProvisionGroupSite(group, site);
	}

	private void HandleSiteFailureState(Microsoft.Office.Server.Directory.Group group, SPReliabilityMonitor monitor, Resource site)
	{
		ULS.SendTraceTag(4986205u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GroupStatusPage: group site for group with id {0} is in failure state {1}.", group.Id, site.ErrorMessage);
		if (site.ErrorCode == 1000)
		{
			HandleSiteUrlConflict(group, monitor);
			return;
		}
		if (site.ErrorCode == 2000)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(6902940u), "Expected failure: 14-only mode");
			return;
		}
		ULS.SendTraceTag(4986208u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GroupStatusPage: group site is in failure state because of unknown error: {0}", site.ErrorMessage);
		monitor.UnexpectedFailure(site.ErrorMessage);
	}

	private void AddErrorTitle(string errorString)
	{
		Literal literal = new Literal();
		literal.Text = SPHttpUtility.HtmlEncode(errorString);
		GroupStatusPageTitlePanel.CssClass = "ms-normalWrap";
		GroupStatusPageTitlePanel.Controls.Add(literal);
	}

	private void AddErrorMessage(string errorString)
	{
		Literal literal = new Literal();
		literal.Text = SPHttpUtility.HtmlEncode(errorString);
		GroupStatusPageMessage.CssClass = "ms-normalWrap";
		GroupStatusPageMessage.Controls.Add(literal);
	}

	private void HandleSiteUrlConflict(Microsoft.Office.Server.Directory.Group group, SPReliabilityMonitor monitor)
	{
		monitor.ExpectedFailure(TaggingUtilities.ReserveTag(5284696u), "Expected failure for site URL conflict");
		ULS.SendTraceTag(4986206u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GroupStatusPage: group site is in failure state because of site URL conflict");
		SPWeb web = SPContext.Current.Web;
		if (web != null && web.CurrentUser != null && SPHelper.GetMembershipStatus(web.CurrentUser.LoginName, group.Id) == GroupMembershipStatus.Owner)
		{
			ULS.SendTraceTag(4986207u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GroupStatusPage: enabling new group site selection controls because the current user is group owner");
			GroupStatusPageMessage.Visible = false;
			ResolveGroupSite.Visible = true;
		}
	}

	private void ShowError(Microsoft.Office.Server.Directory.Group group, Resource site, string targetType)
	{
		checked
		{
			if (site != null && site.ErrorCode == 2000)
			{
				AddErrorTitle(SPUtility.GetLocalizedString("$Resources:spscore,UnifiedGroups_Error_Only14Mode", null, (uint)CultureInfo.CurrentUICulture.LCID));
				return;
			}
			if (targetType == "NOTEBOOK")
			{
				AddErrorTitle(SPUtility.GetLocalizedString("$Resources:spscore,UnifiedGroups_Error_NotebookFailed", null, (uint)CultureInfo.CurrentUICulture.LCID));
				return;
			}
			AddErrorTitle(SPUtility.GetLocalizedString("$Resources:spscore,UnifiedGroups_SiteNotReadyYet2", null, (uint)CultureInfo.CurrentUICulture.LCID));
			AddErrorMessage(SPUtility.GetLocalizedString("$Resources:spscore,UnifiedGroups_SiteNotReadyYet3", null, (uint)CultureInfo.CurrentUICulture.LCID));
		}
	}

	private void SetDocModeToEdge()
	{
		IEVersionMetaTag current = IEVersionMetaTag.GetCurrent(Page);
		if (current != null)
		{
			current.VersionName = "IE=edge";
		}
	}
}
