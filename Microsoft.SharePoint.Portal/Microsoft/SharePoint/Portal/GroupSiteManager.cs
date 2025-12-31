using System;
using System.Security.Permissions;
using System.Security.Principal;
using System.Threading;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory;
using Microsoft.Office.Server.Directory.SharePoint.Provider;
using Microsoft.Office.Server.Directory.SharePoint.Utils;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

[ClientCallableType(ServerTypeId = "{4C87139E-7565-48B4-A018-76A15AA0EB9B}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class GroupSiteManager
{
	private static string GroupSiteNotAtUrl = "Group {0} has a SiteUrl, but no site exists at that URL.";

	[ClientCallable]
	public GroupSiteManager()
	{
	}

	[ClientCallableMethod]
	public GroupSiteInfo Create(Guid groupId)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CreateGroupSiteREST", TaggingUtilities.ReserveTag(8235218u), TaggingUtilities.ReserveTag(8235219u), TaggingUtilities.ReserveTag(8235220u));
		Microsoft.Office.Server.Directory.Group obj = TryGetGroup(groupId);
		if (obj == null)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8235221u), "Unable to get group " + groupId);
			GroupSiteInfo groupSiteInfo = new GroupSiteInfo();
			groupSiteInfo.SiteStatus = GroupSiteStatus.Error;
			groupSiteInfo.ErrorMessage = "Could not get the group with id " + groupId;
			return groupSiteInfo;
		}
		GroupSiteInfo siteStatusCore = GetSiteStatusCore(obj);
		if (siteStatusCore.SiteStatus == GroupSiteStatus.Ready && siteStatusCore.SiteUrl != string.Empty)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8235222u), string.Concat("Site for group ", groupId, " already exists"));
			return siteStatusCore;
		}
		UnifiedGroupProvisioningManager groupProvisioningManager = GetGroupProvisioningManager(obj.Id);
		SPSite site = null;
		try
		{
			SiteSyncProvisioningState result = groupProvisioningManager.SynchronouslyCreateSite(out site);
			GroupSiteStatus siteStatus = ConvertProvResultToSiteStatus(result);
			string siteUrl = string.Empty;
			if (site != null)
			{
				siteUrl = site.Url;
			}
			sPReliabilityMonitor.Success();
			GroupSiteInfo groupSiteInfo2 = new GroupSiteInfo();
			groupSiteInfo2.SiteStatus = siteStatus;
			groupSiteInfo2.SiteUrl = siteUrl;
			return groupSiteInfo2;
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8235223u), ex);
			GroupSiteInfo groupSiteInfo3 = new GroupSiteInfo();
			groupSiteInfo3.SiteStatus = GroupSiteStatus.Error;
			groupSiteInfo3.ErrorMessage = "Failed to create the site with an unexpected exception";
			return groupSiteInfo3;
		}
		finally
		{
			site?.Dispose();
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public GroupSiteInfo GetSiteStatus(Guid groupId)
	{
		Microsoft.Office.Server.Directory.Group obj = TryGetGroup(groupId);
		if (obj == null)
		{
			GroupSiteInfo groupSiteInfo = new GroupSiteInfo();
			groupSiteInfo.SiteStatus = GroupSiteStatus.Error;
			groupSiteInfo.ErrorMessage = "Could not get the group with id " + groupId;
			return groupSiteInfo;
		}
		return GetSiteStatusCore(obj);
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public string Notebook(Guid groupId)
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU24))
		{
			Microsoft.Office.Server.Directory.Group obj = TryGetGroup(groupId);
			return GetNotebookUrl(obj);
		}
		throw new NotImplementedException();
	}

	internal static string GetNotebookUrl(Microsoft.Office.Server.Directory.Group group)
	{
		Guid featureId = new Guid("F151BB39-7C3B-414F-BB36-6BF18872052F");
		if (group == null)
		{
			throw new ArgumentNullException("group");
		}
		if (string.IsNullOrEmpty(group.SiteUrl))
		{
			throw new SPException(string.Concat("Group ", group.Id, " does not have a SiteUrl"));
		}
		using SPSite sPSite = new SPSite(group.SiteUrl);
		using SPWeb sPWeb = sPSite.RootWeb;
		if (sPWeb != null)
		{
			using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
			{
				try
				{
					sPWeb.AllowUnsafeUpdates = true;
					if (sPWeb.Features[featureId] == null)
					{
						sPWeb.Features.Add(featureId);
					}
					string notebookLocationUrl = SPSiteNotebook.GetNotebookLocationUrl(sPWeb);
					if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ADGroupNotebookLocationUrl))
					{
						UpdateGroupNotebookUrl(group, notebookLocationUrl);
					}
					return notebookLocationUrl;
				}
				catch (Exception ex)
				{
					string output = $"GroupSiteManager: exception {ex.Message} when activating Site Notebook feature on web {sPWeb.ID} at {ex.StackTrace}";
					ULS.SendExceptionTag(TaggingUtilities.ReserveTag(8708936u), ULSCat.msoulscat_SPS_UserProfiles, ex, output);
					throw;
				}
				finally
				{
					sPWeb.AllowUnsafeUpdates = false;
				}
			}
		}
		ULS.SendTraceTag(TaggingUtilities.ReserveTag(8708937u), ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "The group site has no root web");
		throw new SPException("The group site has no root web");
	}

	private static Microsoft.Office.Server.Directory.Group TryGetGroup(Guid groupId)
	{
		try
		{
			DirectorySession directorySession = new DirectorySession();
			GroupRequestSchema groupRequestSchema = new GroupRequestSchema();
			groupRequestSchema.Resources.Add(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Resources.SiteUrl);
			groupRequestSchema.Properties.Add(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.DisplayName);
			groupRequestSchema.Properties.Add(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.Description);
			groupRequestSchema.Properties.Add(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.IsPublic);
			return directorySession.GetGroup(groupId, groupRequestSchema);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(TaggingUtilities.ReserveTag(8708938u), ULSCat.msoulscat_SPS_Group, ex, "Failed to get group from federated directory");
		}
		return null;
	}

	private static GroupSiteInfo GetSiteStatusCore(Microsoft.Office.Server.Directory.Group group)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GetGroupSiteStatusREST", TaggingUtilities.ReserveTag(8235226u), TaggingUtilities.ReserveTag(8235227u), TaggingUtilities.ReserveTag(8235228u));
		if (string.IsNullOrEmpty(group.SiteUrl))
		{
			string existingSiteUrl = string.Empty;
			UnifiedGroupProvisioningManager groupProvisioningManager = GetGroupProvisioningManager(group.Id);
			SiteSyncProvisioningState result = groupProvisioningManager.PollSiteState(out existingSiteUrl);
			GroupSiteStatus siteStatus = ConvertProvResultToSiteStatus(result);
			sPReliabilityMonitor.Success();
			GroupSiteInfo groupSiteInfo = new GroupSiteInfo();
			groupSiteInfo.SiteStatus = siteStatus;
			groupSiteInfo.SiteUrl = existingSiteUrl;
			return groupSiteInfo;
		}
		if (!SPSite.Exists(new Uri(group.SiteUrl), checkContentDb: true))
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8235229u), string.Concat("Group ", group.Id, " has SiteUrl but no site exists there"));
			GroupSiteInfo groupSiteInfo2 = new GroupSiteInfo();
			groupSiteInfo2.SiteStatus = GroupSiteStatus.Error;
			groupSiteInfo2.ErrorMessage = string.Format(GroupSiteNotAtUrl, group.Id);
			return groupSiteInfo2;
		}
		using SPSite existingSite = new SPSite(group.SiteUrl);
		if (UnifiedGroupResourceManager.SiteMatchesCurrentGroupAndCompleted(existingSite, group.Id))
		{
			sPReliabilityMonitor.Success();
			GroupSiteInfo groupSiteInfo3 = new GroupSiteInfo();
			groupSiteInfo3.SiteStatus = GroupSiteStatus.Ready;
			groupSiteInfo3.SiteUrl = group.SiteUrl;
			return groupSiteInfo3;
		}
		if (UnifiedGroupResourceManager.SiteMatchesCouldBeCurrentGroup(existingSite, group.Id))
		{
			UnifiedGroupData groupData = new UnifiedGroupData
			{
				Id = group.Id,
				Alias = (group.GetProperty(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.Alias).IsInitialized ? group.Alias : string.Empty),
				DisplayName = (group.GetProperty(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.DisplayName).IsInitialized ? group.DisplayName : string.Empty),
				Description = (group.GetProperty(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.Description).IsInitialized ? group.Description : string.Empty),
				IsPublic = (!group.GetProperty(Microsoft.Office.Server.Directory.Group.BuiltInSchema.Properties.IsPublic).IsInitialized || group.IsPublic)
			};
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(group.SiteUrl);
				bool allowUnsafeUpdates = false;
				bool allowUnsafeUpdates2 = false;
				try
				{
					allowUnsafeUpdates = sPSite.AllowUnsafeUpdates;
					sPSite.AllowUnsafeUpdates = true;
					allowUnsafeUpdates2 = sPSite.RootWeb.AllowUnsafeUpdates;
					sPSite.RootWeb.AllowUnsafeUpdates = true;
					UnifiedGroupResourceManager.SetupGroupSite(sPSite, groupData, null);
				}
				finally
				{
					sPSite.AllowUnsafeUpdates = allowUnsafeUpdates;
					sPSite.RootWeb.AllowUnsafeUpdates = allowUnsafeUpdates2;
				}
			});
			sPReliabilityMonitor.Success();
			GroupSiteInfo groupSiteInfo4 = new GroupSiteInfo();
			groupSiteInfo4.SiteStatus = GroupSiteStatus.Ready;
			groupSiteInfo4.SiteUrl = group.SiteUrl;
			return groupSiteInfo4;
		}
		sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8235230u), string.Concat("Group ", group.Id, " has a SiteUrl, but the site does not match"));
		GroupSiteInfo groupSiteInfo5 = new GroupSiteInfo();
		groupSiteInfo5.SiteStatus = GroupSiteStatus.Error;
		groupSiteInfo5.ErrorMessage = string.Concat("Group ", group.Id, " has a SiteUrl, but the site at that URL does not appear to be the correct site.");
		return groupSiteInfo5;
	}

	private static UnifiedGroupProvisioningManager GetGroupProvisioningManager(Guid groupId)
	{
		Guid siteSubscriptionId = Guid.Empty;
		if (SPContext.Current.SiteSubscription != null)
		{
			siteSubscriptionId = SPContext.Current.SiteSubscription.Id;
		}
		SPUser currentUser = SPContext.Current.Web.CurrentUser;
		return new UnifiedGroupProvisioningManager(groupId, siteSubscriptionId, currentUser.LoginName);
	}

	internal static string GetCurrentThreadUserLogin()
	{
		if (Thread.CurrentPrincipal != null)
		{
			IIdentity identity = Thread.CurrentPrincipal.Identity;
			if (identity.IsAuthenticated)
			{
				if (identity is IClaimsIdentity identity2)
				{
					return SPClaimProviderManager.Local.GetUserIdentifierEncodedClaim(identity2);
				}
				return identity.Name;
			}
		}
		return null;
	}

	private static GroupSiteStatus ConvertProvResultToSiteStatus(SiteSyncProvisioningState result)
	{
		switch (result)
		{
		case SiteSyncProvisioningState.Created:
			return GroupSiteStatus.Ready;
		case SiteSyncProvisioningState.Creating:
		case SiteSyncProvisioningState.ThresholdReached:
		case SiteSyncProvisioningState.NoSiteMaster:
			return GroupSiteStatus.Provisioning;
		case SiteSyncProvisioningState.NoWorkItemFound:
			return GroupSiteStatus.NotFound;
		default:
			return GroupSiteStatus.Error;
		}
	}

	private static void UpdateGroupNotebookUrl(Microsoft.Office.Server.Directory.Group group, string notebookUrl)
	{
		try
		{
			group.NotebookUrl = notebookUrl;
			IResource resource = group.GetResource("NotebookUrl");
			Resource resource2 = resource as Resource;
			resource2.Provision(group.NotebookUrl);
			string siteUrl = group.SiteUrl;
			group.SiteUrl = siteUrl;
			group.DocumentsUrl = Microsoft.Office.Server.Directory.SharePoint.Utils.CommonGroupsUtils.GetDocumentsUrl(group.SiteUrl);
			group.Commit();
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(TaggingUtilities.ReserveTag(8708939u), ULSCat.msoulscat_SPS_UserProfiles, ex, "Exception when updating the NotebookUrl for group " + group.Id);
		}
	}
}
