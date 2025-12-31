using System;
using System.Collections.Generic;
using System.Xml;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.Preservation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

internal class DeleteProjectExpirationAction : BaseExpirationAction
{
	protected override ExpirationPostActions RunExpirationWithPostActions(SPListItem item, XmlNode parametersData, DateTime expireDate)
	{
		ULS.SendTraceTag(816925u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Enter DeleteProjectExpirationAction::RunExpirationWithPostActions");
		ExpirationPostActions result = ExpirationPostActions.Audit | ExpirationPostActions.Delete;
		Guid projectWebGuidProperty = ProjectPolicyItemListUtility.GetProjectWebGuidProperty(item);
		string text = projectWebGuidProperty.ToString();
		ULS.SendTraceTag(816926u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "DeleteProjectExpirationAction::RunExpirationWithPostActions: try to delete a project with id {0}.", text);
		SPSite site = item.ParentList.ParentWeb.Site;
		SPList projectPolicyItemList = ProjectPolicyItemListUtility.GetProjectPolicyItemList(site);
		SPContentType contentType = item.ContentType;
		ProjectPolicy projectPolicy = ProjectPolicy.GetProjectPolicy(contentType);
		SPWeb sPWeb = null;
		try
		{
			sPWeb = site.OpenWeb(projectWebGuidProperty);
			if (sPWeb != null)
			{
				bool flag = false;
				string url = sPWeb.Url;
				if (DoesWebHaveAnyHolds(site, sPWeb))
				{
					ULS.SendTraceTag(2430916u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "DeleteProjectExpirationAction::RunExpirationWithPostActions: the web at {0} in the project with id {1} cannot be deleted.", url, text);
					return GetExpirationPostActionForRetry();
				}
				if (sPWeb.IsRootWeb)
				{
					if (site.Archived && projectPolicy.CloseToReadOnly && ProjectPolicyItemListUtility.GetProjectIsClosedProperty(item))
					{
						site.Archived = false;
					}
					DeleteSPSite(site);
					flag = true;
					result = ExpirationPostActions.SkipSite;
				}
				else
				{
					Dictionary<string, string> teamMailBoxIds = new Dictionary<string, string>();
					int num = int.MaxValue;
					try
					{
						num = checked((int)site.WebApplication.MaxItemsPerThrottledOperation);
					}
					catch (OverflowException)
					{
						num = int.MaxValue;
					}
					if (IsProjectWebDeletable(sPWeb, ref teamMailBoxIds, num))
					{
						int count = teamMailBoxIds.Count;
						if (count > 0)
						{
							ULS.SendTraceTag(1385874u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "There are {0} Team Mail Boxes associated with the web at {1}.", count, url);
							string currentPayLoad = ProjectPolicyTeamMailBoxActionTimerJobUtility.TeamMailBoxIdsToPayLoad(teamMailBoxIds);
							ProjectPolicyTeamMailBoxActionWorkItem pptmbawi = new ProjectPolicyTeamMailBoxActionWorkItem(ProjectPolicyTeamMailBoxActionOption.DeleteTeamMailBox_PolicyDelete, 0, Guid.Empty, Guid.Empty, ProjectPolicyTeamMailBoxActionTimerJobUtility.GetSiteSubscriptionId(site), currentPayLoad);
							Guid guid = ProjectPolicyTeamMailBoxActionTimerJobUtility.SubmitTeamMailBoxWorkItem(site, pptmbawi);
							ULS.SendTraceTag(1385875u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully submit a timer job with id {0} to delete all Team Mail Boxes associated with the web at {1}.", guid, url);
						}
						else
						{
							ULS.SendTraceTag(1385876u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "There is no Team Mail Box associated with the web at {0}.", url);
						}
						bool recycleBinEnabled = site.WebApplication.RecycleBinEnabled;
						DeleteSPWebs(sPWeb, projectPolicyItemList, needToDeleteProjectItemForThisWeb: false, recycleBinEnabled);
						flag = true;
					}
					else
					{
						result = GetExpirationPostActionForRetry();
						ULS.SendTraceTag(816927u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "DeleteProjectExpirationAction::RunExpirationWithPostActions: the web at {0} in the project with id {1} cannot be deleted.", url, text);
					}
				}
				if (flag)
				{
					ULS.SendTraceTag(816928u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "DeleteProjectExpirationAction::RunExpirationWithPostActions: the web at {0} in the project with id {1} is deleted.", url, text);
				}
			}
			else
			{
				ULS.SendTraceTag(816929u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "DeleteProjectExpirationAction::RunExpirationWithPostActions: the web in the project with id {0} is already gone.", projectWebGuidProperty.ToString());
			}
		}
		catch (Exception ex2)
		{
			result = GetExpirationPostActionForRetry();
			ULS.SendExceptionTag(816930u, ULSCat.msoulscat_DLC_Policy, ex2, "DeleteProjectExpirationAction::RunExpirationWithPostActions: catches an exception.");
			throw;
		}
		finally
		{
			sPWeb?.Close();
		}
		ULS.SendTraceTag(816931u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Leave DeleteProjectExpirationAction::RunExpirationWithPostActions.");
		return result;
	}

	private static ExpirationPostActions GetExpirationPostActionForRetry()
	{
		return ExpirationPostActions.None;
	}

	private static bool DoesWebHaveAnyHolds(SPSite site, SPWeb projectWeb)
	{
		HoldSettings holdSettings = new HoldSettings(site);
		if (!holdSettings.IsAnySubwebOnHold(projectWeb.ServerRelativeUrl))
		{
			return holdSettings.IsAnyParentOnHold(projectWeb.ServerRelativeUrl);
		}
		return true;
	}

	private static void DeleteSPSite(SPSite site)
	{
		Dictionary<string, string> teamMailBoxIds = ProjectPolicyTeamMailBoxActionTimerJobUtility.GetTeamMailBoxIds(site);
		string url = site.RootWeb.Url;
		int count = teamMailBoxIds.Count;
		if (count > 0)
		{
			ULS.SendTraceTag(1385877u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "There are {0} Team Mail Boxes associated with the site at {1}.", count, url);
			string currentPayLoad = ProjectPolicyTeamMailBoxActionTimerJobUtility.TeamMailBoxIdsToPayLoad(teamMailBoxIds);
			ProjectPolicyTeamMailBoxActionWorkItem pptmbawi = new ProjectPolicyTeamMailBoxActionWorkItem(ProjectPolicyTeamMailBoxActionOption.DeleteTeamMailBox_PolicyDelete, 0, Guid.Empty, Guid.Empty, ProjectPolicyTeamMailBoxActionTimerJobUtility.GetSiteSubscriptionId(site), currentPayLoad);
			Guid guid = ProjectPolicyTeamMailBoxActionTimerJobUtility.SubmitTeamMailBoxWorkItem(site, pptmbawi);
			ULS.SendTraceTag(1385878u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully submit a timer job with id {0} to delete all Team Mail Boxes associated with the site at {1}.", guid, url);
		}
		else
		{
			ULS.SendTraceTag(1385879u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "There is no Team Mail Box associated with the site at {0}.", url);
		}
		site.Delete(deleteADAccounts: false, gradualDelete: true);
	}

	private static bool IsProjectWebDeletable(SPWeb projectWeb, ref Dictionary<string, string> teamMailBoxIds, int throttleLimit)
	{
		bool flag = IsSPWebDeletable(projectWeb, throttleLimit);
		string teamMailBoxId = string.Empty;
		if (ProjectPolicyTeamMailBoxActionTimerJobUtility.TryGetTeamMailBoxId(projectWeb, out teamMailBoxId))
		{
			teamMailBoxIds.Add(projectWeb.Url, teamMailBoxId);
		}
		if (flag)
		{
			SPWebCollection webs = projectWeb.Webs;
			for (int i = 0; i < webs.Count; i++)
			{
				using SPWeb projectWeb2 = webs[i];
				if (!IsProjectWebDeletable(projectWeb2, ref teamMailBoxIds, throttleLimit))
				{
					flag = false;
					break;
				}
			}
		}
		return flag;
	}

	private static bool IsSPWebDeletable(SPWeb web, int throttleLimit)
	{
		bool result = true;
		if (HoldWebEventReceiver.IsWebDeletionBlocked(web))
		{
			result = false;
			ULS.SendTraceTag(2392582u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Unable to delete web at {0}.  This may be due to a hold on this site, a child of this site (recursively), or a parent of this site (recursively).", web.Url);
		}
		else
		{
			int num = 0;
			foreach (SPList list in web.Lists)
			{
				num += list.ItemCount;
				if (num > throttleLimit)
				{
					result = false;
					ULSEvent.eventDlcPolicySiteDeleteFailed_s.Send(web.Url);
					break;
				}
			}
		}
		return result;
	}

	private static void DeleteSPWebs(SPWeb parentWeb, SPList projectItemList, bool needToDeleteProjectItemForThisWeb, bool shouldUseRecycle)
	{
		SPWebCollection webs = parentWeb.Webs;
		for (int num = webs.Count - 1; num >= 0; num--)
		{
			using SPWeb parentWeb2 = webs[num];
			DeleteSPWebs(parentWeb2, projectItemList, needToDeleteProjectItemForThisWeb: true, shouldUseRecycle);
		}
		Guid iD = parentWeb.ID;
		DeleteSPWeb(parentWeb, shouldUseRecycle);
		if (needToDeleteProjectItemForThisWeb)
		{
			ProjectPolicyItemListUtility.GetProjectPolicyItemWithProjectWebGuid(projectItemList, iD)?.Delete();
		}
	}

	private static void DeleteSPWeb(SPWeb web, bool shouldUseRecycle)
	{
		string url = web.Url;
		ULS.SendTraceTag(816961u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "DeleteProjectExpirationAction::RunExpirationWithPostActions: try to delete a web at {0}.", url);
		if (shouldUseRecycle)
		{
			web.Recycle();
		}
		else
		{
			web.Delete();
		}
		ULS.SendTraceTag(816962u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "DeleteProjectExpirationAction::RunExpirationWithPostActions: the web at {0} is deleted.", url);
	}
}
