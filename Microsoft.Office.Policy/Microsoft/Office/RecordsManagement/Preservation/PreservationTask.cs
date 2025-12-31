using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.PolicyFeatures;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Discovery;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.Preservation;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class PreservationTask
{
	private const int ActionTimeoutInDays = 7;

	public static void Run()
	{
		List<Guid> list = new List<Guid>();
		DateTime now = DateTime.Now;
		ULS.SendTraceTag(124869u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.High, "Preservation Timer job has started.");
		SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(SPFarm.Local);
		foreach (SPWebService item in sPWebServiceCollection)
		{
			foreach (SPWebApplication webApplication in item.WebApplications)
			{
				if (webApplication.IsAdministrationWebApplication)
				{
					continue;
				}
				SPSiteCollection sites = webApplication.Sites;
				if (sites == null || sites.Count <= 0)
				{
					continue;
				}
				using SPSite site = sites[0];
				SPServiceContext context = SPServiceContext.GetContext(site);
				SearchServiceApplicationProxy searchServiceApplicationProxy = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(context);
				if (searchServiceApplicationProxy == null)
				{
					ULS.SendTraceTag(124870u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.High, "Preservation Task skipping web application without search configured: {0}", webApplication.DisplayName);
					continue;
				}
				if (list.Contains(searchServiceApplicationProxy.Id))
				{
					ULS.SendTraceTag(631048u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.High, "Preservation Task skipping web application with search application proxy that has already been processed: {0}", webApplication.DisplayName);
					continue;
				}
				try
				{
					ProcessDiscoveryActions(webApplication, searchServiceApplicationProxy);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(124871u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Preservation Task failed - could not process discovery actions in web application: {0}.\n Exception: {1}", webApplication.DisplayName, ex);
				}
				try
				{
					UpdateDiscoveryConsoleStatusIfApplicable(searchServiceApplicationProxy);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(124872u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Preservation Task failed - could not update discovery console status in web application: {0}.\n Exception: {1}", webApplication.DisplayName, ex2);
				}
				try
				{
					searchServiceApplicationProxy.ClearOldDiscoveryActions();
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(124873u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Preservation Task failed - could not clear old actions in web application: {0}.\n Exception: {1}", webApplication.DisplayName, ex3);
				}
				list.Add(searchServiceApplicationProxy.Id);
			}
		}
		DateTime now2 = DateTime.Now;
		ULS.SendTraceTag(124874u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.High, "Preservation Service has finished.\nTime Spent: {0} ", now2.Subtract(now).ToString());
	}

	private static HoldStatus ApplyAction(DiscoveryAction action, string actionWebUrl, SPSite site, out string errorMsg)
	{
		HoldSettings holdSettings = new HoldSettings(site);
		Guid siteSubscriptionId = ExpirationTask.GetSiteSubscriptionId(site);
		Guid caseId = action.CaseId;
		Guid holdId = action.HoldId;
		string query = action.Query;
		CultureInfo culture = null;
		errorMsg = null;
		if (action.PropertyBag.ContainsKey("Locale"))
		{
			culture = new CultureInfo(int.Parse(action.PropertyBag["Locale"], CultureInfo.InvariantCulture));
		}
		int result = 0;
		HoldPeriodType result2 = HoldPeriodType.Day;
		HoldPeriodSourceColumn result3 = HoldPeriodSourceColumn.Created;
		if (action.PropertyBag.ContainsKey("ItemHoldPeriod") && action.PropertyBag.ContainsKey("ItemHoldPeriodType") && action.PropertyBag.ContainsKey("ItemHoldPeriodUseCreated") && (!int.TryParse(action.PropertyBag["ItemHoldPeriod"], out result) || !Enum.TryParse<HoldPeriodType>(action.PropertyBag["ItemHoldPeriodType"], out result2) || !Enum.TryParse<HoldPeriodSourceColumn>(action.PropertyBag["ItemHoldPeriodUseCreated"], out result3)))
		{
			result = 0;
		}
		actionWebUrl = CommonUtilities.GetServerRelativeUrlFromFullUrl(actionWebUrl);
		HoldStatus holdStatus = action.ActionType switch
		{
			DiscoveryActionType.CreateHold => holdSettings.AddToHold(caseId, holdId, actionWebUrl, query, culture, result, result2, result3, out var hold, out errorMsg), 
			DiscoveryActionType.UpdateHold => holdSettings.UpdateHold(caseId, holdId, actionWebUrl, query, culture, result, result2, result3, out hold, out errorMsg), 
			_ => holdSettings.ReleaseFromHold(caseId, holdId, actionWebUrl, query, out errorMsg), 
		};
		if (holdStatus == HoldStatus.Success)
		{
			holdStatus = HoldStatus.Failure;
			holdSettings.Update();
			holdStatus = HoldStatus.Success;
			ULS.SendTraceTag(124876u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "SiteSubscriptionId {0}: Processed {1} preservation action for site: {2}, case ID: {3}, hold ID: {4}, Action Id: {5}", siteSubscriptionId, action.ActionType, action.ContainerId, action.CaseId, action.HoldId, action.ActionId);
		}
		else
		{
			ULS.SendTraceTag(124877u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "SiteSubscriptionId {0}: Failed to process {1} preservation action for site: {2}, case ID: {3}, hold ID: {4}, Action Id: {5}", siteSubscriptionId, action.ActionType, action.ContainerId, action.CaseId, action.HoldId, action.ActionId);
		}
		return holdStatus;
	}

	public static void ProcessDiscoveryActions(SPWebApplication app, SearchServiceApplicationProxy proxy)
	{
		DiscoveryAction[] discoveryActions = proxy.GetDiscoveryActions();
		if (discoveryActions == null || discoveryActions.Length <= 0)
		{
			return;
		}
		List<DiscoveryActionStatus> list = new List<DiscoveryActionStatus>(discoveryActions.Length);
		DiscoveryAction[] array = discoveryActions;
		foreach (DiscoveryAction action in array)
		{
			HoldStatus status = HoldStatus.Failure;
			string errorMsg = null;
			string actionWebUrl = action.ContainerId;
			CultureInfo uiCulture = null;
			if (action.PropertyBag.ContainsKey("Language"))
			{
				uiCulture = new CultureInfo(int.Parse(action.PropertyBag["Language"], CultureInfo.InvariantCulture));
			}
			try
			{
				SPSite site = new SPSite(actionWebUrl);
				try
				{
					if (site.ContentDatabase.IsReadOnly)
					{
						ULS.SendTraceTag(7422020u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Skipping {0} preservation action since the content database is readonly for site: {1}, case ID: {2}, hold ID: {3}, Action Id: {4}", action.ActionType, actionWebUrl, action.CaseId, action.HoldId, action.ActionId);
						continue;
					}
					ULS.SendTraceTag(124875u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Processing {0} preservation action for site: {1}, case ID: {2}, hold ID: {3}, Action Id: {4}", action.ActionType, actionWebUrl, action.CaseId, action.HoldId, action.ActionId);
					bool flag = false;
					uint language;
					using (SPWeb sPWeb = site.OpenWeb(actionWebUrl, requireExactUrl: true))
					{
						flag = sPWeb != null;
						language = ((uiCulture == null) ? sPWeb.Language : ((uint)uiCulture.LCID));
					}
					Guid rawPartitionId = GetRawPartitionId(proxy, site);
					if (!flag)
					{
						ULS.SendTraceTag(631049u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Failed {0} preservation action because it didn't exist for site: {1}, case ID: {2}, hold ID: {3}, Action Id: {4}", action.ActionType, actionWebUrl, action.CaseId, action.HoldId, action.ActionId);
						errorMsg = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoverySiteDoesNotExist;", null, language);
					}
					else if (rawPartitionId != action.PartitionId)
					{
						ULS.SendTraceTag(1855568u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Failed {0} preservation action because PartitionId of the action did not match the PartitionId of the site: {1}, case ID: {2}, hold ID: {3}, Action Id: {4} site partitionId: {5} action partitionId: {6}", action.ActionType, actionWebUrl, action.CaseId, action.HoldId, action.ActionId, rawPartitionId, action.PartitionId);
						errorMsg = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryPartitionIdDoesNotMatch;", null, language);
					}
					else
					{
						CultureUtility.RunWithCultureScope(delegate
						{
							if (uiCulture != null)
							{
								Thread.CurrentThread.CurrentUICulture = uiCulture;
							}
							status = ApplyAction(action, actionWebUrl, site, out errorMsg);
						});
					}
				}
				finally
				{
					if (site != null)
					{
						((IDisposable)site).Dispose();
					}
				}
			}
			catch (FileNotFoundException)
			{
				ULS.SendTraceTag(124878u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Skipping preservation action processing on site that is not found in this farm.");
				continue;
			}
			catch (UriFormatException)
			{
				ULS.SendTraceTag(267156u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Skipping preservation action processing on item because containerID is not a valid URI.");
				continue;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(124879u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Failed to process {0} preservation action for site: {1}, case ID: {2}, hold ID: {3}. Exception: {4}", action.ActionType, action.ContainerId, action.CaseId, action.HoldId, ex3);
				CultureUtility.RunWithCultureScope(delegate
				{
					if (uiCulture != null)
					{
						Thread.CurrentThread.CurrentUICulture = uiCulture;
					}
					errorMsg = Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationActionFailedErrorMsg, actionWebUrl);
				});
			}
			list.Add(InitializeActionStatus(action, status, errorMsg, action.ActionType));
		}
		if (list.Count > 0)
		{
			ULS.SendTraceTag(124880u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.High, "Processed {0} preservation actions for web app {1}.", list.Count, app.DisplayName);
			proxy.ReportDiscoveryActionStatus(list.ToArray());
		}
	}

	private static void UpdateDiscoveryConsoleStatusIfApplicable(SearchServiceApplicationProxy proxy)
	{
		DiscoveryActionStatus[] allStatus = proxy.GetAllStatus();
		if (allStatus == null || allStatus.Length <= 0)
		{
			return;
		}
		Array.Sort(allStatus, DiscoveryActionStatusSortByDiscoveryConsoleAndCaseId);
		List<Guid> actionsToClear = new List<Guid>(allStatus.Length);
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		Case discoveryCase = null;
		try
		{
			DiscoveryActionStatus[] array = allStatus;
			foreach (DiscoveryActionStatus status in array)
			{
				try
				{
					if (sPWeb != null && sPWeb.ID != status.CaseId)
					{
						sPWeb.Dispose();
						sPWeb = null;
					}
					if (sPSite != null && sPSite.ID != status.DiscoveryConsoleId)
					{
						ClearProcessedDiscoveryActionStatuses(proxy, sPSite, actionsToClear);
						sPSite.Dispose();
						sPSite = null;
					}
					if (sPSite == null)
					{
						sPSite = new SPSite(status.DiscoveryConsoleId);
					}
					if (sPWeb == null)
					{
						sPWeb = sPSite.OpenWeb(status.CaseId);
						discoveryCase = new Case(sPWeb);
					}
					CultureUtility.RunWithWebCulture(sPWeb, delegate
					{
						if (PendingDiscoveryStatus(status.Status) && DateTime.UtcNow.Subtract(status.TimeCreated).TotalDays > 7.0)
						{
							status.Status = DiscoveryStatus.Failed;
							status.ErrorMessage = string.Format(CultureInfo.InvariantCulture, Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationTimedOutErrorMsg), new object[1] { status.ActionType.ToString() });
						}
						bool flag2;
						if (discoveryCase.TryGetActionById(status.ActionId, out var item))
						{
							int num = (int)status.Status;
							bool flag = (bool)item[DlcFieldIds.EDiscoveryPreservationFiltered];
							if (status.Status == DiscoveryStatus.OnHold && flag)
							{
								num = 4;
							}
							if (!Microsoft.Office.DocumentManagement.CommonUtility.TryParseInt(item[DlcFieldIds.EDiscoveryPreservationStatus] as string, out var value) || (value != num && num != 3))
							{
								ULS.SendTraceTag(124881u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Updating preservation action status (Action id: {0}) Case id: {1} Hold Id: {2} EDC: {3}. New Status: {4}", status.ActionId, status.CaseId, status.HoldId, status.DiscoveryConsoleId, num);
								item[DlcFieldIds.EDiscoveryPreservationStatus] = num;
								item.Update();
								int id = (int)item[DlcFieldIds.EDiscoverySourceId];
								if (discoveryCase.TryGetSourceById(id, out var source))
								{
									if (!discoveryCase.TryGetSourceGroupByHoldId(status.HoldId, out var sourceGroup))
									{
										sourceGroup = null;
									}
									source.UpdateLogAndPreservationStatus(sourceGroup, status.ActionType, (DiscoveryStatus)num, status.ErrorMessage);
								}
								else
								{
									ULS.SendTraceTag(124882u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.High, "Could not propagate preservation action status update (action id: {0}) for case {1} on EDC {2} to source", status.ActionId, status.CaseId, status.DiscoveryConsoleId);
								}
							}
							else
							{
								ULS.SendTraceTag(124883u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Skipping status update for preservation action (action id: {0}) for case {1} on EDC {2} because the status has not changed.", status.ActionId, status.CaseId, status.DiscoveryConsoleId);
							}
							flag2 = !PendingDiscoveryStatus((DiscoveryStatus)num);
						}
						else
						{
							ULS.SendTraceTag(124884u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Ignoring status update for preservation action (action id: {0}) for case {1} on EDC {2} because the action can no longer be found (may have been deleted).", status.ActionId, status.CaseId, status.DiscoveryConsoleId);
							flag2 = true;
						}
						if (flag2)
						{
							actionsToClear.Add(status.ActionId);
						}
					});
				}
				catch (FileNotFoundException)
				{
					ULS.SendTraceTag(124885u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Skipping update of preservation action status on site that is not found in this farm.");
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(124886u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Failed to process update of preservation action status (action id: {0}) for case {1} on EDC {2}. Exception: {3}", status.ActionId, status.CaseId, status.DiscoveryConsoleId, ex2);
				}
			}
		}
		finally
		{
			if (sPWeb != null)
			{
				sPWeb.Dispose();
				sPWeb = null;
			}
			if (sPSite != null)
			{
				ClearProcessedDiscoveryActionStatuses(proxy, sPSite, actionsToClear);
				sPSite.Dispose();
				sPSite = null;
			}
		}
	}

	private static bool PendingDiscoveryStatus(DiscoveryStatus status)
	{
		if (status != DiscoveryStatus.Pending)
		{
			return status == DiscoveryStatus.InProgress;
		}
		return true;
	}

	private static void ClearProcessedDiscoveryActionStatuses(SearchServiceApplicationProxy proxy, SPSite site, List<Guid> actionsToClear)
	{
		if (actionsToClear != null && actionsToClear.Count > 0)
		{
			ULS.SendTraceTag(124887u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.High, "Processed {0} preservation action status updates for EDC {1}.", actionsToClear.Count, site.ID);
			proxy.ClearDiscoveryActions(site, actionsToClear.ToArray());
			actionsToClear.Clear();
		}
	}

	private static DiscoveryActionStatus InitializeActionStatus(DiscoveryAction action, HoldStatus status, string errorMsg, DiscoveryActionType actionType)
	{
		return DiscoveryActionStatus.FromDiscoveryAction(action, (status == HoldStatus.Failure) ? DiscoveryStatus.Failed : GetDiscoveryActionStatusForSuccessfulHoldSuccess(actionType), errorMsg);
	}

	private static DiscoveryStatus GetDiscoveryActionStatusForSuccessfulHoldSuccess(DiscoveryActionType actionType)
	{
		return actionType switch
		{
			DiscoveryActionType.CreateHold => DiscoveryStatus.OnHold, 
			DiscoveryActionType.UpdateHold => DiscoveryStatus.OnHold, 
			_ => DiscoveryStatus.NotOnHold, 
		};
	}

	private static int DiscoveryActionStatusSortByDiscoveryConsoleAndCaseId(DiscoveryActionStatus status1, DiscoveryActionStatus status2)
	{
		if (status1 == null)
		{
			throw new ArgumentNullException("status1");
		}
		if (status2 == null)
		{
			throw new ArgumentNullException("status2");
		}
		int num = status1.DiscoveryConsoleId.CompareTo(status2.DiscoveryConsoleId);
		if (num == 0)
		{
			num = status1.CaseId.CompareTo(status2.CaseId);
		}
		return num;
	}

	private static Guid GetRawPartitionId(SPServiceApplicationProxy proxy, SPSite site)
	{
		Guid siteSubscriptionId = Guid.Empty;
		if (site.SiteSubscription != null)
		{
			siteSubscriptionId = site.SiteSubscription.Id;
		}
		return Microsoft.Office.Server.Utilities.SPServiceApplicationProxyUtilities.GetRawPartitionId(proxy, siteSubscriptionId);
	}
}
