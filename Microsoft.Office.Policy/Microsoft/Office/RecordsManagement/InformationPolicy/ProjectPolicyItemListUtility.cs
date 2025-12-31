using System;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.PolicyFeatures;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

internal class ProjectPolicyItemListUtility
{
	internal static SPList GetProjectPolicyItemList(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		SPList list = null;
		EcmCommonUrls.TryGetList(site.RootWeb, EcmCommonUrls.Id.ProjectPolicyItemList, out list);
		return list;
	}

	internal static SPList CreateProjectPolicyItemList(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		SPList sPList = null;
		RemoveProjectPolicyItemList(site);
		SPWeb rootWeb = site.RootWeb;
		Guid uniqueID = rootWeb.Lists.Add("$Resources:dlccore,ProjectPolicyItemListName;", "$Resources:dlccore,ProjectPolicyItemListDescription;", EcmCommonUrls.GetUrl(rootWeb, EcmCommonUrls.Id.ProjectPolicyItemList), WssFeatureIds.CustomList.ToString("D"), 100, null);
		sPList = site.RootWeb.Lists[uniqueID];
		sPList.Hidden = true;
		sPList.ForceCheckout = false;
		sPList.EnableVersioning = false;
		sPList.EnableFolderCreation = false;
		sPList.NoCrawl = true;
		SPFieldCollection fields = sPList.Fields;
		fields.Add(ProjectPolicyFieldNames.ProjectWebGuid, SPFieldType.Guid, bRequired: true);
		Expiration.EnsureFieldIndexed(fields[ProjectPolicyFieldNames.ProjectWebGuid]);
		fields.Add(ProjectPolicyFieldNames.ProjectWebUrl, SPFieldType.URL, bRequired: true);
		fields.Add(ProjectPolicyFieldNames.ProjectParentWebGuid, SPFieldType.Guid, bRequired: true);
		fields.Add(ProjectPolicyFieldNames.ProjectCreateDate, SPFieldType.DateTime, bRequired: true);
		fields.Add(ProjectPolicyFieldNames.ProjectCloseDate, SPFieldType.DateTime, bRequired: false);
		fields.Add(ProjectPolicyFieldNames.ProjectExpirationDate, SPFieldType.DateTime, bRequired: false);
		fields.Add(ProjectPolicyFieldNames.ProjectIsClosed, SPFieldType.Boolean, bRequired: true);
		fields.Add(ProjectPolicyFieldNames.ProjectNumberOfPostpone, SPFieldType.Integer, bRequired: false);
		fields.Add(ProjectPolicyFieldNames.ProjectTeamMailBoxId, SPFieldType.Text, bRequired: false);
		fields.Add(ProjectPolicyFieldNames.ProjectTeamMailBoxWorkItemId, SPFieldType.Guid, bRequired: false);
		fields.Add(rootWeb.AvailableFields[FieldId.ExpirationDate]);
		Expiration.EnsureFieldIndexed(fields[FieldId.ExpirationDate]);
		sPList.Update();
		return sPList;
	}

	internal static void RemoveProjectPolicyItemList(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		GetProjectPolicyItemList(site)?.Delete();
	}

	private static SPQuery GetSPQueryOnWebGuid(Guid webGuid)
	{
		SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, ProjectPolicyFieldNames.ProjectWebGuid, SPFieldType.Guid, webGuid.ToString(), CamlHelper.BuiltInOrderBy.NVPField);
		camlQuery.RowLimit = 200u;
		return camlQuery;
	}

	internal static SPListItem GetProjectPolicyItemWithProjectWebGuid(SPList projectPolicyItemList, Guid projectWebGuid)
	{
		SPListItem result = null;
		CommonUtilities.ConfirmNotNull(projectPolicyItemList, "projectPolicyItemList");
		SPQuery sPQueryOnWebGuid = GetSPQueryOnWebGuid(projectWebGuid);
		SPListItemCollection items = projectPolicyItemList.GetItems(sPQueryOnWebGuid);
		if (items.Count > 0)
		{
			result = items[0];
			if (items.Count > 1)
			{
				for (int num = items.Count - 1; num > 0; num--)
				{
					items[num].Delete();
				}
			}
		}
		return result;
	}

	internal static SPListItem AddProjectPolicyItem(SPList projectPolicyItemList, SPWeb web, SPContentType ct)
	{
		SPListItem sPListItem = null;
		CommonUtilities.ConfirmNotNull(projectPolicyItemList, "projectPolicyItemList");
		CommonUtilities.ConfirmNotNull(web, "web");
		sPListItem = GetProjectPolicyItemWithProjectWebGuid(projectPolicyItemList, web.ID);
		if (sPListItem == null)
		{
			sPListItem = projectPolicyItemList.AddItem();
		}
		if (projectPolicyItemList.ContentTypes[ct.Name] == null)
		{
			projectPolicyItemList.ContentTypes.Add(ct);
			projectPolicyItemList.Update();
		}
		sPListItem[SPBuiltInFieldId.ContentType] = ct.Name;
		sPListItem[ProjectPolicyFieldNames.ProjectWebGuid] = web.ID;
		sPListItem[ProjectPolicyFieldNames.ProjectWebUrl] = web.ServerRelativeUrl;
		sPListItem[ProjectPolicyFieldNames.ProjectParentWebGuid] = web.ParentWebId;
		sPListItem[ProjectPolicyFieldNames.ProjectIsClosed] = false;
		DateTime dateTime = web.RegionalSettings.TimeZone.UTCToLocalTime(web.Created);
		sPListItem[ProjectPolicyFieldNames.ProjectCreateDate] = dateTime;
		sPListItem[ProjectPolicyFieldNames.ProjectNumberOfPostpone] = 0;
		sPListItem[ProjectPolicyFieldNames.ProjectCloseDate] = null;
		sPListItem[ProjectPolicyFieldNames.ProjectExpirationDate] = null;
		ProjectPolicy projectPolicy = ProjectPolicy.GetProjectPolicy(ct);
		DateTime dateTime2 = DateTime.MinValue;
		DateTime dateTime3 = DateTime.MinValue;
		if (projectPolicy.CloseDeleteOption == ProjectClosureDeletionOption.Delete && projectPolicy.FieldNameOnDelete == ProjectPolicyFieldNames.ProjectCreateDate)
		{
			dateTime3 = ProjectPolicy.ComputeNextDate(dateTime, projectPolicy.NumberOfTimePeriodOnDelete, projectPolicy.TimePeriodOnDelete);
			sPListItem[ProjectPolicyFieldNames.ProjectExpirationDate] = dateTime3;
		}
		if (projectPolicy.CloseDeleteOption == ProjectClosureDeletionOption.CloseDelete)
		{
			dateTime2 = ProjectPolicy.ComputeNextDate(dateTime, projectPolicy.NumberOfTimePeriodOnClose, projectPolicy.TimePeriodOnClose);
			sPListItem[ProjectPolicyFieldNames.ProjectCloseDate] = dateTime2;
			dateTime3 = ProjectPolicy.ComputeNextDate(dateTime2, projectPolicy.NumberOfTimePeriodOnDelete, projectPolicy.TimePeriodOnDelete);
			sPListItem[ProjectPolicyFieldNames.ProjectExpirationDate] = dateTime3;
		}
		string teamMailBoxId = string.Empty;
		ProjectPolicyTeamMailBoxActionTimerJobUtility.TryGetTeamMailBoxId(web, out teamMailBoxId);
		sPListItem[ProjectPolicyFieldNames.ProjectTeamMailBoxId] = teamMailBoxId;
		sPListItem[ProjectPolicyFieldNames.ProjectTeamMailBoxWorkItemId] = Guid.Empty;
		sPListItem.Update();
		ProjectPolicy.UpdateWebProperties(web, dateTime2, dateTime3, isClosed: false, projectPolicy.Name, projectPolicy.ContentTypeId.ToString());
		ProjectPolicy.EnsureWebPropertiesIndexed(web);
		return sPListItem;
	}

	internal static Guid GetProjectWebGuidProperty(SPListItem item)
	{
		string input = item[ProjectPolicyFieldNames.ProjectWebGuid] as string;
		Guid result = Guid.Empty;
		if (!Guid.TryParse(input, out result))
		{
			result = Guid.Empty;
		}
		return result;
	}

	internal static string GetProjectWebUrlProperty(SPListItem item)
	{
		return CommonUtilities.GetUrlProperty(item, ProjectPolicyFieldNames.ProjectWebUrl);
	}

	internal static Guid GetProjectParentWebGuidProperty(SPListItem item)
	{
		string g = item[ProjectPolicyFieldNames.ProjectParentWebGuid] as string;
		return new Guid(g);
	}

	internal static DateTime GetProjectCreateDateProperty(SPListItem item)
	{
		object obj = item[ProjectPolicyFieldNames.ProjectCreateDate];
		return (DateTime)obj;
	}

	internal static DateTime? GetDateTimeFieldValue(SPListItem item, string fieldName)
	{
		DateTime? result = null;
		object obj = item[fieldName];
		if (obj != null)
		{
			result = (DateTime)obj;
		}
		return result;
	}

	internal static DateTime? GetProjectCloseDateProperty(SPListItem item)
	{
		return GetDateTimeFieldValue(item, ProjectPolicyFieldNames.ProjectCloseDate);
	}

	internal static DateTime? GetProjectExpirationDateProperty(SPListItem item)
	{
		return GetDateTimeFieldValue(item, ProjectPolicyFieldNames.ProjectExpirationDate);
	}

	internal static bool GetProjectIsClosedProperty(SPListItem item)
	{
		object obj = item[ProjectPolicyFieldNames.ProjectIsClosed];
		return (bool)obj;
	}

	internal static int GetProjectNumberOfPostpone(SPListItem item)
	{
		object obj = item[ProjectPolicyFieldNames.ProjectNumberOfPostpone];
		return (int)obj;
	}

	internal static string GetProjectTeamMailBoxId(SPListItem item)
	{
		return item[ProjectPolicyFieldNames.ProjectTeamMailBoxId] as string;
	}

	internal static Guid GetProjectTeamMailBoxWorkItemId(SPListItem item)
	{
		string g = item[ProjectPolicyFieldNames.ProjectTeamMailBoxWorkItemId] as string;
		return new Guid(g);
	}

	internal static void UpdateProjectPolicyItemOnProjectPolicyChange(SPWeb web, SPListItem item, ProjectPolicy projectPolicy)
	{
		bool flag = false;
		DateTime? projectCloseDateProperty = GetProjectCloseDateProperty(item);
		DateTime? projectExpirationDateProperty = GetProjectExpirationDateProperty(item);
		bool projectIsClosedProperty = GetProjectIsClosedProperty(item);
		int projectNumberOfPostpone = GetProjectNumberOfPostpone(item);
		DateTime projectCreateDateProperty = GetProjectCreateDateProperty(item);
		DateTime dateTime = (projectIsClosedProperty ? projectCloseDateProperty.Value : DateTime.MinValue);
		DateTime? dateTime2 = projectCloseDateProperty;
		DateTime? dateTime3 = projectExpirationDateProperty;
		if (projectPolicy.CloseDeleteOption == ProjectClosureDeletionOption.CloseDelete || projectPolicy.CloseDeleteOption == ProjectClosureDeletionOption.Workflow)
		{
			if (!projectIsClosedProperty)
			{
				dateTime = ProjectPolicy.ComputeNextDate(projectCreateDateProperty, projectPolicy.NumberOfTimePeriodOnClose, projectPolicy.TimePeriodOnClose);
				dateTime2 = dateTime;
				flag |= projectCloseDateProperty != dateTime2;
				item[ProjectPolicyFieldNames.ProjectCloseDate] = dateTime2;
			}
			dateTime3 = ProjectPolicy.ComputeNextDate(dateTime, projectPolicy.NumberOfTimePeriodOnDelete, projectPolicy.TimePeriodOnDelete);
			flag |= projectExpirationDateProperty != dateTime3;
			item[ProjectPolicyFieldNames.ProjectExpirationDate] = dateTime3;
		}
		else if (projectPolicy.CloseDeleteOption == ProjectClosureDeletionOption.Delete)
		{
			if (!projectIsClosedProperty)
			{
				dateTime2 = null;
				flag |= projectCloseDateProperty.HasValue;
				item[ProjectPolicyFieldNames.ProjectCloseDate] = null;
			}
			dateTime3 = ((projectPolicy.FieldNameOnDelete == ProjectPolicyFieldNames.ProjectCreateDate) ? new DateTime?(ProjectPolicy.ComputeNextDate(projectCreateDateProperty, projectPolicy.NumberOfTimePeriodOnDelete, projectPolicy.TimePeriodOnDelete)) : ((!projectIsClosedProperty) ? ((DateTime?)null) : new DateTime?(ProjectPolicy.ComputeNextDate(dateTime, projectPolicy.NumberOfTimePeriodOnDelete, projectPolicy.TimePeriodOnDelete))));
			flag |= projectExpirationDateProperty != dateTime3;
			item[ProjectPolicyFieldNames.ProjectExpirationDate] = dateTime3;
		}
		else
		{
			if (!projectIsClosedProperty)
			{
				dateTime2 = null;
				flag |= projectCloseDateProperty.HasValue;
				item[ProjectPolicyFieldNames.ProjectCloseDate] = null;
			}
			dateTime3 = null;
			flag |= projectExpirationDateProperty.HasValue;
			item[ProjectPolicyFieldNames.ProjectExpirationDate] = null;
		}
		if (projectNumberOfPostpone != 0)
		{
			item[ProjectPolicyFieldNames.ProjectNumberOfPostpone] = 0;
			flag = true;
		}
		if (flag)
		{
			item.Update();
		}
		ProjectPolicy.UpdateWebProperties(web, (!dateTime2.HasValue) ? DateTime.MinValue : dateTime2.Value, (!dateTime3.HasValue) ? DateTime.MinValue : dateTime3.Value, projectIsClosedProperty, projectPolicy.Name, projectPolicy.ContentTypeId.ToString());
	}

	internal static void UpdateProjectPolicyItemsOnProjectPolicyChange(SPSite site, ProjectPolicy projectPolicy)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		Guid siteId = site.ID;
		Guid siteSubscriptionId = ProjectPolicyTeamMailBoxActionTimerJobUtility.GetSiteSubscriptionId(site);
		SPList projectPolicyItemList = GetProjectPolicyItemList(site);
		SPContentTypeId ctid = projectPolicy.ContentTypeId;
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(projectPolicyItemList, delegate(SPListItem item)
		{
			if (item.ContentTypeId.IsChildOf(ctid))
			{
				Guid projectWebGuidProperty = GetProjectWebGuidProperty(item);
				try
				{
					using SPWeb web = site.OpenWeb(projectWebGuidProperty);
					UpdateProjectPolicyItemOnProjectPolicyChange(web, item, projectPolicy);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7222412u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Fail to update project policy item on web: {0}, site: {1}, tenant: {2}. Exception: {3}", projectWebGuidProperty.ToString(), siteId.ToString(), siteSubscriptionId.ToString(), ex);
				}
			}
		}, null);
	}

	internal static bool IsProjectPolicyInUse(SPList projectPolicyItemList, ProjectPolicy projectPolicy)
	{
		SPContentTypeId ctid = projectPolicy.ContentTypeId;
		bool isInUse = false;
		ContentIterator ci = new ContentIterator();
		ci.ProcessListItems(projectPolicyItemList, delegate(SPListItem item)
		{
			if (item.ContentTypeId.IsChildOf(ctid))
			{
				isInUse = true;
				ci.Cancel = true;
			}
		}, null);
		return isInUse;
	}

	internal static void CloseProjectItems(SPSite site, SPList projectPolicyItemList)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		ContentIterator contentIterator = new ContentIterator();
		DateTime now = DateTime.Now;
		Guid siteId = site.ID;
		Guid siteSubscriptionId = ProjectPolicyTeamMailBoxActionTimerJobUtility.GetSiteSubscriptionId(site);
		contentIterator.ProcessListItems(projectPolicyItemList, delegate(SPListItem item)
		{
			DateTime? projectCloseDateProperty = GetProjectCloseDateProperty(item);
			bool projectIsClosedProperty = GetProjectIsClosedProperty(item);
			if (projectCloseDateProperty.HasValue && DateTime.Compare(projectCloseDateProperty.Value, now) <= 0 && !projectIsClosedProperty)
			{
				item[ProjectPolicyFieldNames.ProjectIsClosed] = true;
				Guid projectWebGuidProperty = GetProjectWebGuidProperty(item);
				try
				{
					using SPWeb sPWeb = site.OpenWeb(projectWebGuidProperty);
					string teamMailBoxId = string.Empty;
					if (ProjectPolicyTeamMailBoxActionTimerJobUtility.TryGetTeamMailBoxId(sPWeb, out teamMailBoxId))
					{
						string url = sPWeb.Url;
						string currentPayLoad = ProjectPolicyTeamMailBoxActionTimerJobUtility.TeamMailBoxIdToPayLoad(url, teamMailBoxId);
						ProjectPolicyTeamMailBoxActionWorkItem pptmbawi = new ProjectPolicyTeamMailBoxActionWorkItem(ProjectPolicyTeamMailBoxActionOption.CloseTeamMailBox, 0, projectWebGuidProperty, siteId, siteSubscriptionId, currentPayLoad);
						Guid guid = ProjectPolicyTeamMailBoxActionTimerJobUtility.SubmitTeamMailBoxWorkItem(site, pptmbawi);
						ULS.SendTraceTag(1385819u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully submit a timer job with id {0} to close the Team Mail Box associated with the web at {1}.", guid, url);
						item[ProjectPolicyFieldNames.ProjectTeamMailBoxWorkItemId] = guid;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7222413u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Fail to get project team mailbox work item in web: {0}, site: {1}, tenant: {2}. Exception: {3}", projectWebGuidProperty.ToString(), siteId.ToString(), siteSubscriptionId.ToString(), ex);
					return;
				}
				item.Update();
			}
		}, null);
	}

	internal static void CloseProject(SPWeb web, SPListItem item)
	{
		if (!GetProjectIsClosedProperty(item))
		{
			DateTime now = DateTime.Now;
			item[ProjectPolicyFieldNames.ProjectCloseDate] = now;
			item[ProjectPolicyFieldNames.ProjectIsClosed] = true;
			SPContentType contentType = item.ContentType;
			ProjectPolicy projectPolicy = ProjectPolicy.GetProjectPolicy(contentType);
			DateTime dateTime = DateTime.MaxValue;
			int projectNumberOfPostpone = GetProjectNumberOfPostpone(item);
			if (projectPolicy.CloseDeleteOption != ProjectClosureDeletionOption.NoCloseDelete && projectPolicy.FieldNameOnDelete == ProjectPolicyFieldNames.ProjectCloseDate && projectNumberOfPostpone == 0)
			{
				dateTime = ProjectPolicy.ComputeNextDate(now, projectPolicy.NumberOfTimePeriodOnDelete, projectPolicy.TimePeriodOnDelete);
				item[ProjectPolicyFieldNames.ProjectExpirationDate] = dateTime;
			}
			string teamMailBoxId = string.Empty;
			if (ProjectPolicyTeamMailBoxActionTimerJobUtility.TryGetTeamMailBoxId(web, out teamMailBoxId))
			{
				SPSite site = web.Site;
				Guid iD = site.ID;
				Guid iD2 = web.ID;
				string url = web.Url;
				Guid siteSubscriptionId = ProjectPolicyTeamMailBoxActionTimerJobUtility.GetSiteSubscriptionId(site);
				string currentPayLoad = ProjectPolicyTeamMailBoxActionTimerJobUtility.TeamMailBoxIdToPayLoad(url, teamMailBoxId);
				ProjectPolicyTeamMailBoxActionWorkItem pptmbawi = new ProjectPolicyTeamMailBoxActionWorkItem(ProjectPolicyTeamMailBoxActionOption.CloseTeamMailBox, 0, iD2, iD, siteSubscriptionId, currentPayLoad);
				Guid guid = ProjectPolicyTeamMailBoxActionTimerJobUtility.SubmitTeamMailBoxWorkItemInElevatedMode(iD, pptmbawi);
				ULS.SendTraceTag(1385820u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully submit a timer job with id {0} to close the Team Mail Box associated with the web at {1}.", guid, url);
				item[ProjectPolicyFieldNames.ProjectTeamMailBoxWorkItemId] = guid;
			}
			CmsSecurityUtilities.RunWithAllowUnsafeUpdates(web.Site.RootWeb, delegate
			{
				item.Update();
			});
			ProjectPolicy.UpdateWebProperties(web, now, dateTime, isClosed: true);
			if (projectPolicy.CloseToReadOnly && web.IsRootWeb)
			{
				ProjectPolicy.LockSiteAsArchived(web.Site);
			}
		}
	}

	internal static void OpenProject(SPWeb web, SPListItem item)
	{
		if (!GetProjectIsClosedProperty(item))
		{
			return;
		}
		SPContentType contentType = item.ContentType;
		ProjectPolicy projectPolicy = ProjectPolicy.GetProjectPolicy(contentType);
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		SPListItem currentItem = null;
		bool flag = false;
		try
		{
			if (projectPolicy.CloseToReadOnly && web.IsRootWeb && web.Site.Archived)
			{
				ProjectPolicy.UnlockArchivedSite(web.Site);
				flag = true;
			}
			if (flag)
			{
				sPSite = new SPSite(web.Site.ID);
				sPWeb = sPSite.OpenWeb(web.ID);
				SPList projectPolicyItemList = GetProjectPolicyItemList(sPSite);
				currentItem = GetProjectPolicyItemWithProjectWebGuid(projectPolicyItemList, sPWeb.ID);
			}
			else
			{
				sPWeb = web;
				currentItem = item;
			}
			currentItem[ProjectPolicyFieldNames.ProjectCloseDate] = null;
			currentItem[ProjectPolicyFieldNames.ProjectIsClosed] = false;
			DateTime deleteDate = DateTime.MaxValue;
			if (projectPolicy.CloseDeleteOption != ProjectClosureDeletionOption.NoCloseDelete && projectPolicy.FieldNameOnDelete == ProjectPolicyFieldNames.ProjectCloseDate)
			{
				deleteDate = DateTime.MinValue;
				currentItem[ProjectPolicyFieldNames.ProjectExpirationDate] = null;
				currentItem[ProjectPolicyFieldNames.ProjectNumberOfPostpone] = 0;
			}
			Expiration.ClearRetentionInformation(currentItem);
			string teamMailBoxId = string.Empty;
			if (ProjectPolicyTeamMailBoxActionTimerJobUtility.TryGetTeamMailBoxId(sPWeb, out teamMailBoxId))
			{
				SPSite site = sPWeb.Site;
				Guid iD = site.ID;
				Guid iD2 = sPWeb.ID;
				string url = sPWeb.Url;
				Guid siteSubscriptionId = ProjectPolicyTeamMailBoxActionTimerJobUtility.GetSiteSubscriptionId(site);
				string currentPayLoad = ProjectPolicyTeamMailBoxActionTimerJobUtility.TeamMailBoxIdToPayLoad(url, teamMailBoxId);
				ProjectPolicyTeamMailBoxActionWorkItem pptmbawi = new ProjectPolicyTeamMailBoxActionWorkItem(ProjectPolicyTeamMailBoxActionOption.OpenTeamMailBox, 0, iD2, iD, siteSubscriptionId, currentPayLoad);
				Guid guid = ProjectPolicyTeamMailBoxActionTimerJobUtility.SubmitTeamMailBoxWorkItemInElevatedMode(iD, pptmbawi);
				ULS.SendTraceTag(1385821u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully submit a timer job with id {0} to open the Team Mail Box associated with the web at {1}.", guid, url);
				currentItem[ProjectPolicyFieldNames.ProjectTeamMailBoxWorkItemId] = guid;
			}
			CmsSecurityUtilities.RunWithAllowUnsafeUpdates(sPWeb.Site.RootWeb, delegate
			{
				currentItem.Update();
			});
			ProjectPolicy.UpdateWebProperties(sPWeb, DateTime.MinValue, deleteDate, isClosed: false);
		}
		finally
		{
			if (flag)
			{
				sPWeb?.Close();
				sPSite?.Close();
			}
		}
	}

	internal static void PostponeProject(SPWeb web, SPListItem item)
	{
		DateTime? projectExpirationDateProperty = GetProjectExpirationDateProperty(item);
		if (!projectExpirationDateProperty.HasValue)
		{
			return;
		}
		SPContentType contentType = item.ContentType;
		ProjectPolicy projectPolicy = ProjectPolicy.GetProjectPolicy(contentType);
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		SPListItem currentItem = null;
		bool flag = false;
		try
		{
			if (projectPolicy.CloseToReadOnly && web.IsRootWeb && web.Site.Archived)
			{
				ProjectPolicy.UnlockArchivedSite(web.Site);
				flag = true;
			}
			if (flag)
			{
				sPSite = new SPSite(web.Site.ID);
				sPWeb = sPSite.OpenWeb(web.ID);
				SPList projectPolicyItemList = GetProjectPolicyItemList(sPSite);
				currentItem = GetProjectPolicyItemWithProjectWebGuid(projectPolicyItemList, sPWeb.ID);
			}
			else
			{
				sPWeb = web;
				currentItem = item;
			}
			DateTime dateTime = ProjectPolicy.ComputeNextDate(projectExpirationDateProperty.Value, projectPolicy.NumberOfTimePeriodOnPostpone, projectPolicy.TimePeriodOnPostpone);
			bool projectIsClosedProperty = GetProjectIsClosedProperty(currentItem);
			int projectNumberOfPostpone = GetProjectNumberOfPostpone(currentItem);
			currentItem[ProjectPolicyFieldNames.ProjectExpirationDate] = dateTime;
			currentItem[ProjectPolicyFieldNames.ProjectNumberOfPostpone] = projectNumberOfPostpone + 1;
			CmsSecurityUtilities.RunWithAllowUnsafeUpdates(sPWeb.Site.RootWeb, delegate
			{
				currentItem.Update();
			});
			ProjectPolicy.UpdateWebProperties(sPWeb, DateTime.MaxValue, dateTime, projectIsClosedProperty);
			if (flag)
			{
				ProjectPolicy.LockSiteAsArchived(sPSite);
			}
		}
		finally
		{
			if (flag)
			{
				sPWeb?.Close();
				sPSite?.Close();
			}
		}
	}
}
