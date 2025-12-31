using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SiteProvisioning;

[Guid("C3DDD307-92C1-4109-B6B0-C49DD9D62931")]
internal sealed class SiteMasterProvisioningManager : Microsoft.Office.Server.SiteProvisioning.BaseSiteProvisioningManager
{
	private Microsoft.Office.Server.SiteProvisioning.SiteMasterProvisioningContext provCtx;

	internal SiteMasterProvisioningManager(string webTemplate, int lcid, int compatibilityLevel, SPContentDatabase contentDatabase, Uri rootSiteUri)
	{
		provCtx = new Microsoft.Office.Server.SiteProvisioning.SiteMasterProvisioningContext();
		provCtx.WebTemplate = webTemplate;
		provCtx.Lcid = lcid;
		provCtx.CompatibilityLevel = compatibilityLevel;
		provCtx.ContentDatabaseId = contentDatabase.Id;
		provCtx.ManagerType = GetType();
		provCtx.RootSiteUri = rootSiteUri;
	}

	internal SiteMasterProvisioningManager(Microsoft.Office.Server.SiteProvisioning.SiteMasterProvisioningContext provCtx)
	{
		this.provCtx = provCtx;
	}

	internal override void CreateSite()
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("SiteMasterProvisioningManager:CreateSite", TaggingUtilities.ReserveTag(8717965u), TaggingUtilities.ReserveTag(8717966u), TaggingUtilities.ReserveTag(8717967u), SPLogType.Engagement, new Dictionary<string, object>
		{
			{
				"managerType",
				GetType().GUID
			},
			{
				"workItemId",
				(provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null
			}
		});
		LogProvisioningStart();
		try
		{
			RunPreProvisioningGeneralTasks();
			provCtx.ContentDatabase.EnsureSiteMasterExists(provCtx.WebTemplate, checked((uint)provCtx.Lcid), provCtx.CompatibilityLevel);
			LogProvisioningSuccess();
		}
		catch (Exception e)
		{
			LogProvisioningFailure(monitor, e);
			throw;
		}
	}

	internal void EnqueueWorkItem()
	{
		Guid workItemType = Guid.Empty;
		try
		{
			RunPreEnqueueingGeneralTasks();
			Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.AddWorkItem(provCtx, isInteractive: false, out workItemType);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(8717968u, ULSCat.msoulscat_SiteProvisioning, ex, "SiteMasterProvisioningManager.EnqueueWorkItem failure for owner '{0}' for prov manager: ({1}) '{2}'", (provCtx != null) ? provCtx.Owner : string.Empty, GetType().GUID, GetType().Name);
			throw;
		}
	}

	private void RunPreEnqueueingGeneralTasks()
	{
		provCtx.ManagerType = InitManagerType();
		provCtx.Owner = InitOwner();
		provCtx.DesiredAbsoluteUri = InitDesiredAbsoluteUri();
	}

	private void RunPreProvisioningGeneralTasks()
	{
		provCtx.ContentDatabase = InitContentDatabase();
	}

	private SPContentDatabase InitContentDatabase()
	{
		SPSite sPSite = (provCtx.RootSite = new SPSite(provCtx.RootSiteUri.ToString()));
		using (sPSite)
		{
			SPContentDatabase sPContentDatabase = provCtx.RootSite.WebApplication.ContentDatabases[provCtx.ContentDatabaseId];
			if (sPContentDatabase == null)
			{
				ULS.SendTraceTag(8717969u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "No content database could be found. This could be because the farm is going through an upgrade");
				throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.NoContentDatabaseAvailable);
			}
			return sPContentDatabase;
		}
	}

	private Type InitManagerType()
	{
		return GetType();
	}

	private string InitOwner()
	{
		return "SHAREPOINT\\System";
	}

	private Uri InitDesiredAbsoluteUri()
	{
		string additionalNodes = string.Format(CultureInfo.InvariantCulture, "/{0}-{1}-{2}-{3}", provCtx.CompatibilityLevel, provCtx.Lcid, provCtx.ContentDatabaseId, provCtx.WebTemplate);
		return new Uri(SPUrlUtility.CombineUrl(provCtx.RootSiteUri.OriginalString, additionalNodes));
	}

	private void LogProvisioningStart()
	{
		DateTime utcNow = DateTime.UtcNow;
		bool flag = provCtx.TimerJobContext != null;
		double num = (flag ? utcNow.Subtract(provCtx.TimerJobContext.WorkItem.Created).TotalSeconds : 0.0);
		if (num < 0.0)
		{
			num = 0.0;
		}
		ULS.SendTraceTag(8717970u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[START]SiteMasterProvisioningManager:CreateSite started for user: ({0}) on timer ({1}) guid ({2}) on content db ({3}) ({4}). This item was in the queue for current(UTC'{5}') - Created(UTC'{6}') = ({7}) seconds. DeliveryTime(UTC'{8}'). retry attempt {9} workitem Id: [{10}] for prov manager: ({11}) '{12}' for CL [{13}], LCID [{14}], and template [{15}]", provCtx.Owner, flag ? provCtx.TimerJobContext.DisplayName : null, flag ? provCtx.TimerJobContext.WorkItem.Type.ToString() : null, (provCtx.ContentDatabase != null) ? provCtx.ContentDatabase.Name : null, (provCtx.ContentDatabase != null) ? provCtx.ContentDatabase.Id.ToString() : null, utcNow, flag ? provCtx.TimerJobContext.WorkItem.Created : utcNow, num, flag ? provCtx.TimerJobContext.WorkItem.DeliveryDate : utcNow, provCtx.RetryCount, flag ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name, provCtx.CompatibilityLevel, provCtx.Lcid, provCtx.WebTemplate);
	}

	private void LogProvisioningFailure(SPReliabilityMonitor monitor, Exception e)
	{
		bool flag = provCtx.TimerJobContext != null;
		if (provCtx.RetryCount == 4)
		{
			monitor.UnexpectedFailure(e);
		}
		else
		{
			monitor.ExpectedFailure(0u, e);
		}
		ULS.PerfmonIncrement(PCID.ProcessWorkItemFailure, 1L);
		ULS.SendTraceTag(8717971u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "[FAIL]SiteMasterProvisioningManager.CreateSite: Exception creating site for: '{0}' failed on retry attempt: {2} on Queue: [{3}], workitem Id: [{4}], site: [{5}], UserId: [{6}], prov manager: ({7}) '{8}' for CL [{9}], LCID [{10}], and template [{11}]. Error Message: {1}", provCtx.Owner, e.ToString(), provCtx.RetryCount, flag ? provCtx.TimerJobContext.WorkItem.Type.ToString() : null, flag ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, provCtx.RootSiteUri, flag ? provCtx.TimerJobContext.WorkItem.UserId : (-1), GetType().GUID, GetType().Name, provCtx.CompatibilityLevel, provCtx.Lcid, provCtx.WebTemplate);
	}

	private void LogProvisioningSuccess()
	{
		bool flag = provCtx.TimerJobContext != null;
		ULS.SendTraceTag(8717972u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[SUCCESS]SiteMasterProvisioningManager.CreateSite successful for user: ({0}) on timer ({1}) guid ({2}) on content db ({3}) ({4}) on retry attempt: {5}, site: ({6}) workitem Id: [{7}] prov manager: ({8}) '{9}' for CL [{10}], LCID [{11}], and template [{12}]", provCtx.Owner, flag ? provCtx.TimerJobContext.DisplayName : null, flag ? provCtx.TimerJobContext.WorkItem.Type.ToString() : null, (provCtx.ContentDatabase != null) ? provCtx.ContentDatabase.Name : null, (provCtx.ContentDatabase != null) ? provCtx.ContentDatabase.Id.ToString() : null, provCtx.RetryCount, null, flag ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name, provCtx.CompatibilityLevel, provCtx.Lcid, provCtx.WebTemplate);
	}
}
