using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Handles the synchronization of user profile data in the Microsoft SharePoint Foundation user information list on each site, and the synchronization of SharePoint Foundation members' group membership in the user profile memberships. Do not use this class directly from your code; instead, use stsadm.exe.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class WSSProfileSynch
{
	/// <summary>Handles the synchronization of user profile data in a Web Application. Do not use this member directly from your code; instead, use stsadm.exe.</summary>
	/// <param name="wa">The Internet Information Services (IIS) load-balanced Web application that is installed on the server farm.</param>
	public static void SynchronizeWebApplication(SPWebApplication wa)
	{
		if (wa == null)
		{
			throw new ArgumentNullException("wa");
		}
		foreach (SPContentDatabase contentDatabase in wa.ContentDatabases)
		{
			SynchronizeContentDatabase(contentDatabase);
		}
	}

	/// <summary>Handles the synchronization of user profile data in the content database. Do not use this member directly from your code; instead, use stsadm.exe.</summary>
	/// <param name="cdb">The content database in the Windows SharePoint Services deployment.</param>
	[Obsolete("This method is spelled wrong. Use SynchronizeContentDatabase instead")]
	public static void SynchronizeContentDatabse(SPContentDatabase cdb)
	{
		SynchronizeContentDatabase(cdb);
	}

	public static void SynchronizeContentDatabase(SPContentDatabase cdb)
	{
		if (cdb == null)
		{
			throw new ArgumentNullException("cdb");
		}
		try
		{
			string[] excludedAccountsRegexStrings = null;
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(cdb.WebApplication);
			if (proxy != null)
			{
				Microsoft.Office.Server.UserProfiles.WSSProfileSyncJob job = proxy.GetJob<Microsoft.Office.Server.UserProfiles.WSSProfileSyncJob>();
				if (job != null)
				{
					excludedAccountsRegexStrings = job.ExcludedAccountsRegex;
				}
			}
			Microsoft.Office.Server.UserProfiles.ContentDBSynchronizer contentDBSynchronizer = new Microsoft.Office.Server.UserProfiles.ContentDBSynchronizer(Microsoft.Office.Server.UserProfiles.LogObj.ELogType.OMLog, cdb, null, Microsoft.Office.Server.UserProfiles.SyncType.WssSync, null, excludedAccountsRegexStrings);
			contentDBSynchronizer.SynchContentDB();
		}
		catch (Microsoft.Office.Server.UserProfiles.ProfileSynchronizationInternalException ex)
		{
			ULS.SendTraceTag(791575u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OM call to SynchronizeContentDatabase failed with the following exception: {0}.", ex.ToString());
			throw new ProfileSynchronizationException(StringResourceManager.GetString("Exception_WSSSynchJob_cs2"));
		}
	}

	/// <summary>Schedules a full synchronization of user profile data in the database with those in the Windows SharePoint Services user information list on each site. Do not use this member directly from your code; instead, use stsadm.exe.</summary>
	/// <param name="site">A collection of sites in a Web application, including a top-level Web site and its subsites.</param>
	public static void ScheduleSiteForFullSynchronization(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.ContentDatabase == null)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_WSSSynchJob_NullContentDBonSiteParam"), "site");
		}
		List<Guid> list = new List<Guid>();
		list.Add(site.ID);
		site.ContentDatabase.AddSitesToUserSyncQueue(forceSync: true, list);
	}

	public static void ClearSyncDataForContentDatabase(SPContentDatabase cdb)
	{
		if (cdb == null)
		{
			throw new ArgumentNullException("cdb");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(cdb.WebApplication);
		ClearSyncDataForContentDatabase(cdb, proxy);
	}

	internal static void ClearSyncDataForContentDatabase(SPContentDatabase cdb, Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
	{
		cdb.LastProfileSyncTime = DateTime.MinValue;
		cdb.LastProfileSyncChangeToken = string.Empty;
		cdb.LastSweepSyncChangeToken = string.Empty;
	}
}
