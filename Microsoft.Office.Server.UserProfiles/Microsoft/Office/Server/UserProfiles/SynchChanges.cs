using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class SynchChanges
{
	private bool m_bValidDictionaries;

	private string m_strCurrentFirstChangeToken;

	private Dictionary<Guid, List<SPChange>> m_dictChangesUser;

	private Dictionary<Guid, List<SPChange>> m_dictChangesMembership;

	private Dictionary<Guid, List<SPChange>> m_dictRestoreSites;

	private SPChangeToken m_lastChangeToken;

	private SPContentDatabase m_cdb;

	private Microsoft.Office.Server.UserProfiles.LogObj m_logObj;

	internal bool ChangesValid => m_bValidDictionaries;

	internal SPChangeToken LastChangeToken => m_lastChangeToken;

	internal Dictionary<Guid, List<SPChange>>.KeyCollection UserSynchSites => m_dictChangesUser.Keys;

	internal SynchChanges(Microsoft.Office.Server.UserProfiles.LogObj logObj, SPContentDatabase cdb, SPChangeToken lastChangeToken)
	{
		m_lastChangeToken = lastChangeToken;
		m_cdb = cdb;
		m_logObj = logObj;
	}

	private Dictionary<Guid, List<SPChange>> ChangeDictionaryFromChangeQuery(SPChangeQuery query, bool bEliminateNonActivateUserUpdates)
	{
		Dictionary<Guid, List<SPChange>> dictionary = new Dictionary<Guid, List<SPChange>>(1000);
		foreach (SPChange item in AllCDBChangesFromQuery(query))
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(1869178223u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Found change {0} (elminateNonActive = {1})", item.ChangeToken, bEliminateNonActivateUserUpdates ? "true" : "false");
			}
			if (!bEliminateNonActivateUserUpdates || !(item is SPChangeUser { Activate: false }))
			{
				if (!dictionary.ContainsKey(item.SiteId))
				{
					dictionary.Add(item.SiteId, new List<SPChange>());
				}
				dictionary[item.SiteId].Add(item);
			}
		}
		return dictionary;
	}

	private IEnumerable<SPChange> AllCDBChangesFromQuery(SPChangeQuery query)
	{
		return AllCDBChangesFromQuery(m_logObj, m_cdb, query);
	}

	private static List<SPChange> GetFullChangeListForSite(SPSite site, SPChangeQuery query)
	{
		List<SPChange> list = new List<SPChange>();
		SPChangeCollection changes;
		while ((changes = site.GetChanges(query)) != null && changes.Count > 0)
		{
			foreach (SPChange item in changes)
			{
				list.Add(item);
			}
			if (changes.Count == 0)
			{
				break;
			}
			query.ChangeTokenStart = changes.LastChangeToken;
		}
		return list;
	}

	private static SPChangeQuery GetRestoreQuery(SPChangeToken changeFirst, SPChangeToken changeLast)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: false);
		sPChangeQuery.ChangeTokenStart = changeFirst;
		sPChangeQuery.ChangeTokenEnd = changeLast;
		sPChangeQuery.Restore = true;
		return sPChangeQuery;
	}

	private static SPChangeQuery GetUserQuery(SPChangeToken firstChange, SPChangeToken lastChange)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: false, AllChangeTypes: false);
		sPChangeQuery.ChangeTokenStart = firstChange;
		sPChangeQuery.ChangeTokenEnd = lastChange;
		sPChangeQuery.User = true;
		sPChangeQuery.Update = true;
		sPChangeQuery.Add = true;
		return sPChangeQuery;
	}

	private static SPChangeQuery GetMembershipQuery(SPChangeToken firstChange, SPChangeToken lastChange)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: false, AllChangeTypes: false);
		sPChangeQuery.ChangeTokenStart = firstChange;
		sPChangeQuery.ChangeTokenEnd = lastChange;
		sPChangeQuery.Group = true;
		sPChangeQuery.GroupMembershipAdd = true;
		sPChangeQuery.GroupMembershipDelete = true;
		sPChangeQuery.Group = true;
		sPChangeQuery.Delete = true;
		sPChangeQuery.Web = true;
		sPChangeQuery.Delete = true;
		sPChangeQuery.Web = true;
		sPChangeQuery.Update = true;
		sPChangeQuery.Add = true;
		return sPChangeQuery;
	}

	internal static IEnumerable<SPChange> AllCDBChangesFromQuery(Microsoft.Office.Server.UserProfiles.LogObj logObj, SPContentDatabase cdb, SPChangeQuery query)
	{
		while (true)
		{
			SPChangeCollection changes;
			SPChangeCollection chcol = (changes = cdb.GetChanges(query));
			if (changes == null || chcol.Count <= 0)
			{
				break;
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(1869178224u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", logObj.FormattedLog("Processing batch of {0} changes.", chcol.Count));
			}
			foreach (SPChange item in chcol)
			{
				yield return item;
			}
			if (chcol.Count != 0)
			{
				query.ChangeTokenStart = chcol.LastChangeToken;
				continue;
			}
			break;
		}
	}

	private void InvalidateChanges()
	{
		m_bValidDictionaries = false;
		m_dictChangesUser = null;
		m_dictChangesMembership = null;
		m_dictRestoreSites = null;
	}

	internal void EnsureChanges(string strFirstChangeToken, bool bSweepSynch, bool ignoreIsActive)
	{
		if (m_strCurrentFirstChangeToken == strFirstChangeToken)
		{
			return;
		}
		m_strCurrentFirstChangeToken = strFirstChangeToken;
		if (string.IsNullOrEmpty(m_strCurrentFirstChangeToken))
		{
			InvalidateChanges();
			return;
		}
		try
		{
			SPChangeToken sPChangeToken = new SPChangeToken(m_strCurrentFirstChangeToken);
			m_dictChangesUser = ChangeDictionaryFromChangeQuery(GetUserQuery(sPChangeToken, m_lastChangeToken), !ignoreIsActive);
			if (!bSweepSynch)
			{
				m_dictChangesMembership = ChangeDictionaryFromChangeQuery(GetMembershipQuery(sPChangeToken, m_lastChangeToken), bEliminateNonActivateUserUpdates: false);
				m_dictRestoreSites = ChangeDictionaryFromChangeQuery(GetRestoreQuery(sPChangeToken, m_lastChangeToken), bEliminateNonActivateUserUpdates: false);
			}
			m_bValidDictionaries = true;
		}
		catch (Exception ex)
		{
			InvalidateChanges();
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High))
			{
				ULS.SendTraceTag(1869178225u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", m_logObj.FormattedLog("Exception creating user and/or membership change collection for ContentDB - most likely due to falling off the end of the change log (ContentDB restore?).  In sweep sync this will result in a no-op, otherwise this will result in a full sync.  Exception follows: {0}", ex.ToString()));
			}
		}
	}

	internal void ChangesForSite(Guid siteID, out List<SPChange> changesUser, out List<SPChange> changesMembership)
	{
		if (!ChangesValid)
		{
			throw new Microsoft.Office.Server.UserProfiles.ProfileSynchronizationInternalException(StringResourceManager.GetString("Exception_WSSSynchJob_cs5"));
		}
		if (m_dictChangesUser == null || !m_dictChangesUser.TryGetValue(siteID, out changesUser))
		{
			changesUser = null;
		}
		if (m_dictChangesMembership == null || !m_dictChangesMembership.TryGetValue(siteID, out changesMembership))
		{
			changesMembership = null;
		}
	}

	internal bool SiteWasRestored(Guid siteID)
	{
		if (!ChangesValid)
		{
			throw new Microsoft.Office.Server.UserProfiles.ProfileSynchronizationInternalException(StringResourceManager.GetString("Exception_WSSSynchJob_cs6"));
		}
		return m_dictRestoreSites.ContainsKey(siteID);
	}

	internal bool SiteWasRestored(SPSite site, SPChangeToken changeFirst)
	{
		try
		{
			SPChangeCollection changes = site.GetChanges(GetRestoreQuery(changeFirst, m_lastChangeToken));
			return changes.Count > 0;
		}
		catch (Exception ex)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(1869178226u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Exception creating user and/or membership change collection for site - most likely due to falling off the end of the change log (repeated failure to sync this site incrementally?).  Will do full synchronization.  Exception follows: {0}", ex.ToString()));
			}
			return true;
		}
	}

	internal bool ChangesForSite(SPSite site, SPChangeToken changeFirst, out List<SPChange> changesUser, out List<SPChange> changesMembership)
	{
		try
		{
			changesUser = GetFullChangeListForSite(site, GetUserQuery(changeFirst, m_lastChangeToken));
			changesMembership = GetFullChangeListForSite(site, GetMembershipQuery(changeFirst, m_lastChangeToken));
			return true;
		}
		catch (Exception ex)
		{
			changesUser = null;
			changesMembership = null;
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(1869178227u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Exception creating user and/or membership change collection for site - most likely due to falling off the end of the change log (repeated failure to sync this site incrementally?).  Will do full synchronization.  Exception follows: {0}", ex.ToString()));
			}
			return false;
		}
	}
}
