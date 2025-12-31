using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlTypes;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.SocialData;

[Guid("C37CE218-63CE-469c-B54E-F83F7712A3CF")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class SocialDataMaintenanceJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	[Persisted]
	private DateTime m_LastTermMergeTime = (DateTime)SqlDateTime.MinValue;

	[Persisted]
	private DateTime m_LastTagCloudsRefreshTime = (DateTime)SqlDateTime.MinValue;

	[Persisted]
	private DateTime m_LastRatingsAveragesRefreshTime = (DateTime)SqlDateTime.MinValue;

	[Persisted]
	private DateTime m_LastSetRecrawlTime = (DateTime)SqlDateTime.MinValue;

	[Persisted]
	private bool m_O15NewSearchTermSetsMigrationRequired = true;

	public DateTime LastTermMergeTime
	{
		get
		{
			return m_LastTermMergeTime;
		}
		set
		{
			m_LastTermMergeTime = value;
		}
	}

	public DateTime LastTagCloudsRefreshTime
	{
		get
		{
			return m_LastTagCloudsRefreshTime;
		}
		set
		{
			m_LastTagCloudsRefreshTime = value;
		}
	}

	public DateTime LastRatingsAveragesRefreshTime
	{
		get
		{
			return m_LastRatingsAveragesRefreshTime;
		}
		set
		{
			m_LastRatingsAveragesRefreshTime = value;
		}
	}

	public DateTime LastSetRecrawlTime
	{
		get
		{
			return m_LastSetRecrawlTime;
		}
		set
		{
			m_LastSetRecrawlTime = value;
		}
	}

	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_SocialDataMaintenanceJobName");

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_SocialDataMaintenanceJobDescription");

	public override SPSchedule DefaultSchedule => Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.GetScheduleHourly(30);

	public SocialDataMaintenanceJob()
	{
	}

	internal SocialDataMaintenanceJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "SocialDataMaintenanceJob")
	{
	}

	public override void Execute()
	{
		try
		{
			ULS.SendTraceTag(1714975280u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Starting social data maintenance for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
			bool flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation);
			if (!flag)
			{
				MergeTerms();
				CompactChangeLogs();
				RefreshTagClouds();
			}
			bool flag2 = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.DeprecateSocialRatings);
			if (!flag2)
			{
				RefreshRatingsAverages();
			}
			if (!flag2 || !flag)
			{
				SetUsersForRecrawl();
			}
			MigrateSearchTermSets();
			ULS.SendTraceTag(1714975281u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Finished social data maintenance for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1714975282u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered error: {0}", ex);
		}
	}

	private void MergeTerms()
	{
		try
		{
			ULS.SendTraceTag(1714975283u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Starting Taxonomy Term merge for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
			DateTime dateTime = (DateTime)SqlDateTime.MaxValue;
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(base.UserProfileApplication);
			foreach (Guid partitionID in proxy.PartitionIDs)
			{
				DateTime dateTime2 = (DateTime)SqlDateTime.MinValue;
				Dictionary<Guid, Guid> dictionary = new Dictionary<Guid, Guid>();
				TaxonomySession taxonomySession = proxy.GetTaxonomySession(partitionID);
				foreach (TermStore termStore in taxonomySession.TermStores)
				{
					ChangedItemCollection changes = termStore.GetChanges(LastTermMergeTime, ChangedItemType.Term, ChangedOperationType.Merge);
					foreach (ChangedTerm item in changes)
					{
						Term term = termStore.GetTerm(item.Id);
						if (term != null)
						{
							dictionary.Add(item.Id, term.Id);
							if (dateTime2 < item.ChangedTime)
							{
								dateTime2 = item.ChangedTime;
							}
						}
					}
				}
				if (dictionary.Count != 0)
				{
					SocialTagManager socialTagManager = new SocialTagManager(proxy, partitionID);
					socialTagManager.MergeTerms(dictionary);
					if (dateTime > dateTime2)
					{
						dateTime = dateTime2;
					}
				}
			}
			if (dateTime < (DateTime)SqlDateTime.MaxValue)
			{
				LastTermMergeTime = dateTime;
			}
			ULS.SendTraceTag(1714975285u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Finished Taxonomy Term merge for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1714975286u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered error: {0}", ex);
		}
	}

	private void MigrateSearchTermSets()
	{
		if (!m_O15NewSearchTermSetsMigrationRequired)
		{
			return;
		}
		ULS.SendTraceTag(1852629u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Starting Search Term Sets Migration for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
		bool flag = true;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(base.UserProfileApplication);
		foreach (Guid partitionID in proxy.PartitionIDs)
		{
			try
			{
				TaxonomySession taxonomySession = proxy.GetTaxonomySession(partitionID);
				UserProfileManager userProfileManager = new UserProfileManager(proxy, partitionID);
				if (taxonomySession.TermStores.Count == 0)
				{
					flag = false;
				}
				foreach (TermStore termStore in taxonomySession.TermStores)
				{
					Group peopleGroup = null;
					string text = StringResourceManager.GetString("Groups_PeopleGroup");
					string text2 = "PeopleGroup_Migrating";
					if (TryRetrievePeopleGroup(termStore, ref peopleGroup, text, text2))
					{
						continue;
					}
					bool shouldRevert = false;
					termStore.RunWithElevation(ref shouldRevert);
					if (peopleGroup == null)
					{
						peopleGroup = termStore.CreateGroup(text2);
					}
					VerifyCreateTermSet(termStore, peopleGroup, StringResourceManager.GetString("TermSets_JobTitle"), SearchProvisionUtils.GlobalSearchPeopleTermSetGUID_JobTitle);
					VerifyCreateTermSet(termStore, peopleGroup, StringResourceManager.GetString("TermSets_Department"), SearchProvisionUtils.GlobalSearchPeopleTermSetGUID_Department);
					VerifyCreateTermSet(termStore, peopleGroup, StringResourceManager.GetString("TermSets_Location"), SearchProvisionUtils.GlobalSearchPeopleTermSetGUID_Location);
					termStore.CommitAll();
					try
					{
						UserProfile userProfile = null;
						IEnumerator enumerator3 = userProfileManager.GetEnumerator();
						while (enumerator3.MoveNext())
						{
							userProfile = (UserProfile)enumerator3.Current;
							UserProfileValueCollection userProfileValueCollection = userProfile["Title"];
							try
							{
								if (userProfileValueCollection != null && userProfileValueCollection.Value != null)
								{
									userProfile["SPS-JobTitle"].Value = userProfile["Title"].Value;
									userProfile.Commit();
								}
								UserProfileValueCollection userProfileValueCollection2 = userProfile["Department"];
								if (userProfileValueCollection2 != null && userProfileValueCollection2.Value != null)
								{
									userProfile["SPS-Department"].Value = userProfile["Department"].Value;
									userProfile.Commit();
								}
							}
							catch (Exception ex)
							{
								ULS.SendTraceTag(1976079u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered exception while copying data for profile: {0}", ex);
							}
						}
						peopleGroup.Name = text;
						termStore.CommitAll();
					}
					catch (Exception ex2)
					{
						flag = false;
						ULS.SendTraceTag(1976080u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered exception while accessing profile: {0}", ex2);
					}
					finally
					{
						if (shouldRevert)
						{
							termStore.RevertElevation();
						}
					}
				}
			}
			catch (Exception ex3)
			{
				flag = false;
				ULS.SendTraceTag(1852631u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered error: {0}", ex3);
			}
		}
		if (flag)
		{
			m_O15NewSearchTermSetsMigrationRequired = false;
			try
			{
				Update();
				ULS.SendTraceTag(1852632u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Finished Search Term Sets Migration for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
			}
			catch (Microsoft.Office.Server.Administration.UpdatedConcurrencyException)
			{
				Microsoft.Office.Server.SocialData.SocialDataMaintenanceJob socialDataMaintenanceJob = new Microsoft.Office.Server.SocialData.SocialDataMaintenanceJob(base.UserProfileApplication);
				socialDataMaintenanceJob.m_O15NewSearchTermSetsMigrationRequired = false;
				socialDataMaintenanceJob.Update();
				ULS.SendTraceTag(1852633u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "SocialDataMaintenanceJob: Finished Search Term Sets Migration for UserProfileApplication '{0}' after an UpdatedConcurrencyException", socialDataMaintenanceJob.UserProfileApplication.Name);
			}
			catch (Exception ex5)
			{
				ULS.SendTraceTag(1852634u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered error: {0}", ex5);
			}
		}
	}

	private bool TryRetrievePeopleGroup(TermStore termStore, ref Group peopleGroup, string peopleGroupName, string peopleGroupMigratingName)
	{
		foreach (Group group in termStore.Groups)
		{
			if (group.Name.Equals(peopleGroupName, StringComparison.OrdinalIgnoreCase))
			{
				peopleGroup = group;
				ULS.SendTraceTag(2229130u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: The profile properties in UserProfileApplication '{0}' appear to have already been migrated to the new term sets. Skipping this UserProfileApplication.", base.UserProfileApplication.Name);
				return true;
			}
			if (group.Name.Equals(peopleGroupMigratingName, StringComparison.OrdinalIgnoreCase))
			{
				peopleGroup = group;
				ULS.SendTraceTag(2229131u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: The profile properties in UserProfileApplication '{0}' appear to have been incompletely migrated to the new term sets. Re-migrating data for this UserProfileApplication.", base.UserProfileApplication.Name);
				return false;
			}
		}
		return false;
	}

	private static void VerifyCreateTermSet(TermStore termStore, Group peopleGroup, string termSetTitle, Guid termSetGuid)
	{
		TermSet termSet = termStore.GetTermSet(termSetGuid);
		if (termSet == null)
		{
			termSet = peopleGroup.CreateTermSet(termSetTitle, termSetGuid);
			termSet.IsOpenForTermCreation = true;
			termSet.IsAvailableForTagging = true;
			termSet.Owner = string.Empty;
		}
	}

	private void CompactChangeLogs()
	{
		try
		{
			ULS.SendTraceTag(1718301045u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Starting ChangeLog compaction for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(base.UserProfileApplication);
			foreach (Guid partitionID in proxy.PartitionIDs)
			{
				SocialDataManager socialDataManager = new SocialRatingManager(proxy, partitionID);
				socialDataManager.CompactChangeLogs();
			}
			ULS.SendTraceTag(1718301046u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Finished ChangeLog compaction for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1718301047u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered error: {0}", ex);
		}
	}

	private void RefreshTagClouds()
	{
		try
		{
			ULS.SendTraceTag(1718367075u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Starting TagCloud refresh for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
			DateTime? dateTime = null;
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(base.UserProfileApplication);
			foreach (Guid partitionID in proxy.PartitionIDs)
			{
				SocialTagManager socialTagManager = new SocialTagManager(proxy, partitionID);
				DateTime value = socialTagManager.RefreshTagClouds(LastTagCloudsRefreshTime);
				if (!dateTime.HasValue)
				{
					dateTime = value;
				}
			}
			LastTagCloudsRefreshTime = dateTime.Value;
			ULS.SendTraceTag(1718367076u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Finished TagCloud refresh for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1718367077u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered error: {0}", ex);
		}
	}

	private void RefreshRatingsAverages()
	{
		try
		{
			ULS.SendTraceTag(1718367849u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Starting RatingsAverage computation for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
			DateTime? dateTime = null;
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(base.UserProfileApplication);
			foreach (Guid partitionID in proxy.PartitionIDs)
			{
				SocialRatingManager socialRatingManager = new SocialRatingManager(proxy, partitionID);
				DateTime value = socialRatingManager.RefreshAverages(LastRatingsAveragesRefreshTime);
				if (!dateTime.HasValue)
				{
					dateTime = value;
				}
			}
			LastRatingsAveragesRefreshTime = dateTime.Value;
			ULS.SendTraceTag(1718367850u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Finished RatingsAverage computation for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1718367851u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered error: {0}", ex);
		}
	}

	private void SetUsersForRecrawl()
	{
		try
		{
			ULS.SendTraceTag(1731295844u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Starting UserProfile Recrawl Marking for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
			DateTime? dateTime = null;
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(base.UserProfileApplication);
			foreach (Guid partitionID in proxy.PartitionIDs)
			{
				SocialTagManager socialTagManager = new SocialTagManager(proxy, partitionID);
				DateTime value = socialTagManager.SetUsersForRecrawl(LastSetRecrawlTime);
				if (!dateTime.HasValue)
				{
					dateTime = value;
				}
			}
			LastSetRecrawlTime = dateTime.Value;
			ULS.SendTraceTag(1731295845u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialDataMaintenanceJob: Finished UserProfile Recrawl Marking for UserProfileApplication '{0}'", base.UserProfileApplication.Name);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731295846u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "SocialDataMaintenanceJob: Encountered error: {0}", ex);
		}
	}
}
