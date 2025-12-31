using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Microfeed;

[DataContract]
internal class ListBackedLMTRepopulationStatus : Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus
{
	[DataMember]
	internal Guid CurrentItemListID { get; set; }

	[DataMember]
	internal DateTime CurrentItemTime { get; set; }

	[DataMember]
	internal Guid CurrentContentDBId { get; set; }

	[DataMember]
	internal Guid CurrentWebApplicationId { get; set; }

	[DataMember]
	internal Guid CurrentWebServiceId { get; set; }

	[DataMember]
	internal List<Guid> WebServices { get; set; }

	[DataMember]
	internal List<Guid> WebApplications { get; set; }

	[DataMember]
	internal List<Guid> ContentDBs { get; set; }

	internal ListBackedLMTRepopulationStatus(Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus oldStatus)
		: base(oldStatus)
	{
		if (oldStatus is Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus)
		{
			Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus listBackedLMTRepopulationStatus = oldStatus as Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus;
			CurrentItemListID = listBackedLMTRepopulationStatus.CurrentItemListID;
			CurrentItemTime = listBackedLMTRepopulationStatus.CurrentItemTime;
			CurrentContentDBId = listBackedLMTRepopulationStatus.CurrentContentDBId;
			CurrentWebServiceId = listBackedLMTRepopulationStatus.CurrentWebServiceId;
			CurrentWebApplicationId = listBackedLMTRepopulationStatus.CurrentWebApplicationId;
			WebServices = listBackedLMTRepopulationStatus.WebServices;
			WebApplications = listBackedLMTRepopulationStatus.WebApplications;
			ContentDBs = listBackedLMTRepopulationStatus.ContentDBs;
		}
		else
		{
			WebServices = new List<Guid>();
			WebApplications = new List<Guid>();
			ContentDBs = new List<Guid>();
			Reset();
		}
	}

	internal void Reset()
	{
		CurrentItemListID = Guid.Empty;
		CurrentItemTime = DateTime.MaxValue;
		CurrentContentDBId = Guid.Empty;
		CurrentWebApplicationId = Guid.Empty;
		CurrentWebServiceId = Guid.Empty;
		WebServices.Clear();
		WebApplications.Clear();
		ContentDBs.Clear();
		GetWebServices();
	}

	internal bool GetWebServices()
	{
		CurrentWebServiceId = Guid.Empty;
		WebServices.Clear();
		bool success = false;
		Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
		{
			SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(SPFarm.Local);
			if (sPWebServiceCollection != null)
			{
				foreach (SPWebService item in sPWebServiceCollection)
				{
					WebServices.Add(item.Id);
				}
				success = true;
			}
		});
		ULS.SendTraceTag(2166989u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackLMTRepopulation.GetWebServices(): Got {0} WebServices to repopulate", WebServices.Count);
		return success;
	}

	internal bool GetWebApplications()
	{
		CurrentWebApplicationId = Guid.Empty;
		WebApplications.Clear();
		bool success = false;
		Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
		{
			SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(SPFarm.Local);
			if (sPWebServiceCollection != null)
			{
				SPWebService sPWebService = sPWebServiceCollection[CurrentWebServiceId];
				if (sPWebService != null)
				{
					foreach (SPWebApplication webApplication in sPWebService.WebApplications)
					{
						if (!webApplication.IsAdministrationWebApplication)
						{
							WebApplications.Add(webApplication.Id);
						}
					}
					success = true;
				}
			}
		});
		ULS.SendTraceTag(2166990u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackLMTRepopulation.GetWebApplications(): Got {0} WebApplications to repopulate", WebApplications.Count);
		return success;
	}

	internal bool GetContentDBs()
	{
		CurrentContentDBId = Guid.Empty;
		ContentDBs.Clear();
		bool success = false;
		Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
		{
			SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(SPFarm.Local);
			if (sPWebServiceCollection != null)
			{
				SPWebService sPWebService = sPWebServiceCollection[CurrentWebServiceId];
				if (sPWebService != null)
				{
					SPWebApplication sPWebApplication = sPWebService.WebApplications[CurrentWebApplicationId];
					if (sPWebApplication != null)
					{
						foreach (SPContentDatabase contentDatabase in sPWebApplication.ContentDatabases)
						{
							ContentDBs.Add(contentDatabase.Id);
						}
						success = true;
					}
				}
			}
		});
		ULS.SendTraceTag(2166991u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackLMTRepopulation.GetContentDBs(): Got {0} ContentDBs to repopulate", ContentDBs.Count);
		return success;
	}

	internal IEnumerator<SPFollowableList> GetFollowableListEnumerator()
	{
		if (CurrentWebServiceId == Guid.Empty || CurrentWebApplicationId == Guid.Empty || CurrentContentDBId == Guid.Empty)
		{
			return null;
		}
		IEnumerator<SPFollowableList> followableListEnumerator = null;
		Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
		{
			try
			{
				SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(SPFarm.Local);
				if (sPWebServiceCollection != null)
				{
					SPWebService sPWebService = sPWebServiceCollection[CurrentWebServiceId];
					if (sPWebService != null)
					{
						SPWebApplication sPWebApplication = sPWebService.WebApplications[CurrentWebApplicationId];
						if (sPWebApplication != null)
						{
							SPContentDatabase sPContentDatabase = sPWebApplication.ContentDatabases[CurrentContentDBId];
							if (sPContentDatabase != null)
							{
								if (!base.IsFullRepopulation && sPContentDatabase.RestoredTime <= base.LastSuccessfullRunTime)
								{
									followableListEnumerator = null;
									ULS.SendTraceTag(2166992u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackLMTRepopulation.GetFollowableListEnumerator(): Neglecting this content database as it was not attached after last run in a delta repopulation");
								}
								else
								{
									SPFollowableListCollection followableLists = sPContentDatabase.FollowableLists;
									if (followableLists != null)
									{
										if (CurrentItemListID != Guid.Empty && CurrentItemTime != DateTime.MaxValue)
										{
											followableLists.StartLastItemModifiedDate = CurrentItemTime;
											followableLists.StartListId = CurrentItemListID;
										}
										followableListEnumerator = followableLists.GetEnumerator();
										ULS.SendTraceTag(2166993u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "ListBackLMTRepopulation.GetFollowableListEnumerator(): Successfully got a followable list enumerator");
									}
								}
							}
						}
					}
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(1074001u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "ListBackLMTRepopulation.GetFollowableListEnumerator(): Failed to get followable list. Please fix and re-run SPCmdletUpdateMicroblogLMTCache - Exception: {0}", ex.ToString());
			}
		});
		return followableListEnumerator;
	}
}
