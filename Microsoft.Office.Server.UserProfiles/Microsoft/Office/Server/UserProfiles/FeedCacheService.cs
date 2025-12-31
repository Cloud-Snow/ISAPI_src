using System;
using System.Collections.Generic;
using System.Globalization;
using System.ServiceModel;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.DistributedCaching;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

[ServiceBehavior(ConcurrencyMode = ConcurrencyMode.Multiple, InstanceContextMode = InstanceContextMode.Single)]
internal class FeedCacheService : Microsoft.Office.Server.UserProfiles.IFeedCacheService
{
	private static Microsoft.Office.Server.FeedCache.FeedCacheImplementation s_feedCacheImpl;

	private static Microsoft.Office.Server.Microfeed.SPMicrofeedFeedCacheService s_microBlogFeedCacheService;

	private static Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication => (Microsoft.Office.Server.Administration.UserProfileApplication)SPIisWebServiceApplication.Current;

	private static Microsoft.Office.Server.FeedCache.FeedCacheImplementation FeedCacheImplementation
	{
		get
		{
			if (s_feedCacheImpl == null)
			{
				s_feedCacheImpl = new Microsoft.Office.Server.FeedCache.FeedCacheImplementation(UserProfileApplication);
			}
			return s_feedCacheImpl;
		}
	}

	private static Microsoft.Office.Server.Microfeed.SPMicrofeedFeedCacheService MicroBlogFeedCacheService
	{
		get
		{
			if (s_microBlogFeedCacheService == null)
			{
				s_microBlogFeedCacheService = new Microsoft.Office.Server.Microfeed.SPMicrofeedFeedCacheService(UserProfileApplication);
			}
			return s_microBlogFeedCacheService;
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.AddFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.AddFeedEntry");
		try
		{
			return FeedCacheImplementation.AddFeedEntry(entity, entry);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.AddFeedEntry", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382468u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126410u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.AddFeedEntries(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries)
	{
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.AddFeedEntries");
			try
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FeedCacheService_FeedCacheEntry_Count += entries.Count;
				return FeedCacheImplementation.AddFeedEntries(entries);
			}
			catch (Exception ex)
			{
				string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.AddFeedEntries", ex.Message });
				Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
				if (ex is SPDistributedCacheException)
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
					ULS.SendTraceTag(1438613u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				else
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					ULS.SendTraceTag(2126411u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				if (ex is ArgumentException || ex is InvalidOperationException)
				{
					faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
				}
				Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
				throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
			}
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.RemoveFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.RemoveFeedEntry");
		try
		{
			return FeedCacheImplementation.RemoveFeedEntry(entity, entry);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.RemoveFeedEntry", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382469u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126412u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.RemoveEntityFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.RemoveEntityFeed");
		try
		{
			return FeedCacheImplementation.RemoveEntityFeed(entity);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.RemoveEntityFeed", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382470u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126413u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.RemoveInternalRegions(string webAppUrl)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.RemoveInternalRegions");
		try
		{
			return FeedCacheImplementation.RemoveInternalRegions();
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.RemoveInternalRegions", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382471u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126414u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}

	Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults Microsoft.Office.Server.UserProfiles.IFeedCacheService.GetPublishedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcTargetEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcViewingEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.GetPublishedFeed");
		try
		{
			return MicroBlogFeedCacheService.GetPublishedFeed(fcTargetEntity, fcViewingEntity, fcRetOptions);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.GetPublishedFeed", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1923106u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126415u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text + ex.StackTrace);
		}
	}

	Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults Microsoft.Office.Server.UserProfiles.IFeedCacheService.GetConsolidatedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.GetConsolidatedFeed");
			try
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FeedCacheService_FollowedEntity_Count += followedEntities.Count;
				return MicroBlogFeedCacheService.GetConsolidatedFeed(fcRetEntity, followedEntities, fcRetOptions);
			}
			catch (Exception ex)
			{
				string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.GetConsolidatedFeed", ex.Message });
				Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
				if (ex is SPDistributedCacheException)
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
					ULS.SendTraceTag(1923107u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				else
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					ULS.SendTraceTag(2126416u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				if (ex is ArgumentException || ex is InvalidOperationException)
				{
					faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
				}
				Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
				throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
			}
		}
	}

	Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults Microsoft.Office.Server.UserProfiles.IFeedCacheService.GetCategoricalFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.GetCategoricalFeed");
		try
		{
			return MicroBlogFeedCacheService.GetCategoricalFeed(fcRetEntity, followedEntities, fcRetOptions);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.GetCategoricalFeed", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382474u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126417u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}

	Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection Microsoft.Office.Server.UserProfiles.IFeedCacheService.GetEntries(List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> entryIdentifiers)
	{
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.GetEntries");
			try
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries = FeedCacheImplementation.GetEntries(entryIdentifiers);
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FeedCacheService_FeedCacheEntry_Count += entries.Count;
				return entries;
			}
			catch (Exception ex)
			{
				string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.GetEntries", ex.Message });
				Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
				if (ex is SPDistributedCacheException)
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
					ULS.SendTraceTag(1382475u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				else
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					ULS.SendTraceTag(2126418u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				if (ex is ArgumentException || ex is InvalidOperationException)
				{
					faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
				}
				Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
				throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
			}
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.NewEntityFollower(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.NewEntityFollower");
		try
		{
			return FeedCacheImplementation.NewEntityFollower(entity);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.NewEntityFollower", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382476u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126419u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.IsEntityActivelyFollowed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.IsEntityActivelyFollowed");
		try
		{
			return FeedCacheImplementation.IsEntityActivelyFollowed(entity);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.IsEntityActivelyFollowed", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382477u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126420u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.RefreshFollowedEntities(List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities)
	{
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.RefreshFollowedEntities");
			try
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FeedCacheService_FollowedEntity_Count += followedEntities.Count;
				return FeedCacheImplementation.RefreshFollowedEntities(followedEntities);
			}
			catch (Exception ex)
			{
				string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.RefreshFollowedEntities", ex.Message });
				Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
				if (ex is SPDistributedCacheException)
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
					ULS.SendTraceTag(1382478u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				else
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					ULS.SendTraceTag(2126421u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				if (ex is ArgumentException || ex is InvalidOperationException)
				{
					faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
				}
				Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
				throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
			}
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.BulkLMTUpdate(Guid callerID, List<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>> lastModifiedTimes)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.BulkLMTUpdate");
		try
		{
			return FeedCacheImplementation.BulkLMTUpdate(callerID, lastModifiedTimes);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.BulkLMTUpdate", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382479u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126422u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.AddFeedEntriesForRepop(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries, DateTime? lastDeleted)
	{
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.AddFeedEntriesForRepop");
			try
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FeedCacheService_FeedCacheEntry_Count += entries.Count;
				return FeedCacheImplementation.AddFeedEntriesForRepop(entity, entries, lastDeleted);
			}
			catch (Exception ex)
			{
				string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.AddFeedEntriesForRepop", ex.Message });
				Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
				if (ex is SPDistributedCacheException)
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
					ULS.SendTraceTag(1382480u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				else
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
					ULS.SendTraceTag(2126423u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
				}
				if (ex is ArgumentException || ex is InvalidOperationException)
				{
					faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
				}
				Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
				throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
			}
		}
	}

	bool Microsoft.Office.Server.UserProfiles.IFeedCacheService.IsRepopulationNeeded(Guid callerID)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.IsRepopulationNeeded");
		try
		{
			return FeedCacheImplementation.IsRepopulationNeeded(callerID);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.IsRepopulationNeeded", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382481u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126424u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}

	Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection Microsoft.Office.Server.UserProfiles.IFeedCacheService.GetFeeds(Guid callerID, Microsoft.Office.Server.FeedCache.FeedCacheEntity requestingEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> entityNewerThanPair, int maxItemsPerEntity)
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheService.GetFeeds");
		try
		{
			return FeedCacheImplementation.GetFeeds(callerID, requestingEntity, entityNewerThanPair, maxItemsPerEntity);
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("UnexpectedException"), new object[2] { "FeedCacheService.GetFeeds", ex.Message });
			Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.UnknownError;
			if (ex is SPDistributedCacheException)
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCacheFailure = true;
				ULS.SendTraceTag(1382482u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			else
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.FailedRequest = true;
				ULS.SendTraceTag(2126425u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "{0}: {1}", text, ex.StackTrace);
			}
			if (ex is ArgumentException || ex is InvalidOperationException)
			{
				faultCode = Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes.InvalidInput;
			}
			Microsoft.Office.Server.UserProfiles.FeedCacheFault detail = new Microsoft.Office.Server.UserProfiles.FeedCacheFault(text, faultCode);
			throw new FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault>(detail, text);
		}
	}
}
