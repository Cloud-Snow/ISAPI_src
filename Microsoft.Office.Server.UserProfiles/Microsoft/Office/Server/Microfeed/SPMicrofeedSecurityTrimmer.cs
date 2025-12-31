using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class SPMicrofeedSecurityTrimmer
{
	internal static class Constants
	{
		internal const int MaxNumberOfTrimmableURIs = 24;

		internal const bool OptimizationsEnabled = true;
	}

	private MicroBlogEntity m_CurrentUser;

	private string m_CacheKey;

	private int m_SecTrimMaxNumOfSocialUrls;

	private Dictionary<Uri, List<string>> m_FeedItemsToSecTrim = new Dictionary<Uri, List<string>>();

	private Microsoft.Office.Server.SocialData.SecTrimAccessCache SecTrimAccessCache { get; set; }

	protected Guid UserId => m_CurrentUser.UniqueID;

	internal Guid PartitionID => m_CurrentUser.PartitionID;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => m_CurrentUser.Profile.UserProfileManager.UserProfileApplicationProxy;

	internal int SecTrimMaxNumOfSocialUrls()
	{
		if (m_SecTrimMaxNumOfSocialUrls <= 0)
		{
			m_SecTrimMaxNumOfSocialUrls = UserProfileApplicationProxy.SecTrimMaxNumberOfSocialUrls;
		}
		return m_SecTrimMaxNumOfSocialUrls;
	}

	internal bool SecTrimOptimizationsEnabled()
	{
		return UserProfileApplicationProxy.SecTrimOptimizationsEnabled;
	}

	internal SPMicrofeedSecurityTrimmer(MicroBlogEntity mbCurrentUser, bool SecurityTrimCacheOnly = false)
	{
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.CTOR"))
		{
			m_CurrentUser = mbCurrentUser;
			m_CacheKey = mbCurrentUser.UniqueID.ToString("N");
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = null;
			if (mbCurrentUser.Profile != null)
			{
				userProfileApplicationProxy = mbCurrentUser.Profile.UserProfileManager.UserProfileApplicationProxy;
			}
			SecTrimAccessCache = new Microsoft.Office.Server.SocialData.SecTrimAccessCache(userProfileApplicationProxy, mbCurrentUser.PartitionID, mbCurrentUser.AccountName, mbCurrentUser.UniqueID.ToString(), m_CacheKey);
			if (!SecurityTrimCacheOnly)
			{
				Validate_UserContext(mbCurrentUser, "SPMicrofeedSecurityTrimmer.CTOR");
				SecTrimAccessCache.RegisterSecurityTrimProvider(SecurityTrimProvider_CallBack);
			}
		}
	}

	internal static bool IsSecurityTrimmerEnabled(MicroBlogEntity mbCurrentUser)
	{
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.IsSecurityTrimmerEnabled"))
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(mbCurrentUser.ServiceContext);
			Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings pluggableSocialSecurityTrimmerSettings = proxy.GetPluggableSocialSecurityTrimmerSettings(mbCurrentUser.PartitionID);
			string name = "SPMicrofeedSecurityTrimmer.IsSecurityTrimmerEnabled returned: " + pluggableSocialSecurityTrimmerSettings.TrimmerDisabled;
			using (new SPMonitoredScope(name))
			{
				return !pluggableSocialSecurityTrimmerSettings.TrimmerDisabled;
			}
		}
	}

	internal void SecurityTrimMicroFeed(List<SPMicrofeedThread> mbThreads, SPMicrofeedRetrievalOptions retrievalOptions)
	{
		string name = "SPMicrofeedSecurityTrimmer.SecurityTrimMicroFeed( Source=" + retrievalOptions.FeedSource.ToString() + ", NumClientReqThreads=" + retrievalOptions.ThreadCount + ", NumCollectionThreads=" + mbThreads.Count + " )";
		using (new SPMonitoredScope(name))
		{
			try
			{
				List<string> list = null;
				List<SPMicrofeedThread> list2 = FindTrimmableThreads(mbThreads);
				try
				{
					list2 = EnqueueTrimmableThreadsToTrimProvider(list2);
					list = SecurityTrimThreads(list2.Count);
					if (list.Count > 0)
					{
						RemoveThreadsByTIDs(mbThreads, list);
					}
					list2.Clear();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1419338u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.SecurityTrimMicroFeed(): SecurityTrimThreads Exception = [{0}]", ex.ToString());
				}
				if (list2 == null || list2.Count <= 0)
				{
					return;
				}
				List<string> list3 = new List<string>();
				foreach (SPMicrofeedThread item in list2)
				{
					list3.Add(item.Identifier);
				}
				RemoveThreadsByTIDs(mbThreads, list3);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1419339u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.SecurityTrimMicroFeed(): Exception = [{0}]", ex2.ToString());
				throw;
			}
		}
	}

	private List<string> SecurityTrimThreads(int NumTrimmableThreads)
	{
		List<Uri> list = new List<Uri>();
		Dictionary<string, int> dictionary = new Dictionary<string, int>();
		int num = SecTrimMaxNumOfSocialUrls();
		string name = "SPMicrofeedSecurityTrimmer.SecurityTrimThreads( NumTrimmableThreads=" + NumTrimmableThreads + " NumURIsToTrim=" + m_FeedItemsToSecTrim.Count + " MaxURIsToTrim=" + num + " )";
		using (new SPMonitoredScope(name))
		{
			try
			{
				IEnumerable<Uri> source = m_FeedItemsToSecTrim.Select((KeyValuePair<Uri, List<string>> FeedItem) => FeedItem.Key);
				List<Uri> list2 = source.ToList();
				if (list2.Count == 0)
				{
					ULS.SendTraceTag(1419340u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedSecurityTrimmer.SecurityTrimThreads(): Nothing to trim, UriTrimList count = 0");
					return dictionary.Keys.ToList();
				}
				if (list2.Count > num)
				{
					PruneExcessTrimmableURIs(list2, num);
				}
				try
				{
					list = SecTrimAccessCache.InvokeSecurityTrimProviderWithCache(list2);
					ULS.SendTraceTag(2486621u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedSecurityTrimmer.SecurityTrimThreads(): Approved TrimmableURI - Count: {0}", list.Count);
					foreach (Uri item in list)
					{
						ULS.SendTraceTag(2486622u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedSecurityTrimmer.SecurityTrimThreads(): Approved TrimmableURI - URI: {0}", item.AbsoluteUri);
						m_FeedItemsToSecTrim.Remove(item);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1419341u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.SecurityTrim(): Exception [{0}]", ex.ToString());
				}
				foreach (KeyValuePair<Uri, List<string>> item2 in m_FeedItemsToSecTrim)
				{
					int value = 0;
					foreach (string item3 in item2.Value)
					{
						if (!dictionary.TryGetValue(item3, out value))
						{
							dictionary.Add(item3, value);
						}
					}
				}
				m_FeedItemsToSecTrim.Clear();
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1419342u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.SecurityTrimThreads(): Exception [{0}]", ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorSecurityTrimmer, ex2);
			}
		}
		ULS.SendTraceTag(1419343u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedSecurityTrimmer.SecurityTrimThreads(): TIDTrimList Count = [{0}]", dictionary.Count);
		return dictionary.Keys.ToList();
	}

	internal List<Uri> SecurityTrimProvider_CallBack(List<Uri> TrimmableURIs, out bool bWasThrottled)
	{
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.SecurityTrimProvider_CallBack( NumTrimmableURIs[" + TrimmableURIs.Count + "])"))
		{
			return Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmer.GetTrimmer(UserProfileApplicationProxy, PartitionID).Trim(TrimmableURIs, out bWasThrottled);
		}
	}

	internal List<SPMicrofeedThread> EnqueueTrimmableThreadsToTrimProvider(List<SPMicrofeedThread> Threads)
	{
		List<SPMicrofeedThread> list = new List<SPMicrofeedThread>();
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.QueueThreadsToTrimmer"))
		{
			try
			{
				ULS.SendTraceTag(1419349u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedSecurityTrimmer.EnqueueTrimmableThreadsToTrimProvider(): Number of Feed Threads to process [{0}]", Threads.Count);
				foreach (SPMicrofeedThread Thread in Threads)
				{
					if (QueueTrimmableContentURIsToTrimProvider(Thread))
					{
						list.Add(Thread);
						ULS.SendTraceTag(1419350u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedSecurityTrimmer.EnqueueTrimmableThreadsToTrimProvider(): Feed Thread[{0}] - TID [{1}]", list.Count.ToString(CultureInfo.CurrentCulture), Thread.Identifier);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1419351u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.EnqueueTrimmableThreadsToTrimProvider(): Exception [{0}]", ex.ToString());
				throw;
			}
		}
		ULS.SendTraceTag(1419352u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedSecurityTrimmer.EnqueueTrimmableThreadsToTrimProvider(): FeedItemsToSecTrim count = [{0}]", list.Count.ToString(CultureInfo.CurrentCulture));
		return list;
	}

	private static List<SPMicrofeedThread> FindTrimmableThreads(List<SPMicrofeedThread> mbThreads)
	{
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.FindTrimmableThreads"))
		{
			try
			{
				return mbThreads.ToList().FindAll(delegate(SPMicrofeedThread item)
				{
					SPMicrofeedPost sPMicrofeedPost = null;
					MicroBlogType microBlogType = item.RootPost.MicroBlogType;
					if (microBlogType == MicroBlogType.RootPost)
					{
						sPMicrofeedPost = item.RootPost;
					}
					if (microBlogType == MicroBlogType.RefTag)
					{
						sPMicrofeedPost = item.RefRoot;
					}
					return sPMicrofeedPost != null && sPMicrofeedPost.ContentDataCollection != null && sPMicrofeedPost.ContentDataCollection.TrimmableContentData() != null && sPMicrofeedPost.ContentDataCollection.TrimmableContentData().Count > 0;
				}).ToList();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1419353u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.FindTrimmableThreads(): Exception [{0}]", ex.ToString());
				throw;
			}
		}
	}

	internal static bool IsThreadTrimmable(SPMicrofeedThread mbThread)
	{
		if (mbThread.ThreadOwner.IsSite(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			return true;
		}
		List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> list = mbThread.RootPost.ContentDataCollection.TrimmableContentData();
		if (list.Count > 0)
		{
			return true;
		}
		return false;
	}

	private bool QueueTrimmableContentURIsToTrimProvider(SPMicrofeedThread mbThread)
	{
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.QueueTrimmableContentURIsToTrimProvider"))
		{
			try
			{
				SPMicrofeedPost sPMicrofeedPost = mbThread.RootPost;
				if (sPMicrofeedPost.MicroBlogType == MicroBlogType.RefTag)
				{
					sPMicrofeedPost = mbThread.RefRoot;
				}
				if (sPMicrofeedPost != null && sPMicrofeedPost.ContentDataCollection != null)
				{
					List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> list = sPMicrofeedPost.ContentDataCollection.TrimmableContentData();
					if (list != null)
					{
						if (list.Count == 0)
						{
							return false;
						}
						if (list.Count > 1)
						{
							ULS.SendTraceTag(1419354u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThreadCollection.QueueTrimmableContentURIsToTrimProvider(): Warning found [{0}] TrimmableURI per-thread - Key:TID [{1}]", list.Count.ToString(CultureInfo.CurrentCulture), mbThread.Identifier);
						}
						if (SecTrimOptimizationsEnabled() && mbThread.ThreadOwner == mbThread.CurrentUser)
						{
							ULS.SendTraceTag(2200481u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedThreadCollection.QueueTrimmableContentURIsToTrimProvider(): Skip TrimmableURI from SPListwithPermissions - TID: {0}", mbThread.Identifier);
							return false;
						}
						using List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData>.Enumerator enumerator = list.GetEnumerator();
						if (enumerator.MoveNext())
						{
							Microsoft.Office.Server.Microfeed.SPMicrofeedContentData current = enumerator.Current;
							ULS.SendTraceTag(1419355u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedThreadCollection.QueueTrimmableContentURIsToTrimProvider(): Found TrimmableURI - TID: {0} \tURI: {1}", mbThread.Identifier, current.StringValue);
							Uri trimmableURI = new Uri(current.StringValue);
							AddTrimmableUriItem(trimmableURI, mbThread.Identifier);
							return true;
						}
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2115210u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.QueueTrimmableContentURIsToTrimProvider(): Exception [{0}]", ex.ToString());
				throw;
			}
		}
		return false;
	}

	internal void AddExternallyApprovedUriToCache(Uri ExternalUri)
	{
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.AddExternallyApprovedUriToCache"))
		{
			try
			{
				SecTrimAccessCache.WriteExternallyApprovedUriToCache(ExternalUri);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2115213u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.AddExternallyApprovedUriToCache(): Exception [{0}]", ex.ToString());
				throw;
			}
		}
	}

	private void AddTrimmableUriItem(Uri TrimmableURI, string ID)
	{
		if (TrimmableURI == null)
		{
			throw new ArgumentNullException("TrimmableURI");
		}
		string name = "SPMicrofeedSecurityTrimmer.AddTrimmableUriItem( [" + TrimmableURI.AbsoluteUri + "] )";
		using (new SPMonitoredScope(name))
		{
			try
			{
				if (m_FeedItemsToSecTrim.TryGetValue(TrimmableURI, out var value))
				{
					value.Add(ID);
					m_FeedItemsToSecTrim[TrimmableURI] = value;
				}
				else
				{
					List<string> list = new List<string>();
					list.Add(ID);
					m_FeedItemsToSecTrim.Add(TrimmableURI, list);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1419357u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.AddTrimmableUriItem(): Exception [{0}]", ex.ToString());
				throw;
			}
		}
	}

	private static void PruneExcessTrimmableURIs(List<Uri> UriTrimList, int NumberOfURIsToTrim)
	{
		checked
		{
			using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.PruneExcessTrimmableURIs"))
			{
				try
				{
					if (UriTrimList.Count <= NumberOfURIsToTrim)
					{
						return;
					}
					ULS.SendTraceTag(1419358u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedSecurityTrimmer.PruneExcessTrimmableURIs(): NumConentURLs exceeds MaxURIsToTrim: Dropping [{0}] URLS (Implicit Trimming)", Math.Max(0, UriTrimList.Count - NumberOfURIsToTrim));
					int count = UriTrimList.Count - NumberOfURIsToTrim;
					if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose))
					{
						List<Uri> range = UriTrimList.GetRange(NumberOfURIsToTrim, count);
						foreach (Uri item in range)
						{
							ULS.SendTraceTag(1419359u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedSecurityTrimmer.PruneExcessTrimmableURIs(): Excessive TrimmableURIs: Implicit Trimming - URI [{0}]", item.ToString());
						}
					}
					UriTrimList.RemoveRange(NumberOfURIsToTrim, count);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1419360u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedSecurityTrimmer.PruneExcessTrimmableURIs(): Exception [{0}]", ex.ToString());
					throw;
				}
			}
		}
	}

	internal static void RemoveThreadsByTIDs(List<SPMicrofeedThread> mbThreads, List<string> TrimmedTIDs)
	{
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.RemoveThreadsByTIDs "))
		{
			try
			{
				mbThreads.RemoveAll((SPMicrofeedThread thread) => TrimmedTIDs.Contains(thread.Identifier));
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1419361u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.RemoveThreadsByTIDs(): Exception [{0}]", ex.ToString());
				throw;
			}
		}
	}

	internal static void RemoveAllSecurityTrimmableThreads(ref List<SPMicrofeedThread> mbThreads)
	{
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer.RemoveAllSecurityTrimmableThreads "))
		{
			try
			{
				mbThreads.RemoveAll((SPMicrofeedThread thread) => IsThreadTrimmable(thread));
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2115214u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedSecurityTrimmer.RemoveAllSecurityTrimmableThreads(): Exception [{0}]", ex.ToString());
				throw;
			}
		}
	}

	internal static void Validate_UserContext(MicroBlogEntity mbCurrentUser, string LogString)
	{
		if (null == mbCurrentUser)
		{
			throw new ArgumentNullException("mbCurrentUser");
		}
		using (new SPMonitoredScope("SPMicrofeedSecurityTrimmer: Validate_UserContext"))
		{
			if (mbCurrentUser.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && mbCurrentUser.IsSelf)
			{
				return;
			}
			ULS.SendTraceTag(1419363u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "{0}: Validate_UserContext - InvalidUserContext", LogString);
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorSecurityTrimmer, "Invalid User Context");
		}
	}
}
