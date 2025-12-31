using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Threading;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SPWnsNotifcationMgr
{
	private class WnsNotificationRequest
	{
		private Stopwatch m_requestDurationTimer;

		public Guid SiteId { get; set; }

		public Guid WebId { get; set; }

		public Guid ListId { get; set; }

		public Guid AlertId { get; set; }

		public int UserId { get; set; }

		public string WnsChannel { get; set; }

		public HttpWebRequest WebRequest { get; set; }

		public IAsyncResult Result { get; set; }

		public HttpStatusCode Status { get; set; }

		public WebExceptionStatus WebExceptionStatus { get; set; }

		public bool Error { get; set; }

		public uint AuthFailureRetryCount { get; set; }

		public uint ConnectionFailureRetryCount { get; set; }

		public uint ChannelThrottleTimeout { get; set; }

		public TimeSpan WnsReponseTime
		{
			get
			{
				if (m_requestDurationTimer != null)
				{
					return m_requestDurationTimer.Elapsed;
				}
				return TimeSpan.MinValue;
			}
		}

		public void MarkRequestSent()
		{
			m_requestDurationTimer = Stopwatch.StartNew();
		}

		public void MarkResponseReceived()
		{
			m_requestDurationTimer.Stop();
		}

		internal void Reset()
		{
			WebRequest = null;
			Result = null;
			Status = (HttpStatusCode)0;
			WebExceptionStatus = WebExceptionStatus.Success;
			ChannelThrottleTimeout = 0u;
			Error = false;
		}
	}

	internal const int WnsAlertDeliveryChannels = 3;

	internal const string c_strSyncNotificationId = "syncnotificationid";

	internal const string c_strWnsChannel = "wnschannel";

	internal const string c_strCreatedUTC = "createdutc";

	internal const string c_strExpirationUTC = "expirationutc";

	private const int MaxLogLineLength = 128;

	private const string XWnsStatusHeader = "X-WNS-Status";

	private const string XWnsStatusChannelThrottled = "channelthrottled";

	private const string XWnsContinueAfterHeader = "X-WNS-CONTINUE-AFTER";

	private List<WnsNotificationRequest> m_rgwnr;

	private List<WnsNotificationRequest> m_rgwnrProcessed;

	private List<WnsNotificationRequest> m_rgwnrRetry;

	private int m_nTotalAdded;

	private int m_nTotalSent;

	private int m_nTotalRetried;

	private int m_nTotalExpired;

	private int m_nTotalProcessed;

	private int m_nTotalTimedOut;

	private int m_nTotalError;

	private SPContentDatabase m_db;

	private ISPWnsConfigurationSettings m_settings;

	private ISPWnsAuthTokenProvider m_WnsAuthTokenProvider;

	private ISPWnsSubscriptionManager m_WnsSubscriptionManager;

	private StringBuilder m_batchStatisticsLog;

	private string[] c_WnsResponseHeaders = new string[5] { "X-Wns-Debug-Trace", "X-Wns-DeviceConnection", "X-Wns-Error-Description", "X-Wns-Msg-ID", "X-Wns-NotificationStatus" };

	internal static void EnsureNotificationChannel(SPList list, Uri channel, string notificationId, uint expirationHours, out DateTime creationTime, out DateTime expirationTime)
	{
		if (string.IsNullOrWhiteSpace(notificationId))
		{
			throw new ArgumentException("notificationId");
		}
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (expirationHours == 0)
		{
			throw new ArgumentOutOfRangeException("expirationHours");
		}
		if (list.ParentWeb.CurrentUser == null)
		{
			throw new InvalidOperationException("Cannot get current user");
		}
		SPWnsConfigurationSettings wnsConfigurationSettings = list.ParentWeb.Site.WebApplication.WnsConfigurationSettings;
		if (wnsConfigurationSettings.ClientId == null)
		{
			throw new InvalidOperationException("Wns notifications are not configured");
		}
		if (!IsValidWnsChannel(wnsConfigurationSettings, channel))
		{
			throw new ArgumentException("channel");
		}
		int num = 0;
		StringComparer ordinalIgnoreCase = StringComparer.OrdinalIgnoreCase;
		Guid guid = Guid.Empty;
		SPAlertCollection alertsForCurrentUser = list.ParentWeb.AlertsForCurrentUser;
		List<Guid> list2 = new List<Guid>();
		foreach (SPAlert item in alertsForCurrentUser)
		{
			if (item.DeliveryChannels == (SPAlertDeliveryChannels)3 && !(item.ListID != list.ID))
			{
				bool flag = false;
				if (ordinalIgnoreCase.Equals(item.Properties["syncnotificationid"], notificationId))
				{
					guid = item.ID;
					flag = false;
				}
				else if (item.Properties.ContainsKey("expirationutc") && DateTime.Parse(item.Properties["expirationutc"]) < DateTime.UtcNow)
				{
					flag = true;
				}
				if (flag)
				{
					list2.Add(item.ID);
				}
				else
				{
					num++;
				}
			}
		}
		foreach (Guid item2 in list2)
		{
			ULS.SendTraceTag(5007107u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, "Deleting expired alert [Id={0}]", item2);
			alertsForCurrentUser.Delete(item2);
		}
		if (num > wnsConfigurationSettings.MaxAlertsPerListForUser)
		{
			throw new InvalidOperationException("MaxAlertsPerListForUser");
		}
		if (guid != Guid.Empty)
		{
			SPAlert sPAlert2 = alertsForCurrentUser[guid];
			creationTime = DateTime.MinValue;
			if (sPAlert2.Properties.ContainsKey("createdutc"))
			{
				creationTime = DateTime.Parse(sPAlert2.Properties["createdutc"]);
			}
			expirationTime = DateTime.UtcNow.AddHours(expirationHours);
			sPAlert2.Properties["expirationutc"] = expirationTime.ToString();
			sPAlert2.Properties["wnschannel"] = channel.AbsoluteUri;
			sPAlert2.Update(bSendMail: false);
			ULS.SendTraceTag(4478673u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, "Updated existing Wns alert for [Id = {2}][ListId = {0}][NotificationId = {1}]", list.ID, notificationId, guid);
		}
		else
		{
			creationTime = DateTime.UtcNow;
			expirationTime = creationTime.AddHours(expirationHours);
			SPAlert sPAlert3 = alertsForCurrentUser.Add();
			sPAlert3.AlertType = SPAlertType.List;
			sPAlert3.AlertFrequency = SPAlertFrequency.Immediate;
			sPAlert3.DeliveryChannels = (SPAlertDeliveryChannels)3;
			sPAlert3.List = list;
			sPAlert3.Status = SPAlertStatus.On;
			sPAlert3.EventType = SPEventType.All;
			sPAlert3.Title = list.Title + " " + notificationId;
			sPAlert3.AlertTemplate = list.AlertTemplate;
			sPAlert3.User = list.ParentWeb.CurrentUser;
			sPAlert3.Properties["wnschannel"] = channel.AbsoluteUri;
			sPAlert3.Properties["syncnotificationid"] = notificationId;
			sPAlert3.Properties["createdutc"] = creationTime.ToString();
			sPAlert3.Properties["expirationutc"] = expirationTime.ToString();
			sPAlert3.Update(bSendMail: false);
			ULS.SendTraceTag(4478674u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, "Added new Wns alert for [ListId = {0}][NotificationId = {1}]", list.ID, notificationId);
		}
	}

	internal static bool GetNotificationChannel(SPList list, string notificationId, out Uri channelUri, out DateTime creationTime, out DateTime expirationTime)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		StringComparer ordinalIgnoreCase = StringComparer.OrdinalIgnoreCase;
		channelUri = null;
		creationTime = DateTime.MinValue;
		expirationTime = DateTime.MinValue;
		foreach (SPAlert item in list.ParentWeb.AlertsForCurrentUser)
		{
			if (item.DeliveryChannels == (SPAlertDeliveryChannels)3 && !(item.ListID != list.ID) && ordinalIgnoreCase.Equals(item.Properties["syncnotificationid"], notificationId))
			{
				channelUri = new Uri(item.Properties["wnschannel"]);
				if (item.Properties.ContainsKey("createdutc"))
				{
					creationTime = DateTime.Parse(item.Properties["createdutc"]);
				}
				if (item.Properties.ContainsKey("expirationutc"))
				{
					expirationTime = DateTime.Parse(item.Properties["expirationutc"]);
				}
				return true;
			}
		}
		return false;
	}

	internal static bool ClearNotificationChannel(SPList list, string notificationId)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		StringComparer ordinalIgnoreCase = StringComparer.OrdinalIgnoreCase;
		Guid guid = Guid.Empty;
		SPAlertCollection alertsForCurrentUser = list.ParentWeb.AlertsForCurrentUser;
		foreach (SPAlert item in alertsForCurrentUser)
		{
			if (item.DeliveryChannels == (SPAlertDeliveryChannels)3 && !(item.ListID != list.ID) && ordinalIgnoreCase.Equals(item.Properties["syncnotificationid"], notificationId))
			{
				guid = item.ID;
				break;
			}
		}
		if (guid != Guid.Empty)
		{
			alertsForCurrentUser.Delete(guid);
			ULS.SendTraceTag(4478675u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, "Removed Wns alert for [Id = {2}][ListId = {0}][NotificationId = {1}]", list.ID, notificationId, guid);
			return true;
		}
		return false;
	}

	internal static bool IsValidWnsChannel(ISPWnsConfigurationSettings WnsSettings, Uri channel)
	{
		if (channel.Scheme == Uri.UriSchemeHttps)
		{
			return channel.Host.EndsWith(WnsSettings.ChannelScope, StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	internal SPWnsNotifcationMgr()
	{
	}

	internal void Init(Guid databaseId)
	{
		ULS.SendTraceTag(4478676u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Initializing WnsNotificationMgr for databaseId {0}. ", databaseId);
		if (databaseId == Guid.Empty)
		{
			ULS.SendTraceTag(4478677u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "DatabaseId is empty.");
			return;
		}
		m_db = SPFarm.LocalOrThrow.GetObject(databaseId) as SPContentDatabase;
		if (m_db == null)
		{
			ULS.SendTraceTag(4478678u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Unexpected, "DatabaseId is null.");
			return;
		}
		if (m_db.WebApplication == null)
		{
			ULS.SendTraceTag(4478679u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Unexpected, "WebApplication is null.");
			return;
		}
		SPWnsConfigurationSettings wnsConfigurationSettings = m_db.WebApplication.WnsConfigurationSettings;
		Init(new SPWnsAuthorizationTokenProvider(wnsConfigurationSettings), wnsConfigurationSettings, new SPWnsSubscriptionManager(m_db));
	}

	internal void Init(ISPWnsAuthTokenProvider authTokenProvider, ISPWnsConfigurationSettings settings, ISPWnsSubscriptionManager subscriptionMgr)
	{
		m_WnsAuthTokenProvider = authTokenProvider;
		m_WnsSubscriptionManager = subscriptionMgr;
		m_settings = settings;
		m_rgwnr = new List<WnsNotificationRequest>();
		m_rgwnrProcessed = new List<WnsNotificationRequest>();
		m_rgwnrRetry = new List<WnsNotificationRequest>();
		m_batchStatisticsLog = new StringBuilder(128);
		m_nTotalAdded = 0;
		m_nTotalSent = 0;
		m_nTotalRetried = 0;
		m_nTotalExpired = 0;
		m_nTotalProcessed = 0;
		m_nTotalTimedOut = 0;
		m_nTotalError = 0;
	}

	internal void AddToQueue(Guid siteId, Guid webId, Guid listId, Guid alertId, int userId, string WnsChannel, string wnsThrottleExpireTime)
	{
		if (m_rgwnr == null)
		{
			ULS.SendTraceTag(4478680u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Init() has not been called.");
			throw new NotSupportedException();
		}
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableWns))
		{
			ULS.SendTraceTag(7968386u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, "WNS has been disabled.");
			return;
		}
		if (ParseChannelTimeoutString(wnsThrottleExpireTime) > DateTime.UtcNow)
		{
			ULS.SendTraceTag(7968387u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Notification requested to be added before channel expiration time. Ignoring.");
			return;
		}
		WnsNotificationRequest wnsNotificationRequest = new WnsNotificationRequest();
		wnsNotificationRequest.SiteId = siteId;
		wnsNotificationRequest.WebId = webId;
		wnsNotificationRequest.ListId = listId;
		wnsNotificationRequest.AlertId = alertId;
		wnsNotificationRequest.UserId = userId;
		wnsNotificationRequest.WnsChannel = WnsChannel;
		ULS.SendTraceTag(4478681u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Adding Wns Notification to queue: {0}.  Site: {1} List: {2} Alert: {3} UserId: {4}", wnsNotificationRequest.WnsChannel, wnsNotificationRequest.SiteId, wnsNotificationRequest.ListId, wnsNotificationRequest.AlertId, wnsNotificationRequest.UserId);
		m_rgwnr.Add(wnsNotificationRequest);
		m_nTotalAdded++;
		if (m_rgwnr.Count >= m_settings.NotificationBatchSize)
		{
			FlushQueueInternal();
		}
	}

	internal void FlushQueue()
	{
		FlushQueueInternal();
		long num = 0L;
		long num2 = long.MaxValue;
		int num3 = 0;
		foreach (WnsNotificationRequest item in m_rgwnrProcessed)
		{
			TimeSpan wnsReponseTime = item.WnsReponseTime;
			if (wnsReponseTime != TimeSpan.MinValue)
			{
				long num4 = (long)wnsReponseTime.TotalMilliseconds;
				num2 = ((num4 < num2) ? num4 : num2);
				num = ((num4 > num) ? num4 : num);
			}
			if (!item.Error)
			{
				continue;
			}
			if (item.Status == HttpStatusCode.Gone)
			{
				try
				{
					ULS.SendTraceTag(4478682u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Wns Notification channel is gone. Deleting alert. Channel: {0} Site: {1} List: {2} Alert: {3} UserId: {4}", item.WnsChannel, item.SiteId, item.ListId, item.AlertId, item.UserId);
					m_WnsSubscriptionManager.DeleteSubscription(item.SiteId, item.AlertId, item.UserId);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(5007108u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Ignoring error while trying to delete Wns Notification channel. Channel: {0} Site: {1} List: {2} Alert: {3} UserId: {4} Exception {5}", item.WnsChannel, item.SiteId, item.ListId, item.AlertId, item.UserId, ex);
				}
			}
			else if (item.Status == HttpStatusCode.NotAcceptable && item.ChannelThrottleTimeout != 0)
			{
				try
				{
					ULS.SendTraceTag(7968388u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Wns Notification channel has been throttled. Updating channel throttle timeout. Channel: {0} Site: {1} List: {2} Alert: {3} Timeout: {4}", item.WnsChannel, item.SiteId, item.ListId, item.AlertId, item.ChannelThrottleTimeout);
					num3++;
					string channelTimeout = ConvertChannelTimeoutToString(item.ChannelThrottleTimeout);
					m_WnsSubscriptionManager.SetChannelTimeout(item.SiteId, item.WebId, item.AlertId, channelTimeout);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(7968389u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Ignoring error while trying to update Wns Notification channel with channel timeout. Channel: {0} Site: {1} List: {2} Alert: {3} Exception {4}", item.WnsChannel, item.SiteId, item.ListId, item.AlertId, ex2);
				}
			}
		}
		FlushBatchStatisticsLog();
		ULS.PerfmonIncrement(PCID.WnsNotificationSuccess, m_nTotalSent);
		ULS.PerfmonIncrement(PCID.WnsNotificationFailures, m_nTotalTimedOut + m_nTotalError);
		ULS.SendTraceTag(4478683u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, "Wns FlushQueue() completed. Added: {0} Sent: {1} Retried: {2} Expired: {3} Processed: {4} TimedOut: {5} Error: {6} [MinResponseTime:{7}ms][MaxResponseTime:{8}ms][Throttled:{9}]", m_nTotalAdded, m_nTotalSent, m_nTotalRetried, m_nTotalExpired, m_nTotalProcessed, m_nTotalTimedOut, m_nTotalError, num2, num, num3);
		m_rgwnr = null;
		m_rgwnrProcessed = null;
		m_rgwnrRetry = null;
	}

	private void FlushQueueInternal()
	{
		ULS.SendTraceTag(4478684u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Flushing Wns Notification Queue");
		DoNotifications();
		while (m_rgwnrRetry.Count != 0)
		{
			ULS.SendTraceTag(4478685u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Retry DoNotifications. Count: {0}", m_rgwnrRetry.Count);
			foreach (WnsNotificationRequest item in m_rgwnrRetry)
			{
				item.Reset();
				m_rgwnr.Add(item);
			}
			m_rgwnrRetry.Clear();
			DoNotifications();
		}
		if (m_rgwnr.Count != 0)
		{
			ULS.SendTraceTag(4478686u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Request queue not empty at end of FlushQueueInternal.");
		}
	}

	private void DoNotifications()
	{
		ULS.SendTraceTag(5007109u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "{0} Wns notifications to process.", m_rgwnr.Count);
		if (m_rgwnr.Count == 0)
		{
			return;
		}
		int count = m_rgwnr.Count;
		SPExecutionTimeCounter sPExecutionTimeCounter = new SPExecutionTimeCounter(m_settings.NotificationBatchTimeout);
		using (new SPMonitoredScope(false, 0u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "BatchSendWnsNotifications", true, true, true, null, sPExecutionTimeCounter))
		{
			string authorizationToken = m_WnsAuthTokenProvider.GetAuthorizationToken();
			if (authorizationToken == null)
			{
				ULS.SendTraceTag(4478689u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Could not get an authorization token for Wns to send current queue of {0} notifications. Ensure current Wns settings are correct.", m_rgwnr.Count);
				return;
			}
			int num = 0;
			while (num < m_rgwnr.Count)
			{
				using (new SPMonitoredScope(false, m_settings.NotificationBatchTimeout, 0u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Sending Wns notification", true, true, true, null))
				{
					WnsNotificationRequest wnsNotificationRequest = m_rgwnr[num];
					ULS.SendTraceTag(4478690u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Creating WnsNotification to channel: {0}.  Site: {1} List: {2} Alert: {3} UserId: {4}", wnsNotificationRequest.WnsChannel, wnsNotificationRequest.SiteId, wnsNotificationRequest.ListId, wnsNotificationRequest.AlertId, wnsNotificationRequest.UserId);
					Uri uri = new Uri(wnsNotificationRequest.WnsChannel);
					if (!IsValidWnsChannel(m_settings, uri))
					{
						ULS.SendTraceTag(4478691u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Channel URI is not valid: {0}.  Site: {1} List: {2} Alert: {3} UserId: {4}", wnsNotificationRequest.WnsChannel, wnsNotificationRequest.SiteId, wnsNotificationRequest.ListId, wnsNotificationRequest.AlertId, wnsNotificationRequest.UserId);
						num++;
						continue;
					}
					try
					{
						wnsNotificationRequest.WebRequest = (HttpWebRequest)WebRequest.Create(uri);
						wnsNotificationRequest.WebRequest.Method = "POST";
						wnsNotificationRequest.WebRequest.Headers.Add("X-Wns-Type", "Wns/raw");
						wnsNotificationRequest.WebRequest.Headers.Add("X-Wns-RequestForStatus", "false");
						wnsNotificationRequest.WebRequest.Headers.Add(HttpRequestHeader.Authorization, string.Format(CultureInfo.InvariantCulture, "Bearer {0}", new object[1] { authorizationToken }));
						wnsNotificationRequest.WebRequest.ContentType = "application/octet-stream";
						wnsNotificationRequest.WebRequest.KeepAlive = true;
						wnsNotificationRequest.MarkRequestSent();
						using (Stream stream = wnsNotificationRequest.WebRequest.GetRequestStream())
						{
							stream.WriteByte(1);
						}
						wnsNotificationRequest.Result = wnsNotificationRequest.WebRequest.BeginGetResponse(null, null);
					}
					catch (WebException e)
					{
						HandleWebException(e, wnsNotificationRequest);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(4478722u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Failure sending Wns notification. Exception: {0} Channel: {1}", ex.Message, wnsNotificationRequest.WnsChannel);
						wnsNotificationRequest.MarkResponseReceived();
						wnsNotificationRequest.Error = true;
					}
					if (wnsNotificationRequest.Error)
					{
						m_rgwnr.RemoveAt(num);
						if (wnsNotificationRequest.Status != HttpStatusCode.Gone)
						{
							m_nTotalError++;
						}
						if (ShouldRetry(wnsNotificationRequest))
						{
							if (IsAuthRetryError(wnsNotificationRequest.Status))
							{
								m_WnsAuthTokenProvider.ClearAuthorizationToken(authorizationToken);
							}
							AddRequestToRetry(wnsNotificationRequest);
						}
						else
						{
							m_rgwnrProcessed.Add(wnsNotificationRequest);
							m_nTotalProcessed++;
						}
					}
					else
					{
						m_nTotalSent++;
						num++;
					}
				}
			}
			DateTime dateTime = DateTime.Now + TimeSpan.FromMilliseconds(m_settings.NotificationBatchTimeout);
			while (true)
			{
				List<WaitHandle> list = new List<WaitHandle>();
				int num2 = 0;
				while (num2 < m_rgwnr.Count)
				{
					WnsNotificationRequest wnsNotificationRequest2 = m_rgwnr[num2];
					if (wnsNotificationRequest2.Result.IsCompleted)
					{
						try
						{
							HttpWebResponse httpWebResponse = wnsNotificationRequest2.WebRequest.EndGetResponse(wnsNotificationRequest2.Result) as HttpWebResponse;
							wnsNotificationRequest2.Status = httpWebResponse.StatusCode;
							httpWebResponse.Close();
							wnsNotificationRequest2.MarkResponseReceived();
						}
						catch (WebException e2)
						{
							HandleWebException(e2, wnsNotificationRequest2);
						}
						catch (Exception ex2)
						{
							ULS.SendTraceTag(4478724u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Failure getting Wns notification response. Exception: {0} Channel: {1}", ex2.Message, wnsNotificationRequest2.WnsChannel);
							wnsNotificationRequest2.MarkResponseReceived();
							wnsNotificationRequest2.Error = true;
						}
						if (wnsNotificationRequest2.Error && wnsNotificationRequest2.Status != HttpStatusCode.Gone)
						{
							m_nTotalError++;
						}
						m_rgwnr.RemoveAt(num2);
						if (ShouldRetry(wnsNotificationRequest2))
						{
							if (IsAuthRetryError(wnsNotificationRequest2.Status))
							{
								m_WnsAuthTokenProvider.ClearAuthorizationToken(authorizationToken);
							}
							AddRequestToRetry(wnsNotificationRequest2);
						}
						else
						{
							m_rgwnrProcessed.Add(wnsNotificationRequest2);
							m_nTotalProcessed++;
						}
					}
					else
					{
						list.Add(wnsNotificationRequest2.Result.AsyncWaitHandle);
						num2++;
					}
				}
				if (m_rgwnr.Count == 0)
				{
					break;
				}
				int num3 = WaitHandle.WaitAny(list.ToArray(), dateTime - DateTime.Now);
				if (num3 != 258)
				{
					continue;
				}
				foreach (WnsNotificationRequest item in m_rgwnr)
				{
					item.WebRequest.Abort();
					m_rgwnrProcessed.Add(item);
					m_nTotalTimedOut++;
					ULS.SendTraceTag(4478725u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Wns notification request has timed out. Channel: {0}", item.WnsChannel);
				}
				m_rgwnr.Clear();
				break;
			}
			AddToBatchStatisticsLog(count, (long)sPExecutionTimeCounter.ElapsedTime.TotalMilliseconds);
		}
	}

	private bool ShouldRetry(WnsNotificationRequest wnr)
	{
		if (!IsAuthRetryError(wnr.Status) || wnr.AuthFailureRetryCount >= m_settings.MaxAuthFailureRetries)
		{
			if (IsConnectionRetryError(wnr.WebExceptionStatus))
			{
				return wnr.ConnectionFailureRetryCount < m_settings.MaxConnectionFailureRetries;
			}
			return false;
		}
		return true;
	}

	private static bool IsAuthRetryError(HttpStatusCode status)
	{
		return status == HttpStatusCode.Unauthorized;
	}

	private static bool IsConnectionRetryError(WebExceptionStatus status)
	{
		if (status != WebExceptionStatus.SendFailure && status != WebExceptionStatus.ReceiveFailure && status != WebExceptionStatus.ConnectionClosed && status != WebExceptionStatus.KeepAliveFailure && status != WebExceptionStatus.Timeout && status != WebExceptionStatus.RequestCanceled)
		{
			return status == WebExceptionStatus.NameResolutionFailure;
		}
		return true;
	}

	private void HandleWebException(WebException e, WnsNotificationRequest wnr)
	{
		wnr.Error = true;
		wnr.WebExceptionStatus = e.Status;
		wnr.MarkResponseReceived();
		HttpWebResponse httpWebResponse = (HttpWebResponse)e.Response;
		if (httpWebResponse != null)
		{
			wnr.Status = httpWebResponse.StatusCode;
			if (httpWebResponse.StatusCode == HttpStatusCode.NotAcceptable)
			{
				HandleChannelThrottledError(httpWebResponse, wnr);
			}
			return;
		}
		wnr.Status = HttpStatusCode.InternalServerError;
		if (ShouldRetry(wnr))
		{
			ULS.SendTraceTag(5007110u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Expected error getting Wns notification response. Status: {0} Channel: {1}", wnr.Status, wnr.WnsChannel);
			return;
		}
		ULS.SendTraceTag(4478720u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "Failure sending Wns notification. [Status: {1}] [Channel: {2}] [WebException: {0}]", e.Message, wnr.Status, wnr.WnsChannel);
		if (httpWebResponse != null)
		{
			string[] array = c_WnsResponseHeaders;
			foreach (string text in array)
			{
				ULS.SendTraceTag(4478721u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "Wns Notification Header [Channel: {2}] {0} = {1}", text, httpWebResponse.Headers[text], wnr.WnsChannel);
			}
		}
	}

	private void HandleChannelThrottledError(HttpWebResponse resp, WnsNotificationRequest wnr)
	{
		string a = resp.Headers["X-WNS-Status"];
		if (!string.Equals(a, "channelthrottled", StringComparison.OrdinalIgnoreCase))
		{
			return;
		}
		string text = resp.Headers["X-WNS-CONTINUE-AFTER"];
		ULS.SendTraceTag(7968390u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "ContinueAfterValue Header from Wns. {0}", text ?? "-1");
		uint result = m_settings.DefaultContinueAfterSeconds;
		if (text != null && uint.TryParse(text, out result))
		{
			if (result < m_settings.MinContinueAfterSeconds || result > m_settings.MaxContinueAfterSeconds)
			{
				ULS.SendTraceTag(7968391u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "ContinueAfterValue Header from Wns is out of supported range. Resorting to default [Original:{0}][Fallback:{1}]", result, m_settings.DefaultContinueAfterSeconds);
				result = m_settings.DefaultContinueAfterSeconds;
			}
			wnr.ChannelThrottleTimeout = result;
		}
	}

	private void AddRequestToRetry(WnsNotificationRequest wnr)
	{
		if (ShouldRetry(wnr))
		{
			bool flag = wnr.AuthFailureRetryCount == 0 && wnr.ConnectionFailureRetryCount == 0;
			if (IsAuthRetryError(wnr.Status))
			{
				wnr.AuthFailureRetryCount++;
			}
			if (IsConnectionRetryError(wnr.WebExceptionStatus))
			{
				wnr.ConnectionFailureRetryCount++;
			}
			m_rgwnrRetry.Add(wnr);
			if (flag)
			{
				m_nTotalRetried++;
			}
		}
	}

	private void AddToBatchStatisticsLog(int count, long duration)
	{
		string text = string.Format(CultureInfo.InvariantCulture, "[{0},{1}]", new object[2] { count, duration });
		if (m_batchStatisticsLog.Length + text.Length > 128)
		{
			FlushBatchStatisticsLog();
		}
		m_batchStatisticsLog.Append(text);
	}

	private void FlushBatchStatisticsLog()
	{
		ULS.SendTraceTag(7968392u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, m_batchStatisticsLog.ToString());
		m_batchStatisticsLog.Clear();
	}

	private string ConvertChannelTimeoutToString(uint channelTimeout)
	{
		return DateTime.UtcNow.AddSeconds(channelTimeout).ToString("u", CultureInfo.InvariantCulture);
	}

	private DateTime ParseChannelTimeoutString(string channelTimeoutStr)
	{
		DateTime result = DateTime.MinValue;
		if (!DateTime.TryParseExact(channelTimeoutStr, "u", CultureInfo.InvariantCulture, DateTimeStyles.None, out result))
		{
			result = DateTime.MinValue;
		}
		return result;
	}
}
