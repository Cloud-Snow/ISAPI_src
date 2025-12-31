using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.Serialization.Json;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.Script.Services;
using System.Web.Services;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.IdentityModel.Claims;
using Microsoft.O365.ResourceDiscovery;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Delve;
using Microsoft.Office.Server.Search.DelveApi;
using Microsoft.Office.Server.Search.DelveApi.DataAccess;
using Microsoft.Office.Server.Search.Internal.UI.Pulse;
using Microsoft.Office.Server.Search.REST;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class Me : LayoutsPageBase
{
	public class YammerDocumentResponse
	{
		public string Id;

		public int Count;
	}

	private class FlushingControl : Control
	{
		private Action onRendered;

		public FlushingControl(Action onRendered)
		{
			this.onRendered = onRendered;
		}

		public override void RenderControl(HtmlTextWriter writer)
		{
			HttpContext.Current.Response.Flush();
			onRendered();
		}
	}

	private const string ServerQueryDataKey = "serverQueryData";

	private const string AadObjectIDParameterKey = "uid";

	private const string AadUserNameParameterKey = "UserName";

	private const string OriginParameterKey = "origin";

	private const string AppInsightsDevKey = "61d652fd-d340-4de6-8775-60b2410a2a50";

	private const string AppInsightsDogfoodKey = "73484049-1e0e-4979-a69f-e622b8a68449";

	private const string defaultLanguage = "en-US";

	private const string YammerCountsApi = "https://api.yammer.com/api/v1/count_messages_by_ogos";

	internal const string AzureCdn = "https://spowexdevrc.azurewebsites.net/rc/";

	internal const string LatestBuildNumber = "16.00.latest";

	private const int maxCountOfPeopleMRUList = 10;

	private static readonly Dictionary<ExpFeatureId, string> pulseFlights = new Dictionary<ExpFeatureId, string>
	{
		{
			ExpFeatureId.PulseWebActivityTags,
			"ActivityTags"
		},
		{
			ExpFeatureId.PulseWebBlogging,
			"Blog"
		},
		{
			ExpFeatureId.PulseWebFallbackCards,
			"FallbackCards"
		},
		{
			ExpFeatureId.PulseWebYammer,
			"Yammer"
		},
		{
			ExpFeatureId.PulseWebYammerAuth,
			"YammerAuth"
		},
		{
			ExpFeatureId.DelveViralNotification,
			"ViralNotification"
		},
		{
			ExpFeatureId.DelveAvailability,
			"DelveAvailability"
		},
		{
			ExpFeatureId.PulseWebTNarrow,
			"TNarrow"
		},
		{
			ExpFeatureId.DelveFirstRun,
			"FirstRun"
		},
		{
			ExpFeatureId.PulseWebStoryCards,
			"StoryCards"
		},
		{
			ExpFeatureId.PulseWebTopicActions,
			"TopicActions"
		},
		{
			ExpFeatureId.PulseWebVideoCards,
			"VideoCards"
		},
		{
			ExpFeatureId.PulseWebExternalContent,
			"ExternalContent"
		},
		{
			ExpFeatureId.PulseWebPeopleListMRU,
			"PeopleMRU"
		},
		{
			ExpFeatureId.PulseWebDelveApiPeopleQueries,
			"DelveApiPeopleQueries"
		},
		{
			ExpFeatureId.DelveExecuteQueryOnServer,
			"ExecuteQueryOnServer"
		},
		{
			ExpFeatureId.PulseWebAddDocuments,
			"AddDocuments"
		},
		{
			ExpFeatureId.PulseWebPeoplePages,
			"PeoplePages"
		},
		{
			ExpFeatureId.PulseWebSocialReadingList,
			"SocialReadingList"
		},
		{
			ExpFeatureId.PulseWebPadlock,
			"PulsePadlock"
		},
		{
			ExpFeatureId.PulseWebNonIndexedUsers,
			"TrendingInTenantFallback"
		},
		{
			ExpFeatureId.PulseWebAATest,
			"PulseWebAATest"
		},
		{
			ExpFeatureId.PulseWebResourceCatalog,
			"ResourceCatalog"
		},
		{
			ExpFeatureId.PulseWebForceFallback,
			"ForceFallback"
		},
		{
			ExpFeatureId.PulseWebAttachments,
			"Attachments"
		},
		{
			ExpFeatureId.ProfileHeaderIntegration,
			"ProfileHeaderIntegration"
		},
		{
			ExpFeatureId.PulseWebSwitch,
			"Switch"
		},
		{
			ExpFeatureId.PulseWebSwitchActivityTags,
			"SwitchActivityTags"
		},
		{
			ExpFeatureId.PulseWebSwitchFinale,
			"SwitchFinale"
		},
		{
			ExpFeatureId.PulseWebAttachmentErrorMessage,
			"AttachmentErrorMessage"
		},
		{
			ExpFeatureId.PulseWebEnableStories,
			"EnableStories"
		},
		{
			ExpFeatureId.PulseWebInstantPeopleSearch,
			"InstantPeopleSearch"
		},
		{
			ExpFeatureId.PulseWebHybrid,
			"Hybrid"
		},
		{
			ExpFeatureId.PulseWebSharingDialog,
			"SharingDialog"
		},
		{
			ExpFeatureId.DelveFollowingDocs,
			"FollowingDocs"
		},
		{
			ExpFeatureId.PointPublishingNewFriendlyUrls,
			"NewBlogUrls"
		},
		{
			ExpFeatureId.PointPublishingUsePPStart,
			"BlogUsePPStart"
		},
		{
			ExpFeatureId.GeneralSiteProvAddPersonal,
			"NewBlogProvisioningPipeline"
		},
		{
			ExpFeatureId.PulseWebContentTypeFilter,
			"ContentTypeFilter"
		},
		{
			ExpFeatureId.PulseWebBoardsTidbits,
			"BoardsTidbits"
		},
		{
			ExpFeatureId.PulseWebMonitoringNextGen,
			"MonitoringNextGen"
		},
		{
			ExpFeatureId.PulseWebClientFlight0,
			"ClientFlight0"
		},
		{
			ExpFeatureId.PulseWebClientFlight1,
			"ClientFlight1"
		},
		{
			ExpFeatureId.PulseWebClientFlight2,
			"ClientFlight2"
		},
		{
			ExpFeatureId.PulseWebClientFlight3,
			"ClientFlight3"
		},
		{
			ExpFeatureId.PulseWebClientFlight4,
			"ClientFlight4"
		},
		{
			ExpFeatureId.PulseWebClientFlight5,
			"ClientFlight5"
		},
		{
			ExpFeatureId.PulseWebClientFlight6,
			"ClientFlight6"
		},
		{
			ExpFeatureId.PulseWebClientFlight7,
			"ClientFlight7"
		},
		{
			ExpFeatureId.PulseWebClientFlight8,
			"ClientFlight8"
		},
		{
			ExpFeatureId.PulseWebClientFlight9,
			"ClientFlight9"
		},
		{
			ExpFeatureId.PulseWebClientFlight10,
			"ClientFlight10"
		},
		{
			ExpFeatureId.PulseWebClientFlight11,
			"ClientFlight11"
		},
		{
			ExpFeatureId.PulseWebClientFlight12,
			"ClientFlight12"
		},
		{
			ExpFeatureId.PulseWebClientFlight13,
			"ClientFlight13"
		},
		{
			ExpFeatureId.PulseWebClientFlight14,
			"ClientFlight14"
		},
		{
			ExpFeatureId.PulseWebClientFlight15,
			"ClientFlight15"
		},
		{
			ExpFeatureId.PulseWebClientFlight16,
			"ClientFlight16"
		},
		{
			ExpFeatureId.PulseWebClientFlight17,
			"ClientFlight17"
		},
		{
			ExpFeatureId.PulseWebClientFlight18,
			"ClientFlight18"
		},
		{
			ExpFeatureId.PulseWebClientFlight19,
			"ClientFlight19"
		},
		{
			ExpFeatureId.PulseWebClientFlight20,
			"ClientFlight20"
		},
		{
			ExpFeatureId.PulseWebClientFlight21,
			"ClientFlight21"
		},
		{
			ExpFeatureId.PulseWebClientFlight22,
			"ClientFlight22"
		},
		{
			ExpFeatureId.PulseWebClientFlight23,
			"ClientFlight23"
		},
		{
			ExpFeatureId.PulseWebClientFlight24,
			"ClientFlight24"
		},
		{
			ExpFeatureId.PulseWebClientFlight25,
			"ClientFlight25"
		}
	};

	private static readonly Guid LocalPeopleSourceGuid = new Guid("B09A7990-05EA-4AF9-81EF-EDFAB16C4E31");

	private static readonly TimeSpan DelveAvailabilityQueryTimeout = TimeSpan.FromMilliseconds(5000.0);

	private static readonly string[] pulseWebSupportedLanguages = new string[46]
	{
		"en-US", "es-ES", "ja-JP", "tr-TR", "fr-FR", "de-DE", "nb-NO", "ru-RU", "bg-BG", "ca-ES",
		"cs-CZ", "nl-NL", "da-DK", "el-GR", "et-EE", "eu-ES", "fi-FI", "gl-ES", "hr-HR", "hu-HU",
		"id-ID", "it-IT", "kk-KZ", "ko-KR", "lv-LV", "lt-LT", "ms-MY", "pl-PL", "pt-BR", "pt-PT",
		"ro-RO", "sk-SK", "sl-SI", "sv-SE", "th-TH", "uk-UA", "vi-VN", "zh-CN", "zh-TW", "ar-SA",
		"he-IL", "hi-IN", "sr-latn-CS", "sr-latn-RS", "sr-cyrl-CS", "sr-cyrl-RS"
	};

	private Lazy<UserProfile> userProfile;

	private Lazy<CultureInfo> culture;

	protected HtmlGenericControl configScript;

	protected HtmlGenericControl head;

	protected HtmlGenericControl body;

	protected HtmlGenericControl preCultureFlushScripts;

	protected HtmlGenericControl postCultureFlushScripts;

	protected HtmlGenericControl flushingContainer;

	protected HtmlGenericControl availabilityContainer;

	protected HtmlGenericControl availabilityFlushScripts;

	private Microsoft.Office.Server.Search.Internal.UI.Pulse.PulseQuery cardsQuery;

	private Microsoft.Office.Server.Search.Internal.UI.Pulse.PulseQuery personsQuery;

	private Microsoft.Office.Server.Search.Internal.UI.Pulse.QueryResultControl queryResultControl;

	private static readonly bool defaultOptInAndOutStatus = true;

	private Lazy<ResourceCatalogPackage> resourceCatalog;

	internal Task<int> GetDelveServiceAvailabilityTask;

	private SPReliabilityMonitor pageMonitor;

	internal static bool IsMobile
	{
		get
		{
			if (!string.IsNullOrEmpty(HttpContext.Current.Request.UserAgent))
			{
				return HttpContext.Current.Request.Browser.IsMobileDevice;
			}
			return false;
		}
	}

	internal bool IsGraphEnabledForCurrentUser
	{
		get
		{
			using (new SPMonitoredScope("IsGraphEnabledForCurrentUser", TraceSeverity.Medium))
			{
				try
				{
					return GetGraphEnabledValueFromUserProfile(userProfile.Value);
				}
				catch (Exception ex)
				{
					SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
					{
						{ "EventType", "Availability" },
						{
							"Message",
							"Failed to read user's OfficeGraphEnabled setting: " + ex.ToString()
						}
					});
				}
			}
			return defaultOptInAndOutStatus;
		}
	}

	public Me()
	{
		culture = new Lazy<CultureInfo>(GetUserCultureInfo);
		Func<ResourceCatalogPackage> valueFactory = () => Microsoft.Office.Server.Search.Internal.UI.Pulse.ResourceCatalogUtils.GetResourceCatalogPackage(base.Request);
		resourceCatalog = new Lazy<ResourceCatalogPackage>(valueFactory);
		userProfile = new Lazy<UserProfile>(GetCurrentUserProfile);
	}

	protected override void OnError(EventArgs e)
	{
		base.OnError(e);
		Exception lastError = base.Server.GetLastError();
		ULS.SendTraceTag(7688403u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, (lastError != null) ? lastError.ToString() : "PageLifecycle failed");
		pageMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7627979u), lastError);
	}

	protected override void OnUnload(EventArgs e)
	{
		base.OnUnload(e);
		pageMonitor.Success();
		pageMonitor.Dispose();
	}

	protected override void OnPreInit(EventArgs e)
	{
		pageMonitor = new SPReliabilityMonitor("DelveMeAspx-PageLifecycle", TaggingUtilities.ReserveTag(7627976u), TaggingUtilities.ReserveTag(7627977u), TaggingUtilities.ReserveTag(7627978u));
		if (base.Request == null)
		{
			pageMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394256u), "HttpRequest is null");
		}
		else if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.PulseWebRedirectToNewURL))
		{
			UriBuilder uriBuilder = new UriBuilder("https://delve.office.com/delve.aspx");
			uriBuilder.Query = base.Request.Url.Query;
			ULS.SendTraceTag(8459091u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Redirecting to new delve URL");
			pageMonitor.Success();
			base.Response.Redirect(uriBuilder.Uri.ToString());
		}
		else if ((Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.IsAndroidAppPromoEnabled() && Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.IsSupportedAndroidMobileRequest(base.Request)) || (Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.IsIOSAppPromoEnabled() && Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.IsSupportedIOSMobileRequest(base.Request)))
		{
			if (base.Site == null)
			{
				pageMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8394257u), "Site is null");
			}
			else
			{
				bool result = true;
				if (base.Request.Cookies["DelveAppShowPromoPage"] == null)
				{
					pageMonitor.Success();
					base.Response.Redirect(Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.GetLayoutsFullPath(base.Site, "DelveAppPromo.aspx"));
				}
				else if (bool.TryParse(base.Request.Cookies["DelveAppShowPromoPage"].Value, out result) && result)
				{
					pageMonitor.Success();
					base.Response.Redirect(Microsoft.Office.Server.Search.Internal.UI.Pulse.MobileUtils.GetLayoutsFullPath(base.Site, "DelveAppPromo.aspx"));
				}
			}
		}
		base.OnPreInit(e);
		if (!string.IsNullOrEmpty(base.Request.QueryString["uid"]))
		{
			HandleAadObjectIdRequest();
		}
	}

	protected override void OnInit(EventArgs e)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-OnInit-FlightCheck", TaggingUtilities.ReserveTag(6636384u), TaggingUtilities.ReserveTag(6636385u), TaggingUtilities.ReserveTag(6636386u));
		base.OnInit(e);
		if (Microsoft.Office.Server.Search.Administration.XamHeartbeatUserHelper.IsCurrentUserXamHeartbeatUser())
		{
			ULS.SendTraceTag(7209297u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "User is identified as XamHb user");
		}
		else if (IsCurrentUserExternalUser())
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8419298u), "External user - HandleAccessDenied");
			ULS.SendTraceTag(8397579u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "User is identified external user");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		else if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWeb))
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6636387u), "PulseWeb flight not enabled - HandleAccessDenied");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		try
		{
			StartDelveQueries();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7688404u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7431069u), ex);
		}
		try
		{
			StartDelveAvailabilityQuery();
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(7872649u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex2.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7872650u), ex2);
		}
		sPReliabilityMonitor.Success();
	}

	protected override void OnPreRender(EventArgs e)
	{
		using (new SPMonitoredScope("OnPreRender", TraceSeverity.Medium))
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-OnPreRender", TaggingUtilities.ReserveTag(6636416u), TaggingUtilities.ReserveTag(6636417u), TaggingUtilities.ReserveTag(6636418u));
			Page.Header.Title = "Delve";
			AddBrowserCompatibilityScript();
			bool flag = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWebTNarrow);
			if (IsMobile)
			{
				SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
				{
					{ "EventType", "usage" },
					{
						"Message",
						$"ClientType#{{\"Mobile\":true,UserAgent:\"{HttpContext.Current.Request.UserAgent}\",\"details\":{{}}}}"
					}
				});
				if (flag)
				{
					HtmlMeta htmlMeta = new HtmlMeta();
					htmlMeta.Name = "viewport";
					htmlMeta.Content = "user-scalable=0, width=device-width, initial-scale=1.0, maximum-scale=1.0";
					Page.Header.Controls.Add(htmlMeta);
				}
			}
			else
			{
				SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
				{
					{ "EventType", "usage" },
					{
						"Message",
						$"ClientType#{{\"Mobile\":false,\"details\":{{}}}}"
					}
				});
			}
			AddPreCultureFlushPulseScriptsToPage();
			flushingContainer.Controls.Add(new FlushingControl(WritePostCultureFlushContent));
			AddQueryOnServerControls();
			if (IsDelveAvailabilityFlightEnabled())
			{
				availabilityContainer.Controls.Add(new FlushingControl(WaitForDelveAvailabilityResult));
			}
			sPReliabilityMonitor.Success();
		}
	}

	private void HandleAadObjectIdRequest()
	{
		string text = string.Empty;
		bool flag = false;
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Pulse-AadObjectID-Navigation", TaggingUtilities.ReserveTag(8261769u), TaggingUtilities.ReserveTag(8261770u), TaggingUtilities.ReserveTag(8261771u)))
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			if (base.Request.QueryString["origin"] != null && Guid.TryParse(base.Request.QueryString["origin"], out var result))
			{
				dictionary.Add("TrackingGuid", result);
			}
			if (Guid.TryParse(base.Request.QueryString["uid"], out var result2))
			{
				dictionary.Add("AadObjectID", result2);
				try
				{
					Microsoft.Office.Server.Search.REST.SearchService searchService = new Microsoft.Office.Server.Search.REST.SearchService();
					string querytext = $"AadObjectID:{result2}";
					string selectProperties = "UserName";
					Microsoft.Office.Server.Search.REST.SearchResult results = searchService.Query(querytext, null, enableInterleaving: true, LocalPeopleSourceGuid, null, 0, 10, 0, selectProperties, -1, null, null, null, null, enableStemming: true, trimDuplicates: true, 15000, enableNicknames: false, enablePhonetic: false, enableFQL: false, null, bypassResultTypes: true, processBestBets: true, "PulseWebAadObjectIDNavigation", default(Guid), null, null, 0L);
					string userNameFromSearchResultOrDefault = GetUserNameFromSearchResultOrDefault(results);
					if (userNameFromSearchResultOrDefault != null)
					{
						text = $"{base.Request.Url.AbsolutePath}?p={userNameFromSearchResultOrDefault}";
						foreach (string key in base.Request.QueryString.Keys)
						{
							if (!key.Equals("uid"))
							{
								text = $"{text}&{key}={base.Request.QueryString[key]}";
							}
						}
						dictionary.Add("UserName", userNameFromSearchResultOrDefault);
						dictionary.Add("RedirectUrl", text);
						flag = true;
						sPReliabilityMonitor.Success();
					}
					else
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8261773u), "User not found by aadObjectID", dictionary);
						ULS.SendTraceTag(8261774u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "No user with AadObjectID: {0}", result2);
					}
				}
				catch (Exception ex)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8261775u), ex, dictionary);
					ULS.SendTraceTag(8261776u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Exception while querying for user with AadObjectID {0} - {1}", result2, ex);
				}
			}
			else
			{
				dictionary.Add("Parameter", base.Request.QueryString["uid"]);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8261777u), "Given uid value is not a valid GUID", dictionary);
				ULS.SendTraceTag(8261778u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Invalid parameter specified: {0}:{1}", "uid", base.Request.QueryString["uid"]);
			}
		}
		if (flag)
		{
			base.Response.Redirect(text);
		}
	}

	private string GetUserNameFromSearchResultOrDefault(Microsoft.Office.Server.Search.REST.SearchResult results)
	{
		if (results != null && results.PrimaryQueryResult != null && results.PrimaryQueryResult.RelevantResults != null && results.PrimaryQueryResult.RelevantResults.Table != null && results.PrimaryQueryResult.RelevantResults.Table.Rows != null && results.PrimaryQueryResult.RelevantResults.Table.Rows.Count > 0)
		{
			string text = results.PrimaryQueryResult.RelevantResults.Table.Rows[0]["UserName"].ToString();
			if (!string.IsNullOrEmpty(text))
			{
				return text;
			}
		}
		return null;
	}

	private void AddPreCultureFlushPulseScriptsToPage()
	{
		AddExternalJsToControl(resourceCatalog.Value.GetResourceUrl("pulseprereqs", CultureInfo.InvariantCulture, Page), preCultureFlushScripts);
		AddExternalJsToControl(resourceCatalog.Value.GetResourceUrl("pulsemvvm", CultureInfo.InvariantCulture, Page), preCultureFlushScripts);
		AddAppInsightsScript();
	}

	private void WritePostCultureFlushContent()
	{
		AddExternalJsToControl(resourceCatalog.Value.GetResourceUrl("pulsestrings", culture.Value, Page), postCultureFlushScripts);
		AddConfigurationControl();
	}

	private void AddSharePointJsToHead(string url)
	{
		head.Controls.Add(new ScriptLink
		{
			Language = "javascript",
			Defer = false,
			Name = url,
			Localizable = false
		});
	}

	private void AddExternalJsToControl(string url, Control c)
	{
		c.Controls.Add(new LiteralControl
		{
			Text = "<script src='" + SPHttpUtility.HtmlUrlAttributeEncode(url) + "'></script>"
		});
	}

	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
		if (IsQueryOnServerEnabled())
		{
			writer.Flush();
			HttpContext.Current.Response.Flush();
			queryResultControl.WaitTillFinished();
		}
	}

	private void AddQueryOnServerControls()
	{
		if (IsQueryOnServerEnabled())
		{
			Page.Controls.Add(queryResultControl);
		}
	}

	internal static string[] GetActiveFlights()
	{
		IEnumerable<string> source = from item in pulseFlights
			where VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, item.Key)
			select item.Value;
		return source.ToArray();
	}

	private void AddConfigurationControl()
	{
		using (new SPMonitoredScope("AddConfigurationControl", TraceSeverity.Medium))
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-AddConfigurationControl", TaggingUtilities.ReserveTag(6650012u), TaggingUtilities.ReserveTag(6650013u), TaggingUtilities.ReserveTag(6650014u));
			CultureInfo value = culture.Value;
			CultureInfo cultureInfo = value;
			bool? regionalSettingValue = GetRegionalSettingValue<bool?>("SPS-RegionalSettings-FollowWeb");
			int? calendarType = null;
			DateTimeFormatInfo dateTimeFormatInfo = (DateTimeFormatInfo)value.DateTimeFormat.Clone();
			if (regionalSettingValue != true)
			{
				int? regionalSettingValue2 = GetRegionalSettingValue<int?>("SPS-Locale");
				calendarType = GetRegionalSettingValue<int?>("SPS-CalendarType");
				bool? regionalSettingValue3 = GetRegionalSettingValue<bool?>("SPS-Time24");
				if (regionalSettingValue2.HasValue)
				{
					cultureInfo = new CultureInfo(regionalSettingValue2.Value);
					dateTimeFormatInfo = (DateTimeFormatInfo)cultureInfo.DateTimeFormat.Clone();
					if (regionalSettingValue3.HasValue && regionalSettingValue3 == true)
					{
						dateTimeFormatInfo.ShortTimePattern = ReplaceWith24HourClock(dateTimeFormatInfo.ShortTimePattern);
					}
					else if (!dateTimeFormatInfo.ShortTimePattern.Contains("t"))
					{
						dateTimeFormatInfo.ShortTimePattern = dateTimeFormatInfo.ShortTimePattern.Replace("H", "h") + " tt";
					}
				}
			}
			HtmlGenericControl htmlGenericControl = new HtmlGenericControl("script");
			htmlGenericControl.Attributes["type"] = "text/javascript";
			try
			{
				Dictionary<string, object> dictionary = new Dictionary<string, object>();
				dictionary.Add("userId", SPContext.Current.Web.CurrentUser.SystemUserKey);
				dictionary.Add("userDisplayName", base.Web.CurrentUser.Name);
				dictionary.Add("userEmail", Microsoft.Office.Server.Search.Delve.DelveUtils.GetUserName());
				Guid aadObjectId = Guid.Empty;
				if (Microsoft.Office.Server.Search.Delve.DelveUtils.TryGetAadObjectId(userProfile.Value, out aadObjectId))
				{
					dictionary.Add("userAadObjectId", aadObjectId);
				}
				dictionary.Add("activeFlights", GetActiveFlights());
				dictionary.Add("isMobile", IsMobile);
				dictionary.Add("correlationId", ULS.CorrelationGet());
				dictionary.Add("currentCulture", new CultureInfoWrapper
				{
					name = value.Name,
					lcid = value.LCID,
					dateTimeFormat = dateTimeFormatInfo,
					numberFormat = cultureInfo.NumberFormat,
					calendarType = calendarType
				});
				dictionary.Add("isRTL", value.TextInfo.IsRightToLeft);
				dictionary.Add("isUserOptedOut", !IsGraphEnabledForCurrentUser);
				try
				{
					dictionary.Add("userProfileFlags", Microsoft.Office.Server.Search.Delve.DelveSettings.GetFlags(userProfile.Value));
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7688409u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex.ToString());
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6650015u), ex);
					SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
					{
						{ "EventType", "Availability" },
						{
							"Message",
							"Failed to load user profile flags " + ex.ToString()
						}
					});
					ULS.SendTraceTag(6588486u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to read Delve flags, exception: {0}", ex.ToString());
				}
				dictionary.Add("isYammerEnabled", YammerSwitch.IsEnabled);
				dictionary.Add("isLoggingDisabled", IsClientLoggingDisabled());
				try
				{
					dictionary.Add("pulsePeopleMRU", Microsoft.Office.Server.Search.Delve.DelveSettings.GetPulseMRUPeople(userProfile.Value));
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(7688410u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex2.ToString());
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6898378u), ex2);
				}
				dictionary.Add("rcFiles", resourceCatalog.Value.GetResourceMap(new string[7] { "pulse", "praise", "shell(15|g[12])core(min|).*css", "shell(15|g[12])plus.*css", "shellplus(15|g[12])[mwn]", "shellcore(min|)(15|g[12])(nomvvm|).*", "shell(15|g[12])strings" }, isRegEx: true, value, Page));
				dictionary.Add("useShellLoader", true);
				dictionary.Add("bypassPulseLoad", true);
				try
				{
					dictionary.Add("oneDriveUrl", GetUserPersonalUrl());
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(8717649u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex3.ToString());
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8717650u), ex3);
				}
				InitializeQueryOnServer(dictionary);
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "var g_configData = {0};", new object[1] { new JavaScriptSerializer().Serialize(dictionary) });
				if (value.TextInfo.IsRightToLeft)
				{
					stringBuilder.Append("document.documentElement.dir = 'rtl';");
				}
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "document.documentElement.lang = '{0}';", new object[1] { value.Name });
				htmlGenericControl.InnerHtml = stringBuilder.ToString();
				configScript.Controls.Add(htmlGenericControl);
				LogUserInfo(value.Name);
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(7688411u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex4.ToString());
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6650016u), ex4);
				throw;
			}
			finally
			{
				htmlGenericControl.Dispose();
			}
			sPReliabilityMonitor.Success();
		}
	}

	internal void StartDelveQueries()
	{
		if (IsQueryOnServerEnabled())
		{
			queryResultControl = new Microsoft.Office.Server.Search.Internal.UI.Pulse.QueryResultControl(2);
			cardsQuery = new Microsoft.Office.Server.Search.Internal.UI.Pulse.CardsQuery(base.Site, queryResultControl);
			cardsQuery.ExecuteQuery();
			personsQuery = new Microsoft.Office.Server.Search.Internal.UI.Pulse.PersonsQuery(base.Site, queryResultControl);
			personsQuery.ExecuteQuery();
		}
	}

	internal void InitializeQueryOnServer(IDictionary<string, object> clientData)
	{
		if (IsQueryOnServerEnabled())
		{
			clientData["serverQueryData"] = Microsoft.Office.Server.Search.Internal.UI.Pulse.QueryResultControl.GetServerQueryHashes(cardsQuery, personsQuery);
		}
	}

	private CultureInfo GetUserCultureInfo()
	{
		using (new SPMonitoredScope("GetUserCultureInfo", TraceSeverity.Medium))
		{
			string[] array = GetUserPreferredLanguages();
			if (array.Length == 0)
			{
				if (SPContext.Current == null || SPContext.Current.Site == null || SPContext.Current.Site.RootWeb == null || SPContext.Current.Site.RootWeb.UICulture == null)
				{
					return new CultureInfo("en-US");
				}
				CultureInfo uICulture = SPContext.Current.Site.RootWeb.UICulture;
				array = new string[1] { uICulture.Name };
			}
			string language = string.Empty;
			if (!SPLanguageSettings.TryDetermineLanguage(pulseWebSupportedLanguages, array, out language))
			{
				return new CultureInfo("en-US");
			}
			return CultureInfo.GetCultureInfo(language);
		}
	}

	internal string[] GetUserPreferredLanguages()
	{
		using (new SPMonitoredScope("GetUserPreferredLanguages", TraceSeverity.Medium))
		{
			try
			{
				if (userProfile.Value != null)
				{
					ProfileValueCollectionBase profileValueCollection = userProfile.Value.GetProfileValueCollection("SPS-MUILanguages");
					if (profileValueCollection != null && !string.IsNullOrWhiteSpace(profileValueCollection.Value as string))
					{
						return ((string)profileValueCollection.Value).Split(',');
					}
				}
			}
			catch (Exception ex)
			{
				SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
				{
					{ "EventType", "Availability" },
					{
						"Message",
						$"Failed to load user's preferred languages#{{\"Error:\"\"{ex.ToString()}\",\"details\":{{}}}}"
					}
				});
			}
		}
		return new string[0];
	}

	internal void LogUserInfo(string bestMatchingLanguage)
	{
		if (string.IsNullOrEmpty(bestMatchingLanguage))
		{
			bestMatchingLanguage = "en-US";
		}
		string text = string.Join(",", from item in pulseFlights
			where VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, item.Key)
			select string.Format(CultureInfo.InvariantCulture, "{0}", new object[1] { item.Value }));
		string[] userPreferredLanguages = GetUserPreferredLanguages();
		string text2 = string.Join(",", userPreferredLanguages);
		string value = string.Format(CultureInfo.InvariantCulture, "UserInfo#{{\"Flights\":\"{0}\",\"PrefLangs\":\"{1}\",\"matchingLangs\":\"{2}\",\"Browser\":\"{3}\",\"BrowserVersion\":\"{4}\",\"details\":{{}}}}", text, text2, bestMatchingLanguage, HttpContext.Current.Request.Browser.Browser, HttpContext.Current.Request.Browser.Version);
		SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
		{
			{ "EventType", "Usage" },
			{ "Message", value }
		});
	}

	private UserProfile GetCurrentUserProfile()
	{
		using (new SPMonitoredScope("Fetching User Profile", TraceSeverity.Medium))
		{
			UserProfile userProfile = null;
			using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-GetCurrentUserProfile", TaggingUtilities.ReserveTag(7872651u), TaggingUtilities.ReserveTag(7872652u), TaggingUtilities.ReserveTag(7872653u)))
			{
				try
				{
					ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
					userProfile = profileLoader.GetUserProfile();
				}
				catch (Exception ex)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7872654u), ex);
					throw;
				}
				if (userProfile == null)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7872655u), "User Profile is null");
					return null;
				}
				sPReliabilityMonitor.Success();
			}
			return userProfile;
		}
	}

	private string GetUserPersonalUrl()
	{
		UserProfile value = userProfile.Value;
		string result = string.Empty;
		if (value != null && null != value.PersonalUrl)
		{
			result = value.PersonalUrl.ToString();
		}
		return result;
	}

	private static bool GetGraphEnabledValueFromUserProfile(UserProfile userProfile)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-GetGraphEnabledValueFromUserProfile", TaggingUtilities.ReserveTag(7608281u), TaggingUtilities.ReserveTag(7608282u), TaggingUtilities.ReserveTag(7608283u));
		try
		{
			if (userProfile != null)
			{
				ProfileValueCollectionBase profileValueCollection = userProfile.GetProfileValueCollection("OfficeGraphEnabled");
				if (profileValueCollection != null && profileValueCollection[0] != null)
				{
					sPReliabilityMonitor.Success();
					return (bool)profileValueCollection[0];
				}
			}
			ULS.SendTraceTag(7688412u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Null UserProfile passed to GetGraphEnabledValueFromUserProfile");
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7608284u), "Null UserProfile passed to GetGraphEnabledValueFromUserProfile");
			return defaultOptInAndOutStatus;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7688413u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7608285u), ex);
			throw;
		}
	}

	[WebMethod]
	public static bool GetGraphEnabledForCurrentUser()
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-GetGraphEnabledForCurrentUser", TaggingUtilities.ReserveTag(7608286u), TaggingUtilities.ReserveTag(7608287u), TaggingUtilities.ReserveTag(7608288u));
		if (!SPUtility.ValidateFormDigest())
		{
			ULS.SendTraceTag(7688414u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unauthorized access to GetGraphEnabledForCurrentUser Web method");
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7608289u), "Unauthorized access to GetGraphEnabledForCurrentUser Web method");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
		{
			{ "EventType", "Usage" },
			{ "Message", "Read OfficeGraphEnabled setting using PageMethods" }
		});
		try
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			UserProfile userProfile = profileLoader.GetUserProfile();
			sPReliabilityMonitor.Success();
			return GetGraphEnabledValueFromUserProfile(userProfile);
		}
		catch (Exception ex)
		{
			SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
			{
				{ "EventType", "Availability" },
				{
					"Message",
					"Failed to read user's OfficeGraphEnabled setting using PageMethods: " + ex.ToString()
				}
			});
			ULS.SendTraceTag(7688415u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7608290u), ex);
			throw;
		}
	}

	[WebMethod]
	public static string Test_2c62117f_3fdc_452c_99df_5bf5a8e71e80(string urlPart, string appId, int elevateMode, string backEndCookie1Name, string backEndCookie1Value, string backEndCookie2Name, string backEndCookie2Value, string backEndCookie3Name, string backEndCookie3Value, string acceptHeader, string referer, string acceptLanguage, string acceptUserAgent, string origin, bool keepLive)
	{
		string text = "Test_2c62117f_3fdc_452c_99df_5bf5a8e71e80";
		StringBuilder stringBuilder = new StringBuilder();
		if (string.IsNullOrEmpty(appId))
		{
			appId = "00000002-0000-0ff1-ce00-000000000000";
		}
		string output = string.Format(CultureInfo.InvariantCulture, "{0} urlPart:{1} appId:{2} elevate:{3} backendCookie1Name:{4} backendCookie1:{5} backendCookie2Name:{6} backendCookie2:{7} backendCookie3Name:{8} backendCookie3:{9} acceptHeader:{10} referer:{11} acceptLanguage:{12} acceptUserAgent:{13} origin:{14} keepLive:{15}", text, urlPart, appId, elevateMode, backEndCookie1Name, string.IsNullOrEmpty(backEndCookie1Value) ? "empty" : "notempty", backEndCookie2Name, string.IsNullOrEmpty(backEndCookie2Value) ? "empty" : "notempty", backEndCookie3Name, string.IsNullOrEmpty(backEndCookie3Value) ? "empty" : "notempty", acceptHeader, referer, acceptLanguage, acceptUserAgent, origin, keepLive);
		ULS.SendTraceTag(7120785u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, output);
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		HttpWebRequest httpWebRequest = null;
		string realm = ExchangeUtility.GetRealm(SPServiceContext.Current);
		try
		{
			string text2 = string.Format(CultureInfo.InvariantCulture, "https://sdfpilot.outlook.com/{0}", new object[1] { urlPart });
			httpWebRequest = (HttpWebRequest)WebRequest.Create(text2);
			httpWebRequest.Method = "GET";
			httpWebRequest.Timeout = 60000;
			SPOAuth2BearerCredentials tenantCredentials = null;
			switch (elevateMode)
			{
			case 0:
				tenantCredentials = SPOAuth2BearerCredentials.Create(appId, realm);
				break;
			case 1:
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					tenantCredentials = SPOAuth2BearerCredentials.Create(appId, realm);
				});
				break;
			case 2:
				tenantCredentials = SPOAuth2BearerCredentials.Create(SPIdentityContext.Current, null, realm);
				break;
			case 3:
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					tenantCredentials = SPOAuth2BearerCredentials.Create(SPIdentityContext.Current, null, realm);
				});
				break;
			}
			httpWebRequest.Credentials = tenantCredentials;
			httpWebRequest.PreAuthenticate = true;
			httpWebRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer");
			httpWebRequest.Headers["client-request-id"] = ULS.CorrelationGetVisibleID().ToString();
			if (httpWebRequest.CookieContainer == null)
			{
				httpWebRequest.CookieContainer = new CookieContainer();
			}
			if (!string.IsNullOrEmpty(backEndCookie1Name) && !string.IsNullOrEmpty(backEndCookie1Value))
			{
				httpWebRequest.CookieContainer.Add(new Uri(text2), new Cookie(backEndCookie1Name, backEndCookie1Value));
			}
			if (!string.IsNullOrEmpty(backEndCookie2Name) && !string.IsNullOrEmpty(backEndCookie2Value))
			{
				httpWebRequest.CookieContainer.Add(new Uri(text2), new Cookie(backEndCookie2Name, backEndCookie2Value));
			}
			if (!string.IsNullOrEmpty(backEndCookie3Name) && !string.IsNullOrEmpty(backEndCookie3Value))
			{
				httpWebRequest.CookieContainer.Add(new Uri(text2), new Cookie(backEndCookie3Name, backEndCookie3Value));
			}
			httpWebRequest.Accept = (string.IsNullOrEmpty(acceptHeader) ? "*/*" : acceptHeader);
			if (!string.IsNullOrEmpty(referer))
			{
				httpWebRequest.Referer = referer;
			}
			if (!string.IsNullOrEmpty(acceptLanguage))
			{
				httpWebRequest.Headers["Accept-Language"] = acceptLanguage;
			}
			if (!string.IsNullOrEmpty(acceptUserAgent))
			{
				httpWebRequest.UserAgent = acceptUserAgent;
			}
			if (!string.IsNullOrEmpty(origin))
			{
				httpWebRequest.Headers["Origin"] = origin;
			}
			if (keepLive)
			{
				httpWebRequest.Connection = "Keep-Alive";
			}
			output = string.Format(CultureInfo.InvariantCulture, "{0} Webrequest setup completed. timeTaken:{1}ms", new object[2] { text, stopwatch.ElapsedMilliseconds });
			ULS.SendTraceTag(7120786u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, output);
			stringBuilder.AppendLine(output);
		}
		catch (Exception ex)
		{
			output = string.Format(CultureInfo.InvariantCulture, "{0} WebRequest setup exception:{1} timeTaken:{2}ms", new object[3] { text, ex, stopwatch.ElapsedMilliseconds });
			ULS.SendTraceTag(7120787u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, output);
			throw;
		}
		finally
		{
			stopwatch.Reset();
		}
		HttpWebResponse httpWebResponse = null;
		try
		{
			stopwatch.Start();
			httpWebResponse = (HttpWebResponse)httpWebRequest.GetResponse();
			output = string.Format(CultureInfo.InvariantCulture, "{0} Web request completed. HTTP statusCode:{1}, executionTime:{2}ms", new object[3] { text, httpWebResponse.StatusCode, stopwatch.ElapsedMilliseconds });
			ULS.SendTraceTag(7120788u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, output);
			stringBuilder.AppendLine(output);
		}
		catch (WebException ex2)
		{
			output = string.Format(CultureInfo.InvariantCulture, "{0} Web exception when getting the response. executionTime:{1}ms, responseStatusCode:{2}, exception:{3}", text, stopwatch.ElapsedMilliseconds, (httpWebResponse != null) ? httpWebResponse.StatusCode.ToString() : string.Empty, ex2);
			ULS.SendTraceTag(7156233u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, output);
			if (ex2.Response != null)
			{
				StringBuilder stringBuilder2 = new StringBuilder();
				stringBuilder2.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Exception response Headers...", new object[1] { text }));
				if (ex2.Response.Headers != null && ex2.Response.Headers.AllKeys != null)
				{
					string[] allKeys = ex2.Response.Headers.AllKeys;
					foreach (string text3 in allKeys)
					{
						stringBuilder2.AppendLine(string.Format(CultureInfo.InvariantCulture, "Key:{0} value:{1}", new object[2]
						{
							text3,
							ex2.Response.Headers[text3]
						}));
					}
				}
				ULS.SendTraceTag(7156234u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, stringBuilder2.ToString());
				stringBuilder2.Clear();
				stringBuilder2.AppendLine("Exception response...");
				using (StreamReader streamReader = new StreamReader(ex2.Response.GetResponseStream()))
				{
					stringBuilder2.AppendLine(streamReader.ReadToEnd());
				}
				ULS.SendTraceTag(7156235u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, stringBuilder2.ToString());
			}
			throw;
		}
		catch (Exception ex3)
		{
			output = string.Format(CultureInfo.InvariantCulture, "{0} Exception when getting the response. executionTime:{1}ms, exception:{2}", new object[3] { text, stopwatch.ElapsedMilliseconds, ex3 });
			ULS.SendTraceTag(7120790u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, output);
			throw;
		}
		finally
		{
			stopwatch.Reset();
		}
		StringBuilder stringBuilder3 = new StringBuilder();
		stopwatch.Start();
		stringBuilder3.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Response Headers...", new object[1] { text }));
		int num2 = 0;
		if (httpWebResponse.Headers != null && httpWebResponse.Headers.AllKeys != null)
		{
			string[] allKeys2 = httpWebResponse.Headers.AllKeys;
			foreach (string text4 in allKeys2)
			{
				if (text4 == "Content-Length")
				{
					try
					{
						num2 = Convert.ToInt32(httpWebResponse.Headers[text4]);
						stringBuilder3.AppendLine(string.Format(CultureInfo.InvariantCulture, " ## Content-Length:{0}", new object[1] { num2 }));
					}
					catch (FormatException)
					{
						stringBuilder3.AppendLine(string.Format(CultureInfo.InvariantCulture, " ## Failed to read content-length from value:{0}", new object[2]
						{
							text4,
							httpWebResponse.Headers[text4]
						}));
					}
				}
				stringBuilder3.AppendLine(string.Format(CultureInfo.InvariantCulture, " ## Key:{0} value:{1}", new object[2]
				{
					text4,
					httpWebResponse.Headers[text4]
				}));
			}
		}
		stringBuilder3.AppendLine(string.Format(CultureInfo.InvariantCulture, "## timeToReadHeaders:{0}ms", new object[1] { stopwatch.ElapsedMilliseconds }));
		ULS.SendTraceTag(7156236u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, stringBuilder3.ToString());
		stringBuilder.Append(stringBuilder3);
		if (httpWebResponse != null)
		{
			StringBuilder stringBuilder4 = new StringBuilder();
			stringBuilder3.AppendLine(string.Format(CultureInfo.InvariantCulture, "## Response, content-size:{0}", new object[1] { num2 }));
			using (Stream stream = httpWebResponse.GetResponseStream())
			{
				int num4 = num2;
				if (num4 > 0 && num4 < 5242880)
				{
					byte[] array = new byte[num4];
					int num5 = 0;
					while (num4 > 0)
					{
						int num6 = stream.Read(array, num5, num4);
						if (num6 <= 0)
						{
							break;
						}
						num5 += num6;
						num4 -= num6;
					}
					stringBuilder4.AppendLine(Convert.ToBase64String(array, 0, num5));
				}
			}
			stringBuilder4.AppendLine(string.Format(CultureInfo.InvariantCulture, " ## timeToReadResponse:{0}ms", new object[1] { stopwatch.ElapsedMilliseconds }));
			ULS.SendTraceTag(7156237u, ULSCat.msoulscat_Unknown, ULSTraceLevel.Medium, stringBuilder4.ToString());
			stringBuilder.Append(stringBuilder4);
		}
		stopwatch.Stop();
		return stringBuilder.ToString();
	}

	internal static bool IsQueryOnServerEnabled()
	{
		return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveExecuteQueryOnServer);
	}

	internal static bool IsDelveAvailabilityFlightEnabled()
	{
		return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveAvailability);
	}

	internal bool IsClientLoggingDisabled()
	{
		if (SPRequestParameterUtility.HasParameter(base.Request, "rc_adc"))
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWebResourceCatalogAllowAzure);
		}
		return false;
	}

	[ScriptMethod(ResponseFormat = ResponseFormat.Json)]
	[WebMethod]
	public static int SetGraphEnabledForCurrentUser(bool enabled)
	{
		int result = 0;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-SetGraphEnabledForCurrentUser", TaggingUtilities.ReserveTag(7608291u), TaggingUtilities.ReserveTag(7608320u), TaggingUtilities.ReserveTag(7608321u));
		if (!SPUtility.ValidateFormDigest())
		{
			ULS.SendTraceTag(7688416u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Unauthorized access to SetGraphEnabledForCurrentUser Web method");
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7608322u), "Unauthorized access to SetGraphEnabledForCurrentUser Web method");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
		{
			{ "EventType", "Usage" },
			{
				"Message",
				"Set OfficeGraphEnabled using PageMethods: " + enabled
			}
		});
		try
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			UserProfile userProfile = profileLoader.GetUserProfile();
			bool graphEnabledValueFromUserProfile = GetGraphEnabledValueFromUserProfile(userProfile);
			if (graphEnabledValueFromUserProfile != enabled)
			{
				ProfileValueCollectionBase profileValueCollection = userProfile.GetProfileValueCollection("OfficeGraphEnabled");
				profileValueCollection.Value = enabled;
				userProfile.Commit();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7688417u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7608323u), ex);
			SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
			{
				{ "EventType", "Availability" },
				{
					"Message",
					"Failed to set user's OfficeGraphEnabled setting using PageMethods: " + ex.ToString()
				}
			});
			throw;
		}
		sPReliabilityMonitor.Success();
		return result;
	}

	[WebMethod]
	public static void SaveSettingsFlags(int flags)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-SaveSettingsFlags", TaggingUtilities.ReserveTag(7991955u), TaggingUtilities.ReserveTag(7991956u), TaggingUtilities.ReserveTag(7991957u));
		if (!SPUtility.ValidateFormDigest())
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7991958u), "Unauthorized access to SaveSettingsFlags Web method");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		try
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			UserProfile userProfile = profileLoader.GetUserProfile();
			Microsoft.Office.Server.Search.Delve.DelveSettings.SaveFlags(userProfile, flags);
		}
		catch (Exception ex)
		{
			SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
			{
				{ "EventType", "Availability" },
				{
					"Message",
					"Failed to update settings flag: " + ex.ToString()
				}
			});
			ULS.SendTraceTag(6588487u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to save Delve flags, exception: {0}", ex.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7991959u), ex);
			throw;
		}
		sPReliabilityMonitor.Success();
	}

	[WebMethod]
	public static void AddToPersonMru(PulsePersonMRU person)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-AddToPersonMru", TaggingUtilities.ReserveTag(6694804u), TaggingUtilities.ReserveTag(6694805u), TaggingUtilities.ReserveTag(6694806u));
		if (!SPUtility.ValidateFormDigest())
		{
			ULS.SendTraceTag(7688418u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unauthorized access to AddToPersonMru Web method");
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6694807u), "Unauthorized access to AddToPersonMru Web method");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		if (person == null)
		{
			ULS.SendTraceTag(7688419u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Person to set as top MRU is null");
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6694808u), "Person to set as top MRU is null");
			throw new ArgumentNullException("Person to set as top MRU is null");
		}
		UserProfile userProfile = null;
		try
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			userProfile = profileLoader.GetUserProfile();
		}
		catch (Exception)
		{
			ULS.SendTraceTag(7688448u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Exception initializing UserProfile");
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6898379u), "Exception initializing UserProfile");
		}
		string text = null;
		try
		{
			text = Microsoft.Office.Server.Search.Delve.DelveSettings.GetPulseMRUPeople(userProfile);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(7688449u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex2.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6898380u), ex2);
			throw;
		}
		List<PulsePersonMRU> list = new List<PulsePersonMRU>();
		try
		{
			if (!string.IsNullOrEmpty(text))
			{
				MemoryStream memoryStream = new MemoryStream(Encoding.Unicode.GetBytes(text));
				memoryStream.Position = 0L;
				using MemoryStream stream = memoryStream;
				DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(List<PulsePersonMRU>));
				list = (List<PulsePersonMRU>)dataContractJsonSerializer.ReadObject(stream);
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(7688450u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex3.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6694809u), ex3);
			throw;
		}
		if (list != null)
		{
			list.RemoveAll((PulsePersonMRU p) => p.Email.Equals(person.Email, StringComparison.InvariantCultureIgnoreCase));
			if (list.Count >= 10)
			{
				list.RemoveAt(list.Count - 1);
			}
			list.Insert(0, person);
			try
			{
				MemoryStream memoryStream2 = new MemoryStream();
				memoryStream2.Position = 0L;
				using MemoryStream stream2 = memoryStream2;
				DataContractJsonSerializer dataContractJsonSerializer2 = new DataContractJsonSerializer(typeof(List<PulsePersonMRU>));
				dataContractJsonSerializer2.WriteObject(stream2, list);
				string text2 = null;
				using (StreamReader streamReader = new StreamReader(stream2))
				{
					streamReader.BaseStream.Position = 0L;
					text2 = streamReader.ReadToEnd();
				}
				if (string.IsNullOrEmpty(text2))
				{
					ULS.SendTraceTag(7688453u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Failed to serialize people list (output json is null or empty)");
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6694811u), "Failed to serialize people list (output json is null or empty)");
					throw new InvalidOperationException("Failed to serialize people list (output json is null or empty)");
				}
				try
				{
					Microsoft.Office.Server.Search.Delve.DelveSettings.SavePulseMRUPeople(userProfile, text2);
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(7688452u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex4.ToString());
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6898381u), ex4);
					throw;
				}
			}
			catch (Exception ex5)
			{
				ULS.SendTraceTag(7688454u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ex5.ToString());
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6694812u), ex5);
				throw;
			}
			sPReliabilityMonitor.Success();
			return;
		}
		ULS.SendTraceTag(7688451u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Deserialized people list is null");
		sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6694810u), "Deserialized people list is null");
		throw new InvalidOperationException("Deserialized people list is null");
	}

	[WebMethod]
	public static Dictionary<string, YammerDocumentResponse> GetYammerCommentCounts(string[] urls)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWebYammerAuth))
		{
			ULS.SendTraceTag(7403471u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "GetYammerCommentCounts: user not flighted");
			return new Dictionary<string, YammerDocumentResponse>();
		}
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-GetYammerCommentCounts", TaggingUtilities.ReserveTag(7403472u), TaggingUtilities.ReserveTag(7403473u), TaggingUtilities.ReserveTag(7403474u)))
		{
			try
			{
				if (urls == null || urls.Length == 0)
				{
					ULS.SendTraceTag(7403475u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetYammerCommentCounts: empty request");
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7403476u), "GetYammerCommentCounts: empty request");
				}
				else
				{
					string authenticationRealmForSiteSubscription = GetAuthenticationRealmForSiteSubscription(SPServiceContext.Current);
					HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create("https://api.yammer.com/api/v1/count_messages_by_ogos");
					httpWebRequest.Method = "POST";
					httpWebRequest.ContentType = "application/json; charset=utf-8";
					httpWebRequest.Credentials = SPOAuth2BearerCredentials.Create(SPIdentityContext.Current, "00000005-0000-0ff1-ce00-000000000000", authenticationRealmForSiteSubscription);
					httpWebRequest.PreAuthenticate = true;
					httpWebRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer");
					Dictionary<string, string[]> dictionary = new Dictionary<string, string[]>();
					dictionary.Add("urls", urls);
					string value = JsonConvert.SerializeObject(dictionary);
					using (StreamWriter streamWriter = new StreamWriter(httpWebRequest.GetRequestStream()))
					{
						streamWriter.Write(value);
					}
					ULS.SendTraceTag(7403477u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "GetYammerCommentCounts: sending request to Yammer");
					HttpWebResponse httpWebResponse = (HttpWebResponse)httpWebRequest.GetResponse();
					if (httpWebResponse.StatusCode == HttpStatusCode.OK)
					{
						string value2;
						using (StreamReader streamReader = new StreamReader(httpWebResponse.GetResponseStream()))
						{
							value2 = streamReader.ReadToEnd();
						}
						Dictionary<string, YammerDocumentResponse> result = JsonConvert.DeserializeObject<Dictionary<string, YammerDocumentResponse>>(value2);
						ULS.SendTraceTag(7403478u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetYammerCommentCounts: Yammer call ended successfully");
						sPReliabilityMonitor.Success();
						return result;
					}
					ULS.SendTraceTag(7403479u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Yammer returned status code: " + httpWebResponse.StatusCode);
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7403480u), "Yammer returned status code: " + httpWebResponse.StatusCode);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7403481u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "GetYammerCommentCounts: Yammer call failed" + ex.Message);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7403482u), ex);
			}
		}
		return new Dictionary<string, YammerDocumentResponse>();
	}

	[WebMethod]
	public static string Test_62B6B1A4_3C9D_4371_8C39_C24149498AAB(int ep, bool extEp, string realm, string[] urls)
	{
		StringBuilder stringBuilder = new StringBuilder("Invocation 62B6B1A4_3C9D_4371_8C39_C24149498AAB ##");
		try
		{
			string text = (string.IsNullOrEmpty(realm) ? GetAuthenticationRealmForSiteSubscription(SPServiceContext.Current) : realm);
			stringBuilder.Append("sourceRealm: ").Append(text).Append(" ##");
			string text2 = "https://api.staging.yammer.com/api/v1/count_messages_by_ogos";
			switch (ep)
			{
			case 1:
				text2 = "https://api.yammer.com/api/v1/count_messages_by_ogos";
				break;
			case 2:
				text2 = "https://yammer.office365.com/api/v1/count_messages_by_ogos";
				break;
			}
			if (extEp)
			{
				text2 = $"{text2}?tenant_id={text}";
			}
			HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create(text2);
			httpWebRequest.Method = "POST";
			httpWebRequest.ContentType = "application/json; charset=utf-8";
			httpWebRequest.Credentials = SPOAuth2BearerCredentials.Create(SPIdentityContext.Current, "00000005-0000-0ff1-ce00-000000000000", text);
			httpWebRequest.PreAuthenticate = true;
			httpWebRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer");
			Dictionary<string, string[]> dictionary = new Dictionary<string, string[]>();
			dictionary.Add("urls", urls);
			string value = JsonConvert.SerializeObject(dictionary);
			using (StreamWriter streamWriter = new StreamWriter(httpWebRequest.GetRequestStream()))
			{
				streamWriter.Write(value);
			}
			stringBuilder.Append("Sending request ##");
			HttpWebResponse httpWebResponse = (HttpWebResponse)httpWebRequest.GetResponse();
			stringBuilder.Append("Got response ##");
			if (httpWebResponse.StatusCode == HttpStatusCode.OK)
			{
				string value2;
				using (StreamReader streamReader = new StreamReader(httpWebResponse.GetResponseStream()))
				{
					value2 = streamReader.ReadToEnd();
				}
				stringBuilder.Append("Response body: ").Append(value2).Append(" ##");
			}
			else
			{
				stringBuilder.Append("Status code: ").Append(httpWebResponse.StatusCode).Append(" ##");
			}
		}
		catch (WebException ex)
		{
			stringBuilder.Append("WebExceptionIn: ").Append(ex.Message).Append(" ##")
				.Append("ST: ")
				.Append(ex.StackTrace)
				.Append(" ##")
				.Append("Status: ")
				.Append(ex.Status)
				.Append(" ##");
			if (ex.Response != null)
			{
				stringBuilder.Append("Headers: ");
				for (int i = 0; i < ex.Response.Headers.Count; i++)
				{
					stringBuilder.Append(ex.Response.Headers.GetKey(i)).Append(" > ");
					string[] values = ex.Response.Headers.GetValues(i);
					foreach (string value3 in values)
					{
						stringBuilder.Append(value3).Append(" | ");
					}
				}
				stringBuilder.Append(" ##");
				using Stream stream = ex.Response.GetResponseStream();
				if (stream != null)
				{
					using StreamReader streamReader2 = new StreamReader(stream);
					stringBuilder.Append("Body: ").Append(streamReader2.ReadToEnd()).Append(" ##");
				}
			}
		}
		catch (Exception ex2)
		{
			stringBuilder.Append("Exception: ").Append(ex2.Message).Append(" ##")
				.Append("ST: ")
				.Append(ex2.StackTrace)
				.Append(" ##");
		}
		stringBuilder.Append("End 62B6B1A4_3C9D_4371_8C39_C24149498AAB ##");
		return stringBuilder.ToString();
	}

	private static string GetAuthenticationRealmForSiteSubscription(SPServiceContext serviceContext)
	{
		string value = null;
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(serviceContext);
		if (settings == null)
		{
			throw new InvalidOperationException();
		}
		settings.TryGetAdminProperty("MS.SP.AuthRealm", out value);
		if (string.IsNullOrEmpty(value))
		{
			value = serviceContext.SiteSubscriptionId.ToString();
		}
		if (string.IsNullOrEmpty(value))
		{
			value = SPFarm.Local.Id.ToString();
		}
		return value;
	}

	private void AddBrowserCompatibilityScript()
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveBrowserSupport))
		{
			string script = string.Format("\r\n                    <script>\r\n                        if(window.history == null || \r\n                           window.localStorage == null || \r\n                           window.sessionStorage == null || \r\n                           window.JSON == null)\r\n                        {{\r\n                            window.location.href='/{0}/{1}?ErrorText={2}';\r\n                        }}\r\n                    </script>\r\n                    ", SPUtility.ContextLayoutsFolder, "error.aspx", SPEncode.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DelveBrowserIsNotSupportedWarning)));
			Page.ClientScript.RegisterClientScriptBlock(Page.GetType(), Guid.NewGuid().ToString(), script);
			HtmlGenericControl htmlGenericControl = new HtmlGenericControl("noscript");
			htmlGenericControl.InnerHtml = HttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DelveBrowserIsNotSupportedWarning));
			Page.Controls.Add(htmlGenericControl);
		}
	}

	private string ReplaceWith24HourClock(string format)
	{
		string pattern = "^(?<openAMPM>\\s*t+\\s*)? (?(openAMPM) h+(?<nonHours>[^ht]+)$ | \\s*h+(?<nonHours>[^ht]+)\\s*t+)";
		return Regex.Replace(format, pattern, "HH${nonHours}", RegexOptions.IgnorePatternWhitespace);
	}

	private T GetRegionalSettingValue<T>(string propertyConstants)
	{
		using (new SPMonitoredScope(propertyConstants))
		{
			try
			{
				if (userProfile.Value != null)
				{
					ProfileValueCollectionBase profileValueCollection = userProfile.Value.GetProfileValueCollection(propertyConstants);
					if (profileValueCollection != null)
					{
						return (T)profileValueCollection.Value;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(TaggingUtilities.ReserveTag(9245020u), ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, $"Failed to load user's regional settings: {propertyConstants}. Exception: {ex.ToString()}");
				SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
				{
					{ "EventType", "Availability" },
					{
						"Message",
						$"Failed to load user's regional settings {propertyConstants} property#{{\"Error:\"\"{ex.ToString()}\",\"details\":{{}}}}"
					}
				});
			}
		}
		return default(T);
	}

	private void AddAppInsightsScript()
	{
		try
		{
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWebMonitoringNextGen))
			{
				ULS.SendTraceTag(TaggingUtilities.ReserveTag(8945747u), ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Adding App Insights script");
				string arg = (SPRequestParameterUtility.HasParameter(base.Request, "rc_adc") ? "61d652fd-d340-4de6-8775-60b2410a2a50" : "73484049-1e0e-4979-a69f-e622b8a68449");
				head.Controls.Add(new LiteralControl($"<script type=\"text/javascript\">\r\n                            var appInsights=window.appInsights||function(config){{\r\n                                function s(config){{t[config]=function(){{var i=arguments;t.queue.push(function(){{t[config].apply(t,i)}})}}}}var t={{config:config}},r=document,f=window,e=\"script\",o=r.createElement(e),i,u;for(o.src=config.url||\"//az416426.vo.msecnd.net/scripts/a/ai.0.js\",r.getElementsByTagName(e)[0].parentNode.appendChild(o),t.cookie=r.cookie,t.queue=[],i=[\"Event\",\"Exception\",\"Metric\",\"PageView\",\"Trace\"];i.length;)s(\"track\"+i.pop());return config.disableExceptionTracking||(i=\"onerror\",s(\"_\"+i),u=f[i],f[i]=function(config,r,f,e,o){{var s=u&&u(config,r,f,e,o);return s!==!0&&t[\"_\"+i](config,r,f,e,o),s}}),t\r\n                                }}({{\r\n                            instrumentationKey:\"{arg}\"\r\n                            }});\r\n                        \r\n                            window.appInsights=appInsights;\r\n                            appInsights.config.maxBatchInterval = 5000;\r\n                            appInsights.trackEvent(\"AI Loaded\", {{\"pageCorrelationId\":\"{ULS.CorrelationGet()}\"}});\r\n                        </script>"));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(TaggingUtilities.ReserveTag(9246915u), ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, ex.Message);
		}
	}

	internal void StartDelveAvailabilityQuery()
	{
		if (IsDelveAvailabilityFlightEnabled())
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.DataAccessFactory dataAccessFactory = new Microsoft.Office.Server.Search.DelveApi.DataAccess.DataAccessFactory(HttpContext.Current);
			Microsoft.Office.Server.Search.DelveApi.MiddleTierApi middleTierApi = new Microsoft.Office.Server.Search.DelveApi.MiddleTierApi(dataAccessFactory);
			GetDelveServiceAvailabilityTask = Microsoft.Office.Server.Search.Delve.DelveUtils.QueryForServiceAvailabilityAsync(middleTierApi);
		}
	}

	internal void AddDelveAvailabilityScript(int serviceAvailability)
	{
		ULS.SendTraceTag(7910037u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Calling FlushDelveAvailability");
		availabilityFlushScripts.Controls.Add(new LiteralControl($"<script>\r\n                             if (window.addEventListener)\r\n                             {{\r\n                                window.addEventListener('setDelveServiceAvailability', flushDelveAvailability);\r\n                             }}\r\n                             else if (window.attachEvent)\r\n                             {{\r\n                                window.attachEvent('setDelveServiceAvailability', flushDelveAvailability);\r\n                             }}\r\n\r\n                             if(typeof g_setDelveServiceAvailability !== 'undefined' && g_setDelveServiceAvailability)\r\n                             {{ \r\n                                flushDelveAvailability();\r\n                             }}\r\n\r\n                             function flushDelveAvailability()\r\n                             {{\r\n                                if(typeof pulse !== 'undefined' &&\r\n                                   typeof pulse.Pulse !== 'undefined' &&\r\n                                   typeof pulse.Pulse.setServiceAvailability !== 'undefined')\r\n                                {{\r\n                                   pulse.Pulse.setServiceAvailability({serviceAvailability});\r\n                                   g_setDelveServiceAvailability = false; \r\n                                }} \r\n                             }}\r\n                           </script>"));
		ULS.SendTraceTag(7910038u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Called FlushDelveAvailability");
	}

	internal void WaitForDelveAvailabilityResult()
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-WaitForDelveAvailabilityResult", TaggingUtilities.ReserveTag(7872667u), TaggingUtilities.ReserveTag(7872668u), TaggingUtilities.ReserveTag(7872669u));
		int num;
		if (GetDelveServiceAvailabilityTask == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7872670u), "GetDelveServiceAvailabilityTask is null");
			num = -1;
		}
		try
		{
			if (GetDelveServiceAvailabilityTask.Wait(DelveAvailabilityQueryTimeout))
			{
				num = GetDelveServiceAvailabilityTask.Result;
			}
			else
			{
				string text = "Failed in getting Delve availability: GetDelveServiceAvailabilityTask timed out";
				ULS.SendTraceTag(7872671u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7872672u), text);
				num = -1;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7872673u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "QueryForServiceAvailabilityAsync: Wait for api call failed with exception: {0}", ex);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7872674u), ex);
			num = -1;
		}
		try
		{
			AddDelveAvailabilityScript(num);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(7991960u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Exception in AddDelveAvailabilityScript", ex2);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7991961u), ex2);
		}
		sPReliabilityMonitor.Success();
	}

	internal bool IsCurrentUserExternalUser()
	{
		IClaimsIdentity claimsIdentity = (IClaimsIdentity)Thread.CurrentPrincipal.Identity;
		if (claimsIdentity != null && claimsIdentity.Claims != null && base.Site != null && base.Site.SiteSubscription != null)
		{
			string a = string.Format(CultureInfo.InvariantCulture, "spo-grid-all-users/{0}", new object[1] { base.Site.SiteSubscription.Id });
			foreach (Claim claim in claimsIdentity.Claims)
			{
				if (claim != null && string.Equals("http://schemas.microsoft.com/ws/2008/06/identity/claims/role", claim.ClaimType, StringComparison.OrdinalIgnoreCase) && string.Equals("http://www.w3.org/2001/XMLSchema#string", claim.ValueType, StringComparison.OrdinalIgnoreCase) && string.Equals(a, claim.Value, StringComparison.OrdinalIgnoreCase))
				{
					return false;
				}
			}
		}
		return true;
	}
}
