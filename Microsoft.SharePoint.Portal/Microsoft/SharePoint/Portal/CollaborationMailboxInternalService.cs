using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

[ClientCallableType(Name = "CollaborationMailbox", ServerTypeId = "{C5F8E1B0-748E-4FA3-B799-C6FE07013774}")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class CollaborationMailboxInternalService
{
	private class AutodiscoverConfiguration
	{
		public bool AutodiscoverEnabled { get; set; }

		public string OWAUrlTemplate { get; set; }

		public string ECPUrlTemplate { get; set; }
	}

	private const string CollabMailboxEmailProperty = "ExchangeTeamMailboxEmailAddress";

	private const string CollabMailboxSiteCollectionUrlProperty = "ExchangeTeamMailboxSiteCollectionUrl";

	private const string CollabMailboxWebIdProperty = "ExchangeTeamMailboxSiteID";

	private const string CollabMailboxOWACacheProperty = "ExchangeTeamMailboxOWAUrl";

	private const string CollabMailboxEnableAutodProperty = "ExchangeSiteMailboxEnableAutodiscover";

	private const string CollabMailboxOWATemplateProperty = "ExchangeSiteMailboxOWATemplate";

	private const string CollabMailboxECPTemplateProperty = "ExchangeSiteMailboxECPTemplate";

	private const string TeamMailboxDomainProperty = "ExchangeTeamMailboxDomain";

	private const string TeamMailboxDomainDefaultMailboxName = "FederatedEmail.4c1f4d8b-8179-4148-93bf-00a95fa1e042";

	private const string DefaultOWAParamsTemplate = "SPUrl=<SPUrl>&cmd=contents&folderlist=1&sharepointapp=true&exsvurl=1";

	private const string DefaultOnlineAdditionalParams = "&realm=office365.com";

	private const string DefaultOWAUrlTemplate = "https://{0}/owa/{1}/?SPUrl=<SPUrl>&cmd=contents&folderlist=1&sharepointapp=true&exsvurl=1&realm=office365.com";

	private const string DefaultECPUrl = "https://{0}/ecp/?ftr=TeamMailboxCreating&SPUrl=<SPUrl>&Title=<Title>&SPTMAppUrl=<SPTMAppUrl>&exsvurl=1&realm=office365.com";

	private const string AutodiscoverSPUrlParameterName = "SPUrl";

	private const string AutodiscoverSPUrlFragment = "<SPUrl>";

	private const string AutodiscoverTitleFragment = "<Title>";

	private const string AutodiscoverSPTMAppUrlFragment = "<SPTMAppUrl>";

	private const string AutodiscoverIdFragment = "<Id>";

	private static readonly TimeSpan CacheInterval = TimeSpan.FromDays(7.0);

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public static CollaborationMailboxResponse GetCollabMailboxViewInfo()
	{
		SPWeb web = SPContext.Current.Web;
		if (web.Features[CollaborationMailboxFeatureReceiver.CollaborationMailboxFeatureId] == null)
		{
			throw new InvalidOperationException("Site mailbox feature not active");
		}
		string text = null;
		if (web.AllProperties.ContainsKey("ExchangeTeamMailboxEmailAddress"))
		{
			text = web.AllProperties["ExchangeTeamMailboxEmailAddress"] as string;
		}
		if (text != null && HasWebIdChanged(web))
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(web.Site.ID);
				using SPWeb web2 = sPSite.OpenWeb(web.ID);
				ClearTeamMailboxStampedAddress(web2);
			});
			text = null;
		}
		if (text == null)
		{
			return AddCorrelationId(GetECPProvisionResponse(web));
		}
		return AddCorrelationId(GetOWAResponse(web, text));
	}

	private static CollaborationMailboxResponse AddCorrelationId(CollaborationMailboxResponse collaborationMailboxResponse)
	{
		if (IsError(collaborationMailboxResponse.Status))
		{
			collaborationMailboxResponse.CorrelationId = ULS.CorrelationGet().ToString();
		}
		return collaborationMailboxResponse;
	}

	private static bool IsError(CollaborationMailboxStatus collaborationMailboxStatus)
	{
		if (collaborationMailboxStatus > CollaborationMailboxStatus.ErrorStart)
		{
			return collaborationMailboxStatus < CollaborationMailboxStatus.ErrorEnd;
		}
		return false;
	}

	private static CollaborationMailboxResponse GetOWAResponse(SPWeb web, string collabMailboxEmail)
	{
		CollaborationMailboxResponse response = new CollaborationMailboxResponse();
		response.Url = null;
		if (HasSiteCollectionUrlChanged(web))
		{
			response.Status = CollaborationMailboxStatus.WebUrlChanged;
			return response;
		}
		if (web.CurrentUser.IsShareByEmailGuestUser)
		{
			response.Status = CollaborationMailboxStatus.NotSiteOwner;
			return response;
		}
		response.Status = CollaborationMailboxStatus.ShowOwaFrame;
		response.Url = GetOWACacheAddressTemplate(web, collabMailboxEmail);
		if (response.Url == null)
		{
			ULS.SendTraceTag(3690950u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.Verbose, "GetOWAResponse: Value from cache is null, calculating new value");
			AutoDiscoverOWAAddressTemplate(response, collabMailboxEmail);
			if (response.Url != null)
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					using SPSite sPSite = new SPSite(web.Site.ID);
					using SPWeb web2 = sPSite.OpenWeb(web.ID);
					SaveOWACacheAddressTemplate(web2, response.Url, collabMailboxEmail);
				});
			}
			else
			{
				ULS.SendTraceTag(3690951u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.Unexpected, "GetOWAResponse: Autodiscovery could not get new OWA template value for web '{0}', so will be returning null", web.ServerRelativeUrl);
			}
		}
		response.Url = ReplaceOWAUrlTemplateParameters(response.Url, web);
		ULS.SendTraceTag(3690952u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.Verbose, "GetOWAResponse: Response Status is '{0}' and Url is '{1}' for web '{2}'", response.Status, response.Url, web.ServerRelativeUrl);
		return response;
	}

	public static string GetOWACacheAddress(SPWeb web)
	{
		if (HasSiteCollectionUrlChanged(web) || HasWebIdChanged(web))
		{
			return null;
		}
		if (web.CurrentUser.IsShareByEmailGuestUser)
		{
			return null;
		}
		string text = null;
		if (web.AllProperties.ContainsKey("ExchangeTeamMailboxEmailAddress"))
		{
			text = web.AllProperties["ExchangeTeamMailboxEmailAddress"] as string;
		}
		if (text == null)
		{
			return null;
		}
		string oWACacheAddressTemplate = GetOWACacheAddressTemplate(web, text);
		string text2 = ReplaceOWAUrlTemplateParameters(oWACacheAddressTemplate, web);
		ULS.SendTraceTag(3690953u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.Verbose, "GetOWACacheAddress: Returning value of '{0}' for web '{1}'", text2, web.ServerRelativeUrl);
		return text2;
	}

	private static string GetOWACacheAddressTemplate(SPWeb web, string collabMailboxEmail)
	{
		AutodiscoverConfiguration autodiscoverConfiguration = GetAutodiscoverConfiguration(web.Site);
		if (!autodiscoverConfiguration.AutodiscoverEnabled)
		{
			string autodiscoverDomain = ExchangeUtility.GetAutodiscoverDomain(SPServiceContext.Current, web.Site.WebApplication);
			if (string.IsNullOrEmpty(autodiscoverDomain))
			{
				ULS.SendTraceTag(2389204u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.VerboseEx, "Autodiscover Domain must be configured when Autodiscover is disabled.");
				return null;
			}
			return string.Format(CultureInfo.InvariantCulture, autodiscoverConfiguration.OWAUrlTemplate, new object[2] { autodiscoverDomain, collabMailboxEmail });
		}
		if (web.AllProperties.ContainsKey("ExchangeTeamMailboxOWAUrl"))
		{
			string text = web.AllProperties["ExchangeTeamMailboxOWAUrl"] as string;
			if (!string.IsNullOrEmpty(text))
			{
				string[] array = text.Split('*');
				if (array.Length != 3)
				{
					return null;
				}
				if (!array[0].Equals(collabMailboxEmail))
				{
					return null;
				}
				long result = 0L;
				if (!long.TryParse(array[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out result))
				{
					return null;
				}
				bool flag = false;
				DateTime dateTime = DateTime.FromBinary(result);
				if (dateTime > DateTime.UtcNow || dateTime + CacheInterval < DateTime.UtcNow)
				{
					flag = true;
				}
				string text2 = array[2];
				string uriString = ReplaceOWAUrlTemplateParameters(text2, web);
				if (Uri.IsWellFormedUriString(uriString, UriKind.Absolute) && text2.EndsWith("SPUrl=<SPUrl>&cmd=contents&folderlist=1&sharepointapp=true&exsvurl=1", StringComparison.Ordinal))
				{
					if (flag)
					{
						Guid webId = web.ID;
						Guid siteId = web.Site.ID;
						Guid traceId = ULS.CorrelationGet();
						Task task = new Task(delegate
						{
							ULS.CorrelationStart(traceId);
							try
							{
								UpdateOwaCache(webId, siteId);
							}
							finally
							{
								ULS.CorrelationEnd();
							}
						});
						task.Start();
					}
					return text2;
				}
			}
		}
		return null;
	}

	private static void UpdateOwaCache(Guid webId, Guid siteId)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			try
			{
				using SPSite sPSite = new SPSite(siteId);
				using SPWeb sPWeb = sPSite.OpenWeb(webId);
				using (new SPServiceContextScope(SPServiceContext.GetContext(sPSite)))
				{
					if (IsWebLinked(sPWeb))
					{
						ULS.SendTraceTag(2372801u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.Medium, "UpdateOwaCache: Updating OWA Cache for Web {0}", sPWeb.ServerRelativeUrl);
						string text = null;
						if (sPWeb.AllProperties.ContainsKey("ExchangeTeamMailboxEmailAddress"))
						{
							text = sPWeb.AllProperties["ExchangeTeamMailboxEmailAddress"] as string;
						}
						if (text != null)
						{
							AutodiscoverResponse autodiscoverResponse = AutoDiscoverOWAAddressTemplateFromExchange(text, sPSite);
							if (autodiscoverResponse.Error == AutodiscoverError.NoError)
							{
								SaveOWACacheAddressTemplate(sPWeb, SPUrlUtility.CombineUrl(autodiscoverResponse.Urls[AutodiscoverSetting.OutlookWebAccessUrl].ToString(), text + "/?SPUrl=<SPUrl>&cmd=contents&folderlist=1&sharepointapp=true&exsvurl=1"), text);
							}
						}
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(2372802u, ULSCat.msoulscat_SPS_CollaborationMailbox, ex);
				throw;
			}
		});
	}

	private static void SaveOWACacheAddressTemplate(SPWeb web, string owaAddress, string collabMailboxEmail)
	{
		if (web.ValidateFormDigest())
		{
			string value = string.Format(CultureInfo.InvariantCulture, "{0}*{1}*{2}", new object[3]
			{
				collabMailboxEmail,
				DateTime.UtcNow.ToBinary().ToString(CultureInfo.InvariantCulture),
				owaAddress
			});
			web.AllProperties["ExchangeTeamMailboxOWAUrl"] = value;
			web.Update();
		}
	}

	public static void ClearOWACacheAddress(SPWeb web)
	{
		if (web.ValidateFormDigest())
		{
			web.AllProperties["ExchangeTeamMailboxOWAUrl"] = null;
			web.Update();
		}
	}

	private static void ClearTeamMailboxStampedAddress(SPWeb web)
	{
		if (web.ValidateFormDigest())
		{
			web.AllProperties["ExchangeTeamMailboxEmailAddress"] = null;
			web.AllProperties["ExchangeTeamMailboxSiteID"] = null;
			web.AllProperties["ExchangeTeamMailboxSiteCollectionUrl"] = null;
			web.Update();
		}
	}

	private static void AutoDiscoverOWAAddressTemplate(CollaborationMailboxResponse response, string collabMailboxEmail)
	{
		AutodiscoverConfiguration autodiscoverConfiguration = GetAutodiscoverConfiguration(SPContext.Current.Site);
		if (!autodiscoverConfiguration.AutodiscoverEnabled)
		{
			string autodiscoverDomain = ExchangeUtility.GetAutodiscoverDomain(SPServiceContext.Current, SPContext.Current.Site.WebApplication);
			if (string.IsNullOrEmpty(autodiscoverDomain))
			{
				ULS.SendTraceTag(2389205u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.VerboseEx, "Autodiscover Domain must be configured when Autodiscover is disabled.");
				response.Status = CollaborationMailboxStatus.UnsupportedSharePointConfiguration;
				response.ErrorCode = 103;
			}
			else
			{
				response.Url = string.Format(CultureInfo.InvariantCulture, autodiscoverConfiguration.OWAUrlTemplate, new object[2] { autodiscoverDomain, collabMailboxEmail });
			}
			return;
		}
		AutodiscoverResponse autodiscoverResponse = AutoDiscoverOWAAddressTemplateFromExchange(collabMailboxEmail, SPContext.Current.Site);
		if (autodiscoverResponse.Error == AutodiscoverError.NoError)
		{
			response.Url = SPUrlUtility.CombineUrl(autodiscoverResponse.Urls[AutodiscoverSetting.OutlookWebAccessUrl].ToString(), collabMailboxEmail + "/?SPUrl=<SPUrl>&cmd=contents&folderlist=1&sharepointapp=true&exsvurl=1");
			return;
		}
		response.Status = GetStatusForError(autodiscoverResponse.Error);
		if (autodiscoverResponse.Error == AutodiscoverError.InvalidUser)
		{
			response.Status = CollaborationMailboxStatus.MailboxNotReady;
		}
		response.ErrorCode = (int)autodiscoverResponse.Error;
	}

	private static AutodiscoverResponse AutoDiscoverOWAAddressTemplateFromExchange(string collabMailboxEmail, SPSite site)
	{
		ExchangeSettings exchangeSettings = ExchangeUtility.GetExchangeSettings(SPServiceContext.Current, site.WebApplication, "SiteMailboxApp");
		if (string.IsNullOrEmpty(exchangeSettings.AutodiscoverDomain))
		{
			string teamMailboxDomain = GetTeamMailboxDomain(site);
			if (!string.IsNullOrEmpty(teamMailboxDomain))
			{
				exchangeSettings.AutodiscoverDomain = teamMailboxDomain;
			}
		}
		AutodiscoverSetting[] request = new AutodiscoverSetting[1];
		return ExchangeUtility.Autodiscover(request, collabMailboxEmail, exchangeSettings);
	}

	private static CollaborationMailboxResponse GetECPProvisionResponse(SPWeb web)
	{
		CollaborationMailboxResponse collaborationMailboxResponse = new CollaborationMailboxResponse();
		collaborationMailboxResponse.Status = CollaborationMailboxStatus.ShowProvisionFrame;
		SPSecurityTokenServiceManager local = SPSecurityTokenServiceManager.Local;
		CollaborationMailboxErrorCodes errorCode;
		if (web.CurrentUser.IsShareByEmailGuestUser)
		{
			collaborationMailboxResponse.Status = CollaborationMailboxStatus.NotSiteOwner;
		}
		else if (web.AssociatedOwnerGroup == null || web.AssociatedMemberGroup == null)
		{
			collaborationMailboxResponse.Status = CollaborationMailboxStatus.MemberGroupsNotAvailable;
			collaborationMailboxResponse.ErrorCode = 102;
			if (web.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
			{
				SPWeb sPWeb = web;
				try
				{
					if (!sPWeb.HasUniqueRoleAssignments)
					{
						sPWeb = web.FirstUniqueAncestorWeb;
					}
					collaborationMailboxResponse.AlternateUrl = SPUrlUtility.CombineUrl(sPWeb.Url, SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "permsetup.aspx"));
				}
				finally
				{
					if (sPWeb != web)
					{
						sPWeb?.Dispose();
					}
				}
			}
		}
		else if (!local.AllowOAuthOverHttp && web.Site.PrimaryUri.Scheme == "http")
		{
			collaborationMailboxResponse.Status = CollaborationMailboxStatus.UnsupportedSharePointConfiguration;
			collaborationMailboxResponse.ErrorCode = 101;
		}
		else if (!ExchangeHasPermissionsToSiteSubscription(web, out errorCode))
		{
			collaborationMailboxResponse.Status = CollaborationMailboxStatus.UnsupportedSharePointConfiguration;
			collaborationMailboxResponse.ErrorCode = (int)errorCode;
		}
		else
		{
			string teamMailboxSmtpAddress = GetTeamMailboxSmtpAddress(web.Site);
			AutoDiscoverECPProvisionAddresses(collaborationMailboxResponse, teamMailboxSmtpAddress);
			if (collaborationMailboxResponse.Url != null)
			{
				collaborationMailboxResponse.Url = collaborationMailboxResponse.Url.Replace("<SPUrl>", SPHttpUtility.UrlKeyValueEncode(GetSPUrlValue(web)));
				collaborationMailboxResponse.Url = collaborationMailboxResponse.Url.Replace("<Title>", SPHttpUtility.UrlKeyValueEncode(web.Title));
				collaborationMailboxResponse.Url = collaborationMailboxResponse.Url.Replace("<SPTMAppUrl>", SPHttpUtility.UrlKeyValueEncode(SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "TeamMailbox/mailbox.aspx")));
			}
		}
		return collaborationMailboxResponse;
	}

	private static bool ExchangeHasPermissionsToSiteSubscription(SPWeb webUser, out CollaborationMailboxErrorCodes errorCode)
	{
		Guid webId = webUser.ID;
		Guid siteId = webUser.Site.ID;
		bool result = false;
		CollaborationMailboxErrorCodes errorCodeInternal = CollaborationMailboxErrorCodes.ExchangeAppPrincipalNotFound;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			try
			{
				using SPSite sPSite = new SPSite(siteId);
				using SPWeb web = sPSite.OpenWeb(webId);
				using (new SPServiceContextScope(SPServiceContext.GetContext(sPSite)))
				{
					result = ExchangeHasPermissionsToSiteSubscriptionInternal(web, out errorCodeInternal);
				}
			}
			catch (SPPrincipalManagementException ex)
			{
				ULS.SendExceptionTag(2447512u, ULSCat.msoulscat_SPS_CollaborationMailbox, ex);
				ULS.SendTraceTag(2447513u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.High, "ExchangeHasPermissionsToSiteSubscription: Unable check App Principal Permissions due to SPPrincipalManagementException {0}", ex);
				result = true;
			}
			catch (UnauthorizedAccessException ex2)
			{
				ULS.SendTraceTag(2447514u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.High, "ExchangeHasPermissionsToSiteSubscription: Unable check App Principal Permissions due to UnauthorizedAccessException {0}", ex2);
				result = true;
			}
			catch (Exception ex3)
			{
				ULS.SendExceptionTag(2447515u, ULSCat.msoulscat_SPS_CollaborationMailbox, ex3);
				throw;
			}
		});
		errorCode = errorCodeInternal;
		return result;
	}

	private static bool ExchangeHasPermissionsToSiteSubscriptionInternal(SPWeb web, out CollaborationMailboxErrorCodes errorCode)
	{
		errorCode = CollaborationMailboxErrorCodes.ExchangeAppPrincipalNotFound;
		SPSecurityTokenServiceManager local = SPSecurityTokenServiceManager.Local;
		if (local == null)
		{
			ULS.SendTraceTag(2447516u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.High, "ExchangeHasPermissionsToSiteSubscription: Unable to get Local SecurityTokenServiceManager");
			return false;
		}
		List<SPAppPrincipal> list = new List<SPAppPrincipal>();
		SPAppPrincipalManager manager = SPAppPrincipalManager.GetManager(web);
		SPAppPrincipalPermissionsManager sPAppPrincipalPermissionsManager = new SPAppPrincipalPermissionsManager(web);
		SPAppPrincipal sPAppPrincipal;
		foreach (SPTrustedSecurityTokenService trustedSecurityTokenService in local.TrustedSecurityTokenServices)
		{
			if (trustedSecurityTokenService.RegisteredIssuerName.StartsWith("00000002-0000-0ff1-ce00-000000000000@", StringComparison.Ordinal) && trustedSecurityTokenService.IsSelfIssuer)
			{
				ULS.SendTraceTag(2447517u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.Verbose, "ExchangeHasPermissionsToSiteSubscription: Found TrustedSecurityTokenService: {0}", trustedSecurityTokenService.RegisteredIssuerName);
				sPAppPrincipal = manager.LookupAppPrincipal(SPAppPrincipalIdentityProvider.External, SPAppPrincipalName.CreateFromNameIdentifier(trustedSecurityTokenService.RegisteredIssuerName));
				if (sPAppPrincipal != null)
				{
					list.Add(sPAppPrincipal);
					continue;
				}
				ULS.SendTraceTag(2447518u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.High, "ExchangeHasPermissionsToSiteSubscription: Unable to get App Principal for TrustedSecurityTokenService: {0}", trustedSecurityTokenService.RegisteredIssuerName);
			}
		}
		sPAppPrincipal = manager.LookupAppPrincipal(SPAppPrincipalIdentityProvider.External, SPAppPrincipalName.CreateFromAppPrincipalIdentifier("00000002-0000-0ff1-ce00-000000000000"));
		if (sPAppPrincipal != null)
		{
			list.Add(sPAppPrincipal);
		}
		if (list.Count == 0)
		{
			errorCode = CollaborationMailboxErrorCodes.ExchangeAppPrincipalNotFound;
			ULS.SendTraceTag(2447519u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.High, "ExchangeHasPermissionsToSiteSubscription: No Exchange App Principals Found");
			return false;
		}
		foreach (SPAppPrincipal item in list)
		{
			if (sPAppPrincipalPermissionsManager.GetAppPrincipalSiteSubscriptionContentPermission(item) == SPAppPrincipalPermissionKind.FullControl)
			{
				if (sPAppPrincipalPermissionsManager.IsAppOnlyPolicyAllowed(item))
				{
					return true;
				}
				ULS.SendTraceTag(2447520u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.Medium, "ExchangeHasPermissionsToSiteSubscription: AppPrincipal {0} does not have App Only Permissions in Site Subscription", item.NameIdentifier);
			}
			else
			{
				ULS.SendTraceTag(2447521u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.Medium, "ExchangeHasPermissionsToSiteSubscription: AppPrincipal {0} does not have Full Control Permissions in Site Subscription", item.NameIdentifier);
			}
		}
		errorCode = CollaborationMailboxErrorCodes.ExchangeAppPrincipalMissingPermissions;
		return false;
	}

	private static string GetTeamMailboxSmtpAddress(SPSite site)
	{
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(SPServiceContext.Current);
		string value;
		if (settings != null)
		{
			settings.TryGetProperty("ExchangeTeamMailboxDomain", out value);
			if (!string.IsNullOrEmpty(value))
			{
				value = NormalizeECPAutodiscoverSmtpAddress(value);
				ULS.SendTraceTag(1949899u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.VerboseEx, "GetTeamMailboxSmtpAddress: Returning Site Subscription Domain: {0}", value);
				return value;
			}
		}
		value = site.WebApplication.Properties["ExchangeTeamMailboxDomain"] as string;
		if (!string.IsNullOrEmpty(value))
		{
			value = NormalizeECPAutodiscoverSmtpAddress(value);
			ULS.SendTraceTag(1949900u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.VerboseEx, "GetTeamMailboxSmtpAddress: Returning Web Application Domain: {0}", value);
			return value;
		}
		ULS.SendTraceTag(2220878u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.High, "Unable to get Site Mailbox SMTP address. The Site Mailbox SMTP address or domain must be configured in order to use site mailboxes.");
		return null;
	}

	private static string NormalizeECPAutodiscoverSmtpAddress(string ecpAutodiscoverSmtpAddress)
	{
		if (ecpAutodiscoverSmtpAddress.IndexOf('@') < 0)
		{
			ecpAutodiscoverSmtpAddress = "FederatedEmail.4c1f4d8b-8179-4148-93bf-00a95fa1e042@" + ecpAutodiscoverSmtpAddress;
		}
		return ecpAutodiscoverSmtpAddress;
	}

	private static string GetTeamMailboxDomain(SPSite site)
	{
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(SPServiceContext.Current);
		string value;
		if (settings != null)
		{
			settings.TryGetProperty("ExchangeTeamMailboxDomain", out value);
			if (!string.IsNullOrEmpty(value))
			{
				value = NormalizeTeamMailboxDomain(value);
				ULS.SendTraceTag(1949902u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.VerboseEx, "GetTeamMailboxDomain: Returning Site Subscription Domain: {0}", value);
				return value;
			}
		}
		value = site.WebApplication.Properties["ExchangeTeamMailboxDomain"] as string;
		if (!string.IsNullOrEmpty(value))
		{
			value = NormalizeTeamMailboxDomain(value);
			ULS.SendTraceTag(1949903u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.VerboseEx, "GetTeamMailboxDomain: Returning Web Application Domain: {0}", value);
			return value;
		}
		return null;
	}

	private static string NormalizeTeamMailboxDomain(string teamMailboxDomain)
	{
		int num = teamMailboxDomain.IndexOf('@');
		if (num >= 0)
		{
			teamMailboxDomain = teamMailboxDomain.Substring(checked(num + 1));
		}
		return teamMailboxDomain;
	}

	private static void AutoDiscoverECPProvisionAddresses(CollaborationMailboxResponse response, string userEmail)
	{
		AutodiscoverConfiguration autodiscoverConfiguration = GetAutodiscoverConfiguration(SPContext.Current.Site);
		if (!autodiscoverConfiguration.AutodiscoverEnabled)
		{
			string autodiscoverDomain = ExchangeUtility.GetAutodiscoverDomain(SPServiceContext.Current, SPContext.Current.Site.WebApplication);
			if (string.IsNullOrEmpty(autodiscoverDomain))
			{
				ULS.SendTraceTag(2389206u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.VerboseEx, "Autodiscover Domain must be configured when Autodiscover is disabled.");
				response.Status = CollaborationMailboxStatus.UnsupportedSharePointConfiguration;
				response.ErrorCode = 103;
			}
			else
			{
				response.Url = string.Format(CultureInfo.InvariantCulture, autodiscoverConfiguration.ECPUrlTemplate, new object[1] { autodiscoverDomain });
			}
		}
		else if (userEmail == null)
		{
			response.Status = CollaborationMailboxStatus.UnsupportedSharePointConfiguration;
			response.ErrorCode = 103;
		}
		else
		{
			AutodiscoverResponse autodiscoverResponse = ExchangeUtility.Autodiscover(new AutodiscoverSetting[2]
			{
				AutodiscoverSetting.ExchangeControlPanelUrl,
				AutodiscoverSetting.CreateCollaborationMailboxUrl
			}, userEmail, ExchangeUtility.GetExchangeSettings(SPServiceContext.Current, SPContext.Current.Site.WebApplication, "SiteMailboxApp"));
			if (autodiscoverResponse.Error == AutodiscoverError.NoError)
			{
				response.Url = autodiscoverResponse.Urls[AutodiscoverSetting.ExchangeControlPanelUrl].ToString() + autodiscoverResponse.Urls[AutodiscoverSetting.CreateCollaborationMailboxUrl].ToString();
				return;
			}
			response.Status = GetStatusForError(autodiscoverResponse.Error);
			response.ErrorCode = (int)autodiscoverResponse.Error;
		}
	}

	private static CollaborationMailboxStatus GetStatusForError(AutodiscoverError autodiscoverErrors)
	{
		switch (autodiscoverErrors)
		{
		case AutodiscoverError.UnsupportedVersion:
			return CollaborationMailboxStatus.UnsupportedExchangeVersion;
		case AutodiscoverError.ExchangeClientNotAvailable:
			return CollaborationMailboxStatus.EwsClientMissing;
		case AutodiscoverError.OAuthNotSupported:
		case AutodiscoverError.OAuthException:
		case AutodiscoverError.InvalidAutodiscoverDomain:
			return CollaborationMailboxStatus.UnsupportedSharePointConfiguration;
		case AutodiscoverError.InvalidUser:
		case AutodiscoverError.UnauthorizedUser:
			return CollaborationMailboxStatus.UnsupportedExchangeTopology;
		default:
			return CollaborationMailboxStatus.AutoDiscoverFailed;
		}
	}

	internal static bool HasSiteCollectionUrlChanged(SPWeb web)
	{
		if (web.AllProperties.ContainsKey("ExchangeTeamMailboxSiteCollectionUrl"))
		{
			return !NormalizeWebUrl(web.Site.PrimaryUri.ToString()).Equals(NormalizeWebUrl(web.AllProperties["ExchangeTeamMailboxSiteCollectionUrl"] as string), StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	internal static bool HasWebIdChanged(SPWeb web)
	{
		if (web.AllProperties.ContainsKey("ExchangeTeamMailboxSiteID"))
		{
			if (Guid.TryParse(web.AllProperties["ExchangeTeamMailboxSiteID"] as string, out var result))
			{
				return result != web.ID;
			}
			return true;
		}
		return false;
	}

	private static string NormalizeWebUrl(string url)
	{
		if (!url.EndsWith("/", StringComparison.Ordinal))
		{
			url += "/";
		}
		return new Uri(url).ToString();
	}

	private static string GetSPUrlValue(SPWeb web)
	{
		Uri primaryUri = web.Site.PrimaryUri;
		Uri uri = new Uri(primaryUri, web.ServerRelativeUrl);
		return uri.ToString();
	}

	private static string ReplaceOWAUrlTemplateParameters(string urlTemplate, SPWeb web)
	{
		string text = urlTemplate;
		if (text != null)
		{
			text = text.Replace("<SPUrl>", SPHttpUtility.UrlKeyValueEncode(GetSPUrlValue(web)));
		}
		return text;
	}

	internal static bool IsWebLinked(SPWeb web)
	{
		string text = null;
		if (web.AllProperties.ContainsKey("ExchangeTeamMailboxEmailAddress"))
		{
			text = web.AllProperties["ExchangeTeamMailboxEmailAddress"] as string;
		}
		return text != null;
	}

	private static AutodiscoverConfiguration GetAutodiscoverConfiguration(SPSite site)
	{
		AutodiscoverConfiguration autodiscoverConfiguration = new AutodiscoverConfiguration();
		autodiscoverConfiguration.AutodiscoverEnabled = true;
		autodiscoverConfiguration.OWAUrlTemplate = "https://{0}/owa/{1}/?SPUrl=<SPUrl>&cmd=contents&folderlist=1&sharepointapp=true&exsvurl=1&realm=office365.com";
		autodiscoverConfiguration.ECPUrlTemplate = "https://{0}/ecp/?ftr=TeamMailboxCreating&SPUrl=<SPUrl>&Title=<Title>&SPTMAppUrl=<SPTMAppUrl>&exsvurl=1&realm=office365.com";
		string value = site.WebApplication.Properties["ExchangeSiteMailboxEnableAutodiscover"] as string;
		if (!string.IsNullOrEmpty(value))
		{
			bool result = false;
			if (bool.TryParse(value, out result))
			{
				ULS.SendTraceTag(2389208u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.VerboseEx, "IsAutodiscoverDisabled: Returning WebApplication AutodiscoverEnabled: {0}", result);
				autodiscoverConfiguration.AutodiscoverEnabled = result;
			}
		}
		value = site.WebApplication.Properties["ExchangeSiteMailboxOWATemplate"] as string;
		if (!string.IsNullOrEmpty(value))
		{
			autodiscoverConfiguration.OWAUrlTemplate = value;
		}
		value = site.WebApplication.Properties["ExchangeSiteMailboxECPTemplate"] as string;
		if (!string.IsNullOrEmpty(value))
		{
			autodiscoverConfiguration.ECPUrlTemplate = value;
		}
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(SPServiceContext.Current);
		if (settings != null)
		{
			settings.TryGetProperty("ExchangeSiteMailboxEnableAutodiscover", out value);
			if (!string.IsNullOrEmpty(value))
			{
				bool result2 = false;
				if (bool.TryParse(value, out result2))
				{
					ULS.SendTraceTag(2389207u, ULSCat.msoulscat_SPS_CollaborationMailbox, ULSTraceLevel.VerboseEx, "IsAutodiscoverDisabled: Returning Site Subscription AutodiscoverEnabled: {0}", result2);
					autodiscoverConfiguration.AutodiscoverEnabled = result2;
				}
			}
			settings.TryGetProperty("ExchangeSiteMailboxOWATemplate", out value);
			if (!string.IsNullOrEmpty(value))
			{
				autodiscoverConfiguration.OWAUrlTemplate = value;
			}
			settings.TryGetProperty("ExchangeSiteMailboxECPTemplate", out value);
			if (!string.IsNullOrEmpty(value))
			{
				autodiscoverConfiguration.ECPUrlTemplate = value;
			}
		}
		return autodiscoverConfiguration;
	}
}
