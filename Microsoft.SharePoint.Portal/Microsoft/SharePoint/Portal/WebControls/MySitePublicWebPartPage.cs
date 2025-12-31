using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Represents the public My Site page of the user.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class MySitePublicWebPartPage : PersonalWebPartPage
{
	protected const string c_keyPrivacySelected = "__PrivacySelected__";

	protected const string PersonalPageUrlName = "person.aspx";

	protected const string MyPeoplePageUrlName = "mypeople.aspx";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected MiniConsole miniConsole;

	internal static string SearchboxLeftNavPlaceHolder = "DeltaPlaceHolderSearchAreaLeftNav";

	/// <summary>Gets or sets the privacy for the My Site public page.</summary>
	/// <returns>The Privacy set on the My Site public page.</returns>
	public Privacy PrivacySelected
	{
		get
		{
			if (DesignTimeHtmlProviderHelper.IsRenderingDesignTime)
			{
				return Privacy.Public;
			}
			object obj = ViewState["__PrivacySelected__"];
			return (Privacy)obj;
		}
		set
		{
			ViewState["__PrivacySelected__"] = value;
		}
	}

	public MySitePublicWebPartPage()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		if ((ServerApplication.IsSPO && HandleRedirectInSPO()) || (!ServerApplication.IsSPO && HandleRedirectInOnPrem()))
		{
			return;
		}
		if (Page.Request.FilePath.IndexOf("person.aspx", StringComparison.OrdinalIgnoreCase) >= 0 && UserProfileGlobal.SupportsPersonImmersiveView() && SPAlternateUrl.ContextUri != null && SPAlternateUrl.ContextUri.AbsolutePath.IndexOf("person.aspx", StringComparison.OrdinalIgnoreCase) >= 0)
		{
			string url = SPAlternateUrl.ContextUri.PathAndQuery.ToLowerInvariant().Replace("person.aspx", "PersonImmersive.aspx");
			SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current);
			return;
		}
		using (new SPMonitoredScope("MySitePublicWebPartPage.OnInit"))
		{
			UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(SPServiceContext.Current);
			ULS.PerfmonInstanceIncrement(proxy.PerfmonInstanceHandle, PCID.SspPublicThroughput, 1L);
			base.OnInit(e);
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (base.Profile != null)
		{
			SocialItemUrlNormalizer.SetPageUri(Page, base.Profile.PublicUrl, Context);
		}
		try
		{
			SPUserProfilePage sPUserProfilePage = null;
			if (Page.Request.FilePath.ToLower().Contains("person.aspx"))
			{
				SPUserEngagement.WriteLog("ViewUserProfile_" + (base.Profile.IsSelf ? "Myself" : "OtherPerson"), new Dictionary<string, object> { 
				{
					"YammerSwitch",
					YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null"
				} });
				sPUserProfilePage = new SPUserProfilePage("ViewUserProfile", base.Profile.IsSelf ? "Myself" : "OtherPerson", YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
			}
			if (Page.Request.FilePath.ToLower().Contains("mypeople.aspx"))
			{
				SPUserEngagement.WriteLog("ViewMyPeople_" + (base.Profile.IsSelf ? "Myself" : "OtherPerson"), new Dictionary<string, object> { 
				{
					"YammerSwitch",
					YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null"
				} });
				sPUserProfilePage = new SPUserProfilePage("ViewMyPeople", base.Profile.IsSelf ? "Myself" : "OtherPerson", YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
			}
			sPUserProfilePage?.WriteLog();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4064026u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Engagement logging failure: {0}", ex.ToString());
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		if (base.IsProfileError || base.Profile == null || !base.Profile.IsSelf)
		{
			if (!base.IsProfileError && base.Profile == null)
			{
				ULS.SendTraceTag(5789783u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySitePublicWebPartPage.OnPreRender: Profile object is null and IsProfileError is set to false.");
			}
			Control control = base.Master;
			if (control != null)
			{
				control = control.FindControl("PlaceHolderTopNavBar");
			}
			if (control != null)
			{
				control = control.FindControl("PlaceHolderHorizontalNav");
			}
			if (control != null)
			{
				control = control.FindControl("TopNavigationMenu");
			}
			if (control != null)
			{
				control.Visible = false;
			}
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.MoveSearchToLeftNav))
		{
			Control master = base.Master;
			Control control2 = null;
			Control control3 = null;
			if (master != null)
			{
				control2 = master.FindControl(SearchboxLeftNavPlaceHolder);
				control3 = master.FindControl("PlaceHolderMain");
			}
			if (control2 != null && control3 != null)
			{
				Control control4 = control3.FindControl("searchInputBox");
				if (control4 != null)
				{
					control4.Visible = false;
				}
			}
		}
		base.OnPreRender(e);
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current == null)
		{
			return;
		}
		current.TrimById("Ribbon.Read");
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null || contextWeb.CurrentUser == null || !contextWeb.CurrentUser.IsSiteAdmin)
		{
			if (contextWeb == null)
			{
				ULS.SendTraceTag(5789784u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySitePublicWebPartPage.OnPreRender: Web object is null.");
			}
			if (contextWeb.CurrentUser == null)
			{
				ULS.SendTraceTag(5789785u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySitePublicWebPartPage.OnPreRender: Web.CurrentUser object is null.");
			}
			current.TrimById("Ribbon.WebPartPage");
		}
	}

	/// <summary>Returns the effective privacy set for the My Site public page.</summary>
	/// <returns>The effective privacy.</returns>
	/// <param name="page">A My Site public page.</param>
	public static Privacy GetEffectivePrivacy(Page page)
	{
		return AsSeenBy.GetEffectivePrivacy(page);
	}

	private bool HandleRedirectInSPO()
	{
		UserProfile userProfile = null;
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(SPAlternateUrl.ContextUri.Query);
		using (new SPMonitoredScope("MySitePublicWebPartPage.HandleRedirectInSPO"))
		{
			string text = nameValueCollection["SourceVersion"];
			bool flag = !string.IsNullOrEmpty(text) && IsCurrentPageUserProfilePage();
			bool flag2 = false;
			if (flag)
			{
				ULS.SendTraceTag(8721936u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Got Redirection Request From OnPrem Version: {0}.", text);
				if (text == "SP15")
				{
					SPReliabilityMonitorBase.WriteUsageTag(8721937u, "Got Redirection Request From OnPrem 15", null, default(Guid), new Dictionary<string, object> { { "HybridUserProfileOnPremVersion", text } });
				}
				else if (text == "SP16")
				{
					SPReliabilityMonitorBase.WriteUsageTag(8721938u, "Got Redirection Request From OnPrem 16", null, default(Guid), new Dictionary<string, object> { { "HybridUserProfileOnPremVersion", text } });
				}
				if (!ProfilePropertyLoader.IsHybridUserProfileFlightOn())
				{
					ULS.SendTraceTag(8721939u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "The Flighting for HybridUserProfile is turned off, redirecting back to OnPrem.");
					SPReliabilityMonitorBase.WriteUsageTag(8721940u, "The Flighting for HybridUserProfile is turned off, redirecting back to OnPrem.");
				}
				else if (!IsPersonMagazineOrProfileInDelveFlightOn())
				{
					ULS.SendTraceTag(8794133u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "The Flighting for PersonMagazineOrProfileInDelve is turned off, redirecting back to OnPrem.");
					SPReliabilityMonitorBase.WriteUsageTag(8794134u, "The Flighting for PersonMagazineOrProfileInDelve is turned off, redirecting back to OnPrem.");
				}
				else
				{
					ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(this);
					if (profilePropertyLoader != null)
					{
						userProfile = profilePropertyLoader.GetUserProfileWithOnPremIdentities(nameValueCollection["Sid"], nameValueCollection["AccountName"], nameValueCollection["UPN"], nameValueCollection["Email"], nameValueCollection["SipAddress"]);
						if (userProfile != null)
						{
							flag2 = true;
						}
						else if (SPClaimProviderManager.IsEncodedClaim(nameValueCollection["AccountName"]))
						{
							SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(nameValueCollection["AccountName"]);
							flag2 = sPClaim != null && !string.IsNullOrWhiteSpace(sPClaim.Value);
						}
					}
				}
				if (flag2 && RedirectToPersonMagazineIfAvailable(userProfile))
				{
					base.Response.End();
					return true;
				}
				string url = UrlUtility.SafeAppendQueryStringParameter(nameValueCollection["Source"], "NoRedirect", "Yes");
				if (SPUtility.Redirect(url, SPRedirectFlags.Static | SPRedirectFlags.DoNotEndResponse, HttpContext.Current))
				{
					ULS.SendTraceTag(8721941u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Redirect back to onPrem for hybrid scenario.");
					return true;
				}
			}
			if (IsPersonMagazineOrProfileInDelveFlightOn() && RedirectToPersonMagazineIfAvailable(userProfile))
			{
				base.Response.End();
				return true;
			}
		}
		return false;
	}

	private bool HandleRedirectInOnPrem()
	{
		if (RedirectToHybridUserProfileIfAvailable())
		{
			base.Response.End();
			return true;
		}
		return false;
	}

	private bool RedirectToHybridUserProfileIfAvailable()
	{
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("RedirectToHybridUserProfileIfAvailable", TaggingUtilities.ReserveTag(8721944u), TaggingUtilities.ReserveTag(8721945u), TaggingUtilities.ReserveTag(8721946u)))
		{
			if (!IsCurrentPageUserProfilePage())
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8794135u), "Not PersonImmersive or 'Person.aspx', not redirecting. '" + GetType().FullName + "'");
				return false;
			}
			NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(SPAlternateUrl.ContextUri.Query);
			if (!string.IsNullOrWhiteSpace(nameValueCollection["NoRedirect"]))
			{
				return false;
			}
			string text = nameValueCollection["AccountName"];
			string text2 = nameValueCollection["Email"];
			UserProfile userProfile = null;
			ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(this);
			if (profilePropertyLoader != null && (!string.IsNullOrEmpty(text) || !string.IsNullOrEmpty(text2)))
			{
				if (!string.IsNullOrEmpty(text) && SPClaimProviderManager.IsEncodedClaim(text))
				{
					SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(text);
					text = ((sPClaim != null) ? sPClaim.Value : text);
				}
				userProfile = profilePropertyLoader.GetUserProfileWithOnPremIdentities(string.Empty, text, text, text2, string.Empty);
			}
			else
			{
				userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
			}
			if (userProfile == null)
			{
				ULS.SendTraceTag(8721947u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Unable to retrive user profile from user name: {0}", text);
				return false;
			}
			string text3 = GenerateHybridRedirectUrl(userProfile, SPAlternateUrl.ContextUri.AbsoluteUri);
			if (string.IsNullOrWhiteSpace(text3))
			{
				return false;
			}
			if (SPUtility.Redirect(text3, SPRedirectFlags.Static | SPRedirectFlags.DoNotEndResponse | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current))
			{
				sPReliabilityMonitor.Success();
				return true;
			}
		}
		return false;
	}

	private bool RedirectToPersonMagazineIfAvailable(UserProfile profileIn)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("PersonalMagazineRedirect", TaggingUtilities.ReserveTag(6907668u), TaggingUtilities.ReserveTag(6907669u), TaggingUtilities.ReserveTag(6907670u));
		if (!IsCurrentPageUserProfilePage())
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6907673u), "Not PersonImmersive or 'Person.aspx', not redirecting. '" + GetType().FullName + "'");
			return false;
		}
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(SPAlternateUrl.ContextUri.Query);
		if (!string.IsNullOrWhiteSpace(nameValueCollection["NoRedirect"]))
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6907671u), "NoRedirect specified in query string.");
			return false;
		}
		string text = nameValueCollection["Source"];
		if (!string.IsNullOrWhiteSpace(text))
		{
			NameValueCollection nameValueCollection2 = HttpUtility.ParseQueryString(text);
			if (!string.IsNullOrWhiteSpace(nameValueCollection2["NoRedirect"]))
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6907672u), "NoRedirect specified in query string Source.");
				return false;
			}
		}
		string text2 = nameValueCollection["AccountName"];
		string text3 = string.Empty;
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ProfileInDelve))
		{
			text3 = SPUrlUtility.CombineUrl(SPContext.Current.Site.Url, SPUtility.ContextLayoutsFolder);
			text3 = SPUrlUtility.CombineUrl(text3, "me.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("v", "profile") + "&" + SPHttpUtility.UrlKeyValueEncode("origin", "profile");
			if (!string.IsNullOrEmpty(text2) || profileIn != null)
			{
				string text4 = string.Empty;
				try
				{
					text4 = ((profileIn != null) ? profileIn.AccountName : text2);
					if (SPClaimProviderManager.IsEncodedClaim(text4))
					{
						text4 = SPClaimProviderManager.Local.DecodeClaim(text4).Value;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7451802u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Unable to decode user claim from accountname:{0}, exception {1}", text2, ex.Message);
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7451803u), "Unable to get decode user claim from accountname:" + text2);
				}
				if (string.IsNullOrEmpty(text4))
				{
					try
					{
						UserProfile userProfile = profileIn ?? ProfileLoader.GetProfileLoader().GetUserProfileManager().GetUserProfile(text2);
						text4 = userProfile.SipAddress;
					}
					catch (UserNotFoundException)
					{
						string text5 = string.Format(CultureInfo.InvariantCulture, "SPUtility.Redirect failed: User {0} not found", new object[1] { text2 });
						ULS.SendTraceTag(7422790u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text5);
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7422791u), text5);
						return false;
					}
					catch (Exception ex3)
					{
						ULS.SendTraceTag(7422792u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, ex3.Message + ex3.StackTrace);
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7422793u), ex3);
						return false;
					}
				}
				if (string.IsNullOrEmpty(text4))
				{
					ULS.SendTraceTag(7451804u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Unable to get user name from account name:" + text2);
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7451805u), "Unable to get user name from account name:" + text2);
					return false;
				}
				text3 = text3 + "&" + SPHttpUtility.UrlKeyValueEncode("p", text4);
			}
		}
		if (base.Request != null)
		{
			string text6 = ((base.Request.UrlReferrer != null) ? base.Request.UrlReferrer.ToString() : null);
			ULS.SendTraceTag(7214557u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Attempting to redirect user with UrlReferrer '{0}'.", text6);
		}
		if (SPUtility.Redirect(text3, SPRedirectFlags.Static | SPRedirectFlags.DoNotEndResponse, HttpContext.Current))
		{
			sPReliabilityMonitor.Success();
			return true;
		}
		sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6907674u), "SPUtility.Redirect failed");
		return false;
	}

	private bool IsCurrentPageUserProfilePage()
	{
		return SPAlternateUrl.ContextUri.LocalPath.ToLower().EndsWith("/" + "person.aspx".ToLower());
	}

	private bool IsPersonMagazineOrProfileInDelveFlightOn()
	{
		if (SPContext.Current != null)
		{
			if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PersonMagazine))
			{
				return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ProfileInDelve);
			}
			return true;
		}
		return false;
	}

	internal static string GenerateHybridRedirectUrl(UserProfile userProfile, string returnBackUrl)
	{
		try
		{
			if (userProfile == null || !userProfile.IsPersonalSiteHybridRemote)
			{
				ULS.SendTraceTag(8721942u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "The target user is set IsPersonalProfileHybridRemote = false, so will not redirect.");
				return null;
			}
			Uri hybridRemotePersonalSiteHostUrl = userProfile.HybridRemotePersonalSiteHostUrl;
			string text = ((hybridRemotePersonalSiteHostUrl == null) ? string.Empty : UrlUtility.EnsureNoTrailingSlash(hybridRemotePersonalSiteHostUrl.ToString()));
			if (string.IsNullOrWhiteSpace(text))
			{
				return null;
			}
			string text2 = ((userProfile.SID() != null) ? Helpers.ConvertSidToString(userProfile.SID(), userProfile.IsWindowsAccount) : null);
			string sipAddress = userProfile.SipAddress;
			string propertyValue = MySiteUserControlHelpers.GetPropertyValue(userProfile, "SPS-UserPrincipalName");
			string propertyValue2 = MySiteUserControlHelpers.GetPropertyValue(userProfile, "WorkEmail");
			string accountName = userProfile.AccountName;
			if (string.IsNullOrWhiteSpace(accountName) && string.IsNullOrWhiteSpace(sipAddress) && string.IsNullOrWhiteSpace(text2) && string.IsNullOrWhiteSpace(propertyValue2))
			{
				return null;
			}
			string strUrl = text + "/person.aspx";
			if (!string.IsNullOrWhiteSpace(text2))
			{
				strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "Sid", text2);
			}
			if (!string.IsNullOrWhiteSpace(accountName))
			{
				strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "AccountName", accountName);
			}
			if (!string.IsNullOrWhiteSpace(propertyValue))
			{
				strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "UPN", propertyValue);
			}
			if (!string.IsNullOrWhiteSpace(sipAddress))
			{
				strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "SipAddress", sipAddress);
			}
			if (!string.IsNullOrWhiteSpace(propertyValue2))
			{
				strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "Email", propertyValue2);
			}
			strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "SourceVersion", "SP16");
			return UrlUtility.SafeAppendQueryStringParameter(strUrl, "Source", returnBackUrl);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8721943u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GenerateHybridRedirectUrl Failed with Exception: {0}", ex.Message);
			return null;
		}
	}
}
