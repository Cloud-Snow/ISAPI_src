using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FeedRedirectorPage : LayoutsPageBase
{
	private const string AtMentionType = "MENTION";

	private const string HashTagType = "TAG";

	private const string PrivacySettingsType = "PRIVACY";

	protected void Page_Load(object sender, EventArgs e)
	{
		string value = SPRequestParameterUtility.GetValue<string>(base.Request, "type");
		string value2 = SPRequestParameterUtility.GetValue<string>(base.Request, "value");
		if (string.IsNullOrEmpty(value) || string.IsNullOrEmpty(value2))
		{
			ULS.SendTraceTag(2418121u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "FeedRedirectorPage.Page_Load: Some arguments missing.");
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.Communities_FeedRedirectInvalidType));
			return;
		}
		string url;
		switch (value.ToUpperInvariant())
		{
		case "MENTION":
			url = BuildRedirectForAtMention(value2);
			break;
		case "TAG":
			url = BuildRedirectForHashTag(value2);
			break;
		case "PRIVACY":
			url = BuildRedirectForPrivacySettings(value2);
			break;
		default:
			ULS.SendTraceTag(2418122u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "FeedRedirectorPage.Page_Load: Invalid redirection type.");
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.Communities_FeedRedirectInvalidType));
			return;
		}
		if (!SPUtility.Redirect(url, SPRedirectFlags.Trusted, Context))
		{
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.Communities_FeedRedirectInvalidType));
		}
	}

	private string BuildRedirectForHashTag(string tag)
	{
		try
		{
			string tagProfilePageUrl = MBUtilities.GetTagProfilePageUrl(GetMySiteHost());
			if (tagProfilePageUrl == null)
			{
				ULS.SendTraceTag(2418123u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "FeedRedirectorPage.BuildRedirectForHashTag: Unable to locate tag page");
				ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.Communities_FeedRedirectTagRedirectNotFound));
				return null;
			}
			TaxonomySession taxonomySession = new TaxonomySession(base.Site);
			TermStore defaultKeywordsTermStore = taxonomySession.DefaultKeywordsTermStore;
			TermSet hashTagsTermSet = defaultKeywordsTermStore.HashTagsTermSet;
			TermCollection terms = hashTagsTermSet.GetTerms(tag, trimUnavailable: false);
			if (terms.Count != 1)
			{
				ULS.SendTraceTag(2476128u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "FeedRedirectorPage.BuildRedirectForHashTag: Unable to locate tag");
				ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.Communities_FeedRedirectTagRedirectNotFound));
				return null;
			}
			Term term = terms[0];
			return MBUtilities.ComposeTagProfileUrl(tagProfilePageUrl, term.Id);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(2418124u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "FeedRedirectorPage.BuildRedirectForHashTag: Exception when building tag url:" + ex.ToString());
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.Communities_FeedRedirectTagRedirectNotFound));
			return null;
		}
	}

	private static string GetMySiteHost()
	{
		if (UserProfileManager.IsAvailable(SPServiceContext.Current))
		{
			UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
			if (userProfile != null)
			{
				return userProfile.UserProfileManager.MySiteHostUrl;
			}
		}
		return null;
	}

	private static string BuildRedirectForAtMention(string accountName)
	{
		try
		{
			accountName = MicrofeedEntityDictionary.DecodedClaimsProfileLookupName(accountName);
			UserProfile userProfile = MBUtilities.GetUserProfile(accountName, SPServiceContext.Current);
			if (userProfile == null || userProfile.PublicUrl == null)
			{
				ULS.SendTraceTag(2418125u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "FeedRedirectorPage.BuildRedirectForHashTag: Unable to locate profile for user " + accountName);
				ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.Communities_FeedRedirectUserRedirectNotFound));
				return null;
			}
			return userProfile.PublicUrl.ToString();
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(2418126u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "FeedRedirectorPage.BuildRedirectForAtMention: Exception when building user url:" + ex.ToString());
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.Communities_FeedRedirectUserRedirectNotFound));
			return null;
		}
	}

	private static string BuildRedirectForPrivacySettings(string sourceUrl)
	{
		try
		{
			return UserProfileGlobal.GetEditProfileUrl(SPServiceContext.Current, sourceUrl, "Preferences");
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(2418127u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "FeedRedirectorPage.BuildRedirectForPrivacySettings: Exception when building privacy settings url:" + ex.ToString());
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.Communities_FeedRedirectPrivacySettingsError));
			return null;
		}
	}
}
