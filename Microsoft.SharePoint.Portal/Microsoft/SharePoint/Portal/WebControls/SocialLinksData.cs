using System.Globalization;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class SocialLinksData
{
	public readonly string DocumentsText;

	public readonly string DocumentsUrl;

	public readonly string NewsfeedText;

	public readonly string NewsfeedUrl;

	public readonly string SitesText;

	public readonly string SitesUrl;

	public readonly string YammerText;

	public readonly string YammerUrl;

	public static SocialLinksData GetSocialLinks(string mySiteHostUrl, string personalDocumentsHostUrl = null, string personalSitesHostUrl = null)
	{
		bool isSiteHybird = true;
		bool isDocumentsHostHybrid = true;
		if (string.IsNullOrEmpty(personalDocumentsHostUrl))
		{
			personalDocumentsHostUrl = mySiteHostUrl;
			isDocumentsHostHybrid = false;
		}
		if (string.IsNullOrEmpty(personalSitesHostUrl))
		{
			personalSitesHostUrl = mySiteHostUrl;
			isSiteHybird = false;
		}
		return new SocialLinksData(isSiteHybird, isDocumentsHostHybrid, mySiteHostUrl, personalDocumentsHostUrl, personalSitesHostUrl);
	}

	private SocialLinksData(bool isSiteHybird, bool isDocumentsHostHybrid, string mySiteHostURL, string personalDocumentsHostUrl, string personalSitesHostUrl)
	{
		if (SPContext.Current == null || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU25))
		{
			personalSitesHostUrl = personalDocumentsHostUrl;
		}
		NewsfeedText = StringResourceManager.GetString(LocStringId.MySuiteLinks_Newsfeed);
		YammerText = "Yammer";
		SitesText = StringResourceManager.GetString(LocStringId.MySuiteLinks_Sites);
		DocumentsText = SPUtility.GetLocalizedString("$Resources:spscore,OneDrive;", null, checked((uint)CultureInfo.CurrentUICulture.LCID));
		NewsfeedUrl = SPUrlUtility.CombineUrl(mySiteHostURL, "/default.aspx");
		YammerUrl = "http://go.microsoft.com/fwlink/?LinkId=327802";
		SitesUrl = SPUrlUtility.CombineUrl(personalSitesHostUrl, SPUrlUtility.CombineUrl(SPUtility.RELATIVE_LAYOUTS_LATESTVERSION, "/MySite.aspx?MySiteRedirect=AllSites" + (isSiteHybird ? "&Source=SP2016" : "")));
		DocumentsUrl = SPUrlUtility.CombineUrl(personalDocumentsHostUrl, SPUrlUtility.CombineUrl(SPUtility.RELATIVE_LAYOUTS_LATESTVERSION, "/MySite.aspx?MySiteRedirect=AllDocuments" + (isDocumentsHostHybrid ? "&Source=SP2016" : "")));
	}
}
