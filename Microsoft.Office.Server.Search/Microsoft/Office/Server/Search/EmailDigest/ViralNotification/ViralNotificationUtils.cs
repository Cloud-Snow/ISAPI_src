using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.EmailDigest;
using Microsoft.Office.Server.Search.EmailDigest.Common;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.EmailDigest.ViralNotification;

internal static class ViralNotificationUtils
{
	private const string ULSPrefix = "ViralNotificationUtils::";

	internal const string IconFileExtension = ".png";

	internal const string DelveIconName = "Delve_1.4xTiny";

	internal const string ViralEmailContentIdUrlParameter = "viralEmailContentId";

	internal const string ViralEmailTypeUrlParameter = "viralEmailType";

	internal const string ViralClickIdUrlParameter = "viralClickId";

	private const string ColorCSS = "<a style='color:#999;' href={0}>";

	private const string AnchorTag = "</a>";

	private const string RedirectPath = "{0}/{1}/email.ashx?url={2}&id={3}&sourceType={4}";

	private const string LearnMoreDelveLink = "http://go.microsoft.com/fwlink/p/?LinkId=398523";

	private const string UnsubscribePath = "{0}/{1}/unsubscribe.aspx?id={2}&sourceType={3}";

	private static readonly Random random = new Random();

	internal static readonly Guid OpenDelveClickId = new Guid("4a3f503d-0c8f-4b0b-ae04-42b9f6fb029e");

	internal static readonly Guid YourDelvePageClickId = new Guid("95b97d47-1c6e-42c8-8ad4-c393c3c9f099");

	internal static readonly Guid LearnMoreDelveClickId = new Guid("760549c9-1c3b-4e3a-b174-f545894148cd");

	private static Dictionary<Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralEmailType, Microsoft.Office.Server.Search.EmailDigest.Common.EmailXsltBase> ViralEmailTypeStore = new Dictionary<Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralEmailType, Microsoft.Office.Server.Search.EmailDigest.Common.EmailXsltBase>
	{
		{
			Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralEmailType.TypeA,
			new Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationXsltTypeA()
		},
		{
			Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralEmailType.TypeB,
			new Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationXsltTypeA()
		},
		{
			Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralEmailType.TypeC,
			new Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationXsltTypeA()
		}
	};

	internal static Microsoft.Office.Server.Search.EmailDigest.Common.DelveIcon GetDelveIcon()
	{
		return Microsoft.Office.Server.Search.EmailDigest.Common.CommonUtils.GetDelveIcon("Delve_1.4xTiny", ".png");
	}

	internal static Dictionary<string, string> CommonStrings()
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary.Add("ViralNotificationSubject", "You Have Been Delved !");
		dictionary.Add("WeeklyActivity", "{0} of your colleagues visited you on Delve recently because they are interested in your work.");
		dictionary.Add("DelveIntro", "Why don't you check out Delve to see how it can make you more productive.");
		dictionary.Add("SeeDelve", "Go to Delve");
		dictionary.Add("Unsubscribe", "We hope you found this message useful. You're receiving this email because you have a work or school account in Office 365. If you prefer not to receive emails like this, {0}click here to unsubscribe.{1}");
		dictionary.Add("LearnMore", "And don't worry, your colleagues can only see what they already have access to {0}Learn more about Delve.{1}");
		dictionary.Add("Microsoft", "Microsoft");
		return dictionary;
	}

	internal static void WriteSlapiLog(SPSimpleUsageEvent spSimpleUsageEvent)
	{
		Microsoft.Office.Server.Search.EmailDigest.Common.CommonUtils.WriteSlapiLog(spSimpleUsageEvent);
	}

	internal static Guid GetGuidFromStringId(string requestId)
	{
		return Microsoft.Office.Server.Search.EmailDigest.Common.CommonUtils.GetGuidFromStringId(requestId);
	}

	internal static string GetRedirectUrl(string delveUserPath, string url, Guid contentId, Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralEmailType viralEmailType)
	{
		try
		{
			return string.Format(CultureInfo.InvariantCulture, "{0}/{1}/email.ashx?url={2}&id={3}&sourceType={4}", new Uri(delveUserPath).GetLeftPart(UriPartial.Authority), Microsoft.Office.Server.Search.EmailDigest.Common.CommonUtils.layoutFolder, url, contentId, "ViralNotification");
		}
		catch (ArgumentNullException ex)
		{
			ULS.SendTraceTag(7644309u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "ViralNotificationUtils::Delve url is empty. {0}", ex);
			return string.Empty;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(7644310u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "ViralNotificationUtils::Delve url could not be processed. {0}", ex2);
			return string.Empty;
		}
	}

	internal static string GetUnsubscribeLink(string delveUserPath, Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent viralNotificationContent)
	{
		try
		{
			return string.Format(CultureInfo.InvariantCulture, "{0}/{1}/unsubscribe.aspx?id={2}&sourceType={3}", new Uri(delveUserPath).GetLeftPart(UriPartial.Authority), Microsoft.Office.Server.Search.EmailDigest.Common.CommonUtils.layoutFolder, viralNotificationContent.Id, "ViralNotification");
		}
		catch (ArgumentNullException ex)
		{
			ULS.SendTraceTag(7644311u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "ViralNotificationUtils::Delve unsubscribe url is empty. {0}", ex);
			return string.Empty;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(7644312u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "ViralNotificationUtils::Delve unsubscribe url could not be processed. {0}", ex2);
			return string.Empty;
		}
	}

	internal static void GetRandomEmailType(Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent viralNotificationContent)
	{
		int index = random.Next(ViralEmailTypeStore.Count - 1);
		KeyValuePair<Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralEmailType, Microsoft.Office.Server.Search.EmailDigest.Common.EmailXsltBase> keyValuePair = ViralEmailTypeStore.ElementAt(index);
		viralNotificationContent.ViralEmailType = keyValuePair.Key;
		viralNotificationContent.ViralEmailXslt = keyValuePair.Value;
	}

	internal static string GetDelveProfileRedirectUrl(string delveUserPath, Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent viralNotificationContent)
	{
		return GetRedirectUrl(delveUserPath, delveUserPath, viralNotificationContent.Id, viralNotificationContent.ViralEmailType);
	}

	internal static string GetLearnMoreDelveRedirectUrl(string delveUserPath, Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent viralNotificationContent)
	{
		return GetRedirectUrl(delveUserPath, "http://go.microsoft.com/fwlink/p/?LinkId=398523", viralNotificationContent.Id, viralNotificationContent.ViralEmailType);
	}

	internal static void SetViralEmailText(Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent content, ViralNotificationRecipient viralNotificationRecipient)
	{
		content.EmailHeaderText = CommonStrings()["WeeklyActivity"].Replace("{0}", Convert.ToString(viralNotificationRecipient.ViewedCount));
		content.ViralUnsubscribeText = content.UnsubscribeText;
		content.ViralIntroText = CommonStrings()["DelveIntro"];
		content.ViralSeeDelveText = CommonStrings()["SeeDelve"];
		content.ViralDelveIcon = content.DelveIcon;
		content.ViralLinkToDelve = content.LinkToDelve;
		content.ViralMicrosoftText = CommonStrings()["Microsoft"];
		content.ViralServiceName = content.ServiceName;
		try
		{
			content.ViralLearnMoreText = CommonStrings()["LearnMore"].Replace("{0}", string.Format(CultureInfo.InvariantCulture, "<a style='color:#999;' href={0}>", new object[1] { content.LinkToLearnMoreDelve })).Replace("{1}", "</a>");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7644313u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ViralNotificationUtils::Failed to extract LearnMore Text {0}", ex);
		}
	}
}
