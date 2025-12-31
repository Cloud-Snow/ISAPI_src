using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy.OM.CodeBehind;

/// <summary>Reserved for internal use.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class ContentTypeSyndicationHubsPage : LayoutsPageBase
{
	protected CheckBox checkboxRefresh;

	protected string logListUrl;

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		SPFeature sPFeature = SPContext.Current.Site.Features[FeatureIds.Taxonomy];
		if (sPFeature == null)
		{
			throw new InvalidOperationException(Resources.GetString("ErrorFeatureNotActivated"));
		}
		logListUrl = SPUtility.GetServerRelativeUrlFromPrefixedUrl("~sitecollection/Lists/ContentTypeSyncLog");
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			checkboxRefresh.Checked = false;
		}
		checkboxRefresh.Focus();
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void OKButton_Click(object sender, EventArgs e)
	{
		SPUtility.ValidateFormDigest();
		if (checkboxRefresh.Checked)
		{
			Subscriber.RemoveAllTimeStamps(SPContext.Current.Site);
		}
		SPUtility.Redirect(SPContext.Current.Site.Url + "/" + SPUtility.ContextLayoutsFolder + "/settings.aspx", SPRedirectFlags.Default, HttpContext.Current);
	}

	/// <summary>Reserved for internal use.</summary>
	public static string RenderHubs()
	{
		StringBuilder stringBuilder = new StringBuilder();
		TaxonomySession taxonomySession = new TaxonomySession(SPContext.Current.Site);
		Dictionary<Guid, List<SPContentType>> dictionary = new Dictionary<Guid, List<SPContentType>>();
		foreach (SPContentType contentType in SPContext.Current.Site.RootWeb.ContentTypes)
		{
			SubscriberUtility.GetSharedInfo(contentType, out var termStoreId, out var _);
			if (termStoreId != Guid.Empty)
			{
				List<SPContentType> value = null;
				if (!dictionary.TryGetValue(termStoreId, out value))
				{
					value = (dictionary[termStoreId] = new List<SPContentType>());
				}
				value.Add(contentType);
			}
		}
		bool flag = true;
		foreach (TermStore termStore in taxonomySession.TermStores)
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append("<br/><br/><br/>");
			}
			stringBuilder.Append("<TABLE border=\"0\" cellpadding=\"1\" cellspacing=\"0\" width=\"100%\" class=\"ms-authoringcontrols\">");
			SPWeb rootWeb = SPContext.Current.Site.RootWeb;
			stringBuilder.Append("<TR><TD colspan=\"2\" style=\"white-space: nowrap\"><B>");
			stringBuilder.Append(termStore.Name);
			stringBuilder.Append("</B></TD></TR>");
			Uri contentTypePublishingHub = termStore.ContentTypePublishingHub;
			if (contentTypePublishingHub != null)
			{
				string text = contentTypePublishingHub.AbsoluteUri;
				string text2 = contentTypePublishingHub.ToString();
				if (!text2.EndsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					text += "/";
					text2 += "/";
				}
				Uri uri = new Uri(rootWeb.Url);
				string text3 = uri.AbsoluteUri;
				if (!text3.EndsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					text3 += "/";
				}
				string value2 = text2 + CommonUtilities.RelativeLayoutsVersionUrl + "mngctype.aspx";
				stringBuilder.Append("<tr><td colspan=\"2\" style=\"white-space: nowrap\"><a href=\"");
				stringBuilder.Append(text + CommonUtilities.RelativeLayoutsVersionUrl + "mngctype.aspx");
				stringBuilder.Append("\">");
				stringBuilder.Append(value2);
				stringBuilder.Append("</a>");
				stringBuilder.Append("</td></tr>");
				stringBuilder.Append("<tr><td colspan=\"2\">");
				stringBuilder.Append(GetBlankImageHtml(1, 11, text3));
				stringBuilder.Append("</td></tr>");
				stringBuilder.Append("<tr><td>");
				stringBuilder.Append(GetBlankImageHtml(22, 1, text3));
				stringBuilder.Append("</td><td>");
				stringBuilder.Append("<table border=\"0\" cellpadding=\"1\" cellspacing=\"0\" width=\"100%\" class=\"ms-authoringcontrols\">");
				stringBuilder.Append("<tr><td style=\"white-space: nowrap\"><b>");
				stringBuilder.Append(Resources.GetString("SubscribedContentTypeHeader"));
				stringBuilder.Append("</b></td><td>");
				stringBuilder.Append(GetBlankImageHtml(22, 1, text3));
				stringBuilder.Append("</td><td style=\"white-space: nowrap\"><b>");
				stringBuilder.Append(Resources.GetString("ContentTypeGroupHeader"));
				stringBuilder.Append("</b></td></tr>");
				List<SPContentType> value3 = null;
				if (!dictionary.TryGetValue(termStore.Id, out value3) || value3.Count == 0)
				{
					stringBuilder.Append("<tr><td colspan=\"3\" class=\"ms-alternating\">");
					stringBuilder.Append(Resources.GetString("SubscribedNoContentTypes"));
					stringBuilder.Append("</td></tr>");
				}
				else
				{
					bool flag2 = true;
					foreach (SPContentType item in value3)
					{
						if (flag2)
						{
							stringBuilder.Append("<tr class=\"ms-alternating\">");
						}
						else
						{
							stringBuilder.Append("<tr>");
						}
						flag2 = !flag2;
						stringBuilder.Append("<td style=\"white-space: nowrap\"><a href=\"");
						stringBuilder.Append(text3 + CommonUtilities.RelativeLayoutsVersionUrl + "ManageContentType.aspx?ctype=" + item.Id.ToString());
						stringBuilder.Append("\">");
						stringBuilder.Append(item.Name);
						stringBuilder.Append("</a></td><td>&nbsp;</td><td style=\"white-space: nowrap\">");
						stringBuilder.Append(item.Group);
						stringBuilder.Append("</td></tr>");
					}
				}
				stringBuilder.Append("</table></td></tr>");
			}
			else
			{
				stringBuilder.Append("<tr><td>");
				stringBuilder.Append(Resources.GetString("SubscribedNoHubDefined"));
				stringBuilder.Append("</td></tr>");
			}
			stringBuilder.Append("</TABLE>");
		}
		return stringBuilder.ToString();
	}

	private static string GetBlankImageHtml(int width, int height, string rootWebUrl)
	{
		return string.Format(CultureInfo.InvariantCulture, "<img alt=\"\" height=\"{0}\" width=\"{1}\" src=\"{2}\"/>", new object[3]
		{
			height,
			width,
			rootWebUrl + CommonUtilities.RelativeLayoutsVersionUrl + "images/blank.gif"
		});
	}

	/// <summary>Reserved for internal use.</summary>
	public ContentTypeSyndicationHubsPage()
	{
	}
}
