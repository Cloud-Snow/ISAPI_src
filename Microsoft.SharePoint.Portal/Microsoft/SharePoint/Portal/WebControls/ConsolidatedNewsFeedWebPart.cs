using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class ConsolidatedNewsFeedWebPart : NewsFeedWebPartBase
{
	protected override void OnPreRender(object sender, EventArgs e)
	{
		base.ShowUserPicture = true;
		using (new SPMonitoredScope("ConsolidatedNewsFeedWebPart.OnPreRender"))
		{
			m_EventsCollection = base.ActivityManager.GetActivitiesForMe(MaxItemsToDisplay);
			OnPreRender(e);
		}
	}

	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		bool fEmpty = m_EventsCollection == null || m_EventsCollection.Count <= 0;
		RenderManagementLinks(writer, fEmpty);
		base.RenderWebPart(writer);
	}

	public void CreateO14WebPart(HtmlTextWriter writer)
	{
		base.ShowUserPicture = true;
		using (new SPMonitoredScope("ConsolidatedNewsFeedWebPart.CreateO14WebPart"))
		{
			m_EventsCollection = base.ActivityManager.GetActivitiesForMe(MaxItemsToDisplay);
		}
		bool fEmpty = m_EventsCollection == null || m_EventsCollection.Count <= 0;
		RenderManagementLinks(writer, fEmpty);
	}

	private static void RenderManagementLinks(HtmlTextWriter writer, bool fEmpty)
	{
		string valueToEncode = StringResourceManager.GetString(LocStringId.NewsFeed_EmptyFeedHeader_Text);
		string valueToEncode2 = StringResourceManager.GetString(LocStringId.NewsFeed_EmptyFeed_Text);
		string valueToEncode3 = StringResourceManager.GetString(LocStringId.NewsFeed_AddColleagues_Text);
		string text = StringResourceManager.GetString(LocStringId.AddColleague_Explain_Text);
		string valueToEncode4 = StringResourceManager.GetString(LocStringId.NewsFeed_AddInterests_Text);
		string text2 = StringResourceManager.GetString(LocStringId.NewsFeed_Interests_DescriptionText);
		string valueToEncode5 = StringResourceManager.GetString(LocStringId.NewsFeed_ManageFeed_Text);
		string text3 = StringResourceManager.GetString(LocStringId.NewsFeed_ManageFeed_DescriptionText);
		if (fEmpty)
		{
			writer.Write("<div class=\"ms-newsfeedheader\">");
			writer.Write(SPHttpUtility.HtmlEncode(valueToEncode));
			writer.Write("</div><div class=\"ms-newsfeedheader2\">");
			writer.Write(SPHttpUtility.HtmlEncode(valueToEncode2));
			writer.Write("</div>");
		}
		writer.Write("<div class=\"ms-newsfeedlinksection\">");
		writer.Write("<div>");
		writer.Write("<div class=\"ms-newsfeedlink\"><a title=\"" + HttpEncodingUtility.HtmlAttributeEncode(text) + "\" href=\"");
		writer.Write(SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(UserProfileGlobal.GetMySitePortalLayoutsUrl(ProfileLoader.GetProfileLoader().GetUserProfile(), "MyContactLinks.aspx"))));
		writer.Write("\">" + SPHttpUtility.HtmlEncode(valueToEncode3) + "</a></div>");
		if (fEmpty)
		{
			writer.Write("<div class=\"ms-newsfeedlinkdesc\">" + SPHttpUtility.HtmlEncode(text) + "</div>");
		}
		writer.Write("</div>");
		string editProfileUrl = UserProfileGlobal.GetEditProfileUrl(SPServiceContext.Current, null, "Preferences");
		writer.Write("<div>");
		writer.Write("<div class=\"ms-newsfeedlink\"><a title=\"" + HttpEncodingUtility.HtmlAttributeEncode(text2) + "\" href=\"");
		writer.Write(SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(editProfileUrl)));
		writer.Write("\">" + SPHttpUtility.HtmlEncode(valueToEncode4) + "</a></div>");
		if (fEmpty)
		{
			writer.Write("<div class=\"ms-newsfeedlinkdesc\">" + SPHttpUtility.HtmlEncode(text2) + "</div>");
		}
		writer.Write("</div>");
		writer.Write("<div>");
		writer.Write("<div class=\"ms-newsfeedlink\"><a title=\"" + HttpEncodingUtility.HtmlAttributeEncode(text3) + "\" href=\"");
		writer.Write(SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(editProfileUrl)));
		writer.Write("\">" + SPHttpUtility.HtmlEncode(valueToEncode5) + "</a></div>");
		if (fEmpty)
		{
			writer.Write("<div class=\"ms-newsfeedlinkdesc\">" + SPHttpUtility.HtmlEncode(text3) + "</div>");
		}
		writer.Write("</div>");
		writer.Write("</div>");
	}

	public ConsolidatedNewsFeedWebPart()
	{
	}
}
