using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class PublishedNewsFeedWebPart : NewsFeedWebPartBase
{
	private const int maxItemsDefaultValue = 10;

	private int m_maxItemsToDisplay = 10;

	private UserProfile m_pageProfile;

	[DefaultValue(10)]
	[Resources("QueryResults_MaxItem_PropertyName", "Webpart__Custome_Property_Text", "QueryResults_MaxItem_PropertyDescription")]
	[WebPartStorage(Storage.Shared)]
	public override int MaxItemsToDisplay
	{
		get
		{
			return m_maxItemsToDisplay;
		}
		set
		{
			if (value < 0)
			{
				m_maxItemsToDisplay = 0;
			}
			else if (value > 100)
			{
				m_maxItemsToDisplay = 100;
			}
			else
			{
				m_maxItemsToDisplay = value;
			}
		}
	}

	protected override void OnPreRender(object sender, EventArgs e)
	{
		base.ShowUserPicture = false;
		m_pageProfile = ProfilePropertyLoader.GetPageProfile(Page);
		using (new SPMonitoredScope("PublishedNewsFeedWebPart.OnPreRender"))
		{
			if (m_pageProfile != null)
			{
				if (m_pageProfile.IsSelf)
				{
					Privacy effectivePrivacy = AsSeenBy.GetEffectivePrivacy(Page);
					m_EventsCollection = base.ActivityManager.GetActivitiesByMe(effectivePrivacy, MaxItemsToDisplay);
				}
				else
				{
					m_EventsCollection = base.ActivityManager.GetActivitiesByUser(m_pageProfile, MaxItemsToDisplay);
				}
			}
			OnPreRender(e);
		}
	}

	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (m_EventsCollection == null || m_EventsCollection.Count <= 0)
		{
			string format = StringResourceManager.GetString(LocStringId.RecentActivities_NoResults_Text);
			format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { (string)m_pageProfile["PreferredName"].Value });
			writer.Write("<div style=\"padding: 5px 0px\">" + SPHttpUtility.HtmlEncode(format) + "</div>");
		}
		else
		{
			base.RenderWebPart(writer);
		}
	}

	public PublishedNewsFeedWebPart()
	{
	}
}
