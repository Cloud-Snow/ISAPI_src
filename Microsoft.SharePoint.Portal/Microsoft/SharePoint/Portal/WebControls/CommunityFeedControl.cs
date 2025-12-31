using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CommunityFeedControl : Control
{
	private static readonly Dictionary<Guid, Guid> webToDiscussionListId = new Dictionary<Guid, Guid>();

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		Page.PreRenderComplete += PagePreRenderComplete;
	}

	private void PagePreRenderComplete(object sender, EventArgs e)
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current == null || !current.CommandUIVisible || !current.IsTabAvailable("Ribbon.EditingTools.CPEditTab"))
		{
			return;
		}
		using (new SPMonitoredScope("CommunityFeedControl.PagePreRenderComplete"))
		{
			SPContext current2 = SPContext.Current;
			if (!webToDiscussionListId.TryGetValue(current2.Web.ID, out var value))
			{
				value = FunctionalityEnablers.GetCommunityList(current2.Web, FunctionalityEnablers.CommunityListType.DiscussionsList)?.ID ?? Guid.Empty;
				webToDiscussionListId[current2.Web.ID] = value;
			}
			UserProfile userProfile = CommonFeedNotificationUtils.GetUserProfile(current2.Web, current2.Web.CurrentUser);
			bool flag = userProfile != null && userProfile.FeedPrivacyActivity.HasFlag(ActivitiesPrivacyOptions.DiscussionPost);
			CssRegistration.Register(CommunitiesConstants.CommunitiesCssFile);
			ScriptLink.RegisterOnDemand(this, Page, "sp.ui.communityfeed.js", localizable: false);
			string script = "SP.SOD.executeFunc('sp.ui.communityfeed.js', 'SP.UI.CommunityFeed', function(){});var communityDiscussionBoardId = '" + value.ToString("N", CultureInfo.InvariantCulture) + "';var communityDiscussionPostAllowed = " + (flag ? "true" : "false") + ";var communityDiscussionMaxMentions = " + MicroBlogLimits.MaxMentionsPerReply + ";var communityDiscussionMaxTags = " + MicroBlogLimits.MaxTagsPerPost + ";";
			SPPageContentManager.RegisterStartupScript(this, GetType(), "LoadCommunityFeedScripts", script);
			FeedWebPartBase.RegisterTagSuggestionScripts(Page);
		}
	}
}
