using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class ContentFollowingWebEventReceiver : SPWebEventReceiver
{
	public override void WebProvisioned(SPWebEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		ULS.SendTraceTag(1954179u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Verbose, "ContentFollowingWebEventReceiver::WebProvisioned invoked for site {0}", properties.FullUrl);
		using (new SPMonitoredScope("ContentFollowingEventReceiver WebProvisioned handler"))
		{
			base.WebProvisioned(properties);
			SPServiceContext context = SPServiceContext.GetContext(properties.Web.Site);
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(context);
			UserProfile userProfile = profileLoader.GetUserProfile();
			FollowedContent followedContent = new FollowedContent(userProfile, context, properties.OriginatingUserToken);
			followedContent.Follow(new Uri(properties.FullUrl), null);
			ULS.SendTraceTag(1954180u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Verbose, "ContentFollowingWebEventReceiver::WebProvisioned executed successfully for site {0}", properties.FullUrl);
		}
	}
}
