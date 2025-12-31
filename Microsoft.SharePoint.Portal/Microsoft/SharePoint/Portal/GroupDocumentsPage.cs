using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

public class GroupDocumentsPage : UnsecuredLayoutsPageBase
{
	protected override void OnLoad(EventArgs e)
	{
		SPReliabilityMonitorBase.WriteStartTag(6436562u, "GroupDocumentsPage - Start");
		base.OnLoad(e);
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU25))
		{
			string text = SPRequestParameterUtility.TryGetValue<string>(Page.Request, "GroupId");
			if (text != null)
			{
				string absoluteGroupStatusDocumentsUrl = GroupsUtility.GetAbsoluteGroupStatusDocumentsUrl(text);
				SPReliabilityMonitorBase.WriteSuccessTag(8762325u, "GroupDocumentsPage - Success, redirecting to groupstatus page");
				SPUtility.Redirect(absoluteGroupStatusDocumentsUrl, SPRedirectFlags.Static, Context);
				return;
			}
			ULS.SendTraceTag(8762326u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupDocuments in OneDrive - missing group id in query string.");
			SPReliabilityMonitorBase.WriteFailureTag(8762327u, "GroupDocuments in OneDrive - missing group id in query string.");
			throw new SPException(SPUtility.GetLocalizedString("$Resources:spscore,UnifiedGroups_ErrorNotGroup;", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		if (SPAlternateUrl.ContextUri == null)
		{
			ULS.SendTraceTag(7201242u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupDocumentsPage - ContextUrl is null");
			SPReliabilityMonitorBase.WriteFailureTag(6436563u, "GroupDocumentsPage - ContextUrl is null");
		}
		if (userProfile == null)
		{
			ULS.SendTraceTag(7201243u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "Current User Profile is null");
			SPReliabilityMonitorBase.WriteFailureTag(7201244u, "GroupDocumentsPage - Current User Profile is null");
		}
		else if (!string.IsNullOrEmpty(userProfile.UrlToCreatePersonalSite) && !GroupsUtility.IsMySiteHostUrl(userProfile.UrlToCreatePersonalSite) && !userProfile.UrlToCreatePersonalSite.ToUpperInvariant().Contains(SPContext.Current.Site.Url.ToUpperInvariant()))
		{
			string groupDocViewUrl = GroupsUtility.GetGroupDocViewUrl(userProfile, SPAlternateUrl.ContextUri.Query);
			ULS.SendTraceTag(6436564u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "The request for group doc is not in user's personal site, context url:{0}; personal url:{1}; constructed redirect url:{2}", SPAlternateUrl.ContextUri.AbsolutePath, userProfile.PersonalUrl.AbsolutePath, groupDocViewUrl);
			SPReliabilityMonitorBase.WriteSuccessTag(6436565u, "GroupDocViewPage - Redirect to viewer's personal site");
			SPUtility.Redirect(groupDocViewUrl, SPRedirectFlags.Static, Context);
		}
		SPReliabilityMonitorBase.WriteSuccessTag(6436560u, "GroupDocumentsPage - Success");
	}
}
