using System;
using System.Net;
using System.Security.Permissions;
using System.Threading.Tasks;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.EmailDigest;
using Microsoft.Office.Server.Search.EmailDigest.Common;
using Microsoft.Office.Server.Search.EmailDigest.ViralNotification;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class Unsubscribe : LayoutsPageBase
{
	protected Label UserOptOutResult;

	private HttpContext context;

	private string sourceType;

	private bool optOutToggleValue;

	private string requestId;

	private UserProfile userProfile;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		context = HttpContext.Current;
		requestId = GetParameterValue<string>(context, "id");
		sourceType = GetParameterValue<string>(context, "sourceType");
		userProfile = ProfileLoader.GetProfileLoader(SPServiceContext.Current).GetUserProfile();
		optOutToggleValue = true;
		if (Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.IsEmailDigestOptOutForceEnabled())
		{
			if (GetParameterValue<bool>(context, "force"))
			{
				optOutToggleValue = GetParameterValue<bool>(context, "optout");
				ULS.SendTraceTag(7352778u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Unsubscribe request '{0}' with force, optout='{1}'", requestId, optOutToggleValue);
			}
			else
			{
				ULS.SendTraceTag(7352779u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Unsubscribe request '{0}'", requestId);
			}
		}
		switch (sourceType)
		{
		case "EmailDigest":
			ProcessEmailDigestUnsubscribeRequest();
			break;
		case "ViralNotification":
			ProcessViralNotificationUnsubscribeRequest();
			break;
		default:
			ProcessEmailDigestUnsubscribeRequest();
			break;
		}
	}

	private void ProcessViralNotificationUnsubscribeRequest()
	{
		try
		{
			UnsubscribeFromEmail(new ViralNotificationDelveApiConnector(context, userProfile), "Unsubscribed", "We could not unsubscribe you. Please try again later.");
		}
		catch (Exception ex)
		{
			ShowAndLogFailure(ex, "We could not unsubscribe you. Please try again later.");
		}
	}

	private void ProcessEmailDigestUnsubscribeRequest()
	{
		try
		{
			UnsubscribeFromEmail(new Microsoft.Office.Server.Search.EmailDigest.EmailDigestDelveApiConnector(context, userProfile), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EmailDigestUserOptOutTextSuccess), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EmailDigestUserOptOutTextFailure));
		}
		catch (Exception ex)
		{
			ShowAndLogFailure(ex, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EmailDigestUserOptOutTextFailure));
		}
	}

	private void ShowAndLogFailure(Exception ex, string failureMessage)
	{
		UserOptOutResult.Text = HttpUtility.HtmlEncode(failureMessage);
		ULS.SendTraceTag(7352782u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Failed to get the user profile for request '{0}'. Exception: '{1}'", requestId, ex);
	}

	private void UnsubscribeFromEmail(DelveApiConnectorBase delveApiConnector, string successString, string failureString)
	{
		Task<bool> task = delveApiConnector.ExecuteUnsubscribePostAsync(optOutToggleValue);
		task.Wait();
		UserOptOutResult.Text = HttpUtility.HtmlEncode((task.IsCompleted && task.Result) ? successString : failureString);
		ULS.SendTraceTag(7352781u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Unsubscribe was successful: '{0}'", task.IsCompleted && task.Result);
	}

	private static T GetParameterValue<T>(HttpContext context, string name)
	{
		try
		{
			return SPRequestParameterUtility.GetValue<T>(context.Request, name);
		}
		catch (Exception)
		{
			Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.SendSpecificHttpStatusCode(context, HttpStatusCode.BadRequest);
			throw;
		}
	}
}
