using System;
using System.Collections;
using System.Globalization;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

internal static class SPSharingUtility
{
	internal static class QueryStringKeys
	{
		internal const string Group = "Group";

		internal const string RecycleBinLeftNav = "ql";

		internal const string TabToShow = "tts";

		internal const string ForSharing = "forSharing";
	}

	internal static class Pages
	{
		internal const string User = "user.aspx";

		internal const string RecycleBin = "RecycleBin.aspx";

		internal const string AdminRecycleBin = "AdminRecycleBin.aspx";

		internal const string MyPermissions = "MyPermissions.aspx";

		internal const string People = "people.aspx";
	}

	internal static class Commands
	{
		internal const string DisableLink = "DISABLELINK";

		internal const string CreateLink = "CREATELINK";
	}

	private const uint DefaultQueryStringMaxLength = 2048u;

	internal static bool FValidString(string strIn)
	{
		return FValidString(strIn, 2048u);
	}

	internal static bool FValidString(string strIn, uint nMaxLength)
	{
		if (!string.IsNullOrEmpty(strIn))
		{
			return strIn.Length <= nMaxLength;
		}
		return false;
	}

	internal static bool IsStopSharingFlightEnabled()
	{
		return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.StopSharing);
	}

	internal static ArrayList GetPickerEntities(PickerSettings ps, string peoplePickerInput)
	{
		ClientPeoplePicker clientPeoplePicker = new ClientPeoplePicker();
		clientPeoplePicker.AllowEmailAddresses = ps.AllowEmailAddresses;
		clientPeoplePicker.PrincipalSource = ps.PrincipalSource;
		clientPeoplePicker.PrincipalAccountType = ps.PrincipalAccountType;
		clientPeoplePicker.WebApplicationID = SPContext.Current.Site.WebApplication.Id;
		clientPeoplePicker.LoadPostDataFromJSON(peoplePickerInput);
		return clientPeoplePicker.ResolvedEntities;
	}

	internal static bool IsCrossSiteRequest(SPWeb web1, SPWeb web2)
	{
		if (web1 == null)
		{
			throw new ArgumentNullException("web1");
		}
		if (web2 == null)
		{
			throw new ArgumentNullException("web2");
		}
		ULS.SendTraceTag(7115274u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "IsCrossSiteRequest: Validating web compatibility for {0} and {1}", web1.Url, web2.Url);
		if (web1.ID != web2.ID)
		{
			return true;
		}
		return !SPSite.ValidateDomainCompatibility(web1.Site, web2.Site);
	}

	internal static string GetResourceString(string strId, params object[] values)
	{
		string format = HttpContext.GetGlobalResourceObject("wss", strId, CultureInfo.CurrentUICulture) as string;
		return SPUtility.SubstituteArgumentValues(format, values);
	}

	internal static string GetVersionedResourceString15(string strId, params object[] values)
	{
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			strId += "_15";
		}
		return GetResourceString(strId, values);
	}

	internal static void RegisterSharingLockdownScript(Page page, SPWeb web, HtmlGenericControl container)
	{
		if (container != null && web != null)
		{
			string format = "setTimeout(function() {{ RenderLockdownModeInContainer(\"{0}\", \"{1}\", {2}); }}, 0);";
			string output = "AclInv - Cannot share folders while limited access lockdown is enabled on this site (Template: {0}). Rendering the lockdown mode dialog instead.";
			if (web.WebTemplate == "SPSPERS")
			{
				ULS.SendTraceTag(7115275u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, output, web.WebTemplate);
			}
			else
			{
				ULS.SendTraceTag(7115276u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, output, web.WebTemplate);
			}
			container.Controls.Clear();
			ScriptLink.RegisterScriptAfterUI(page, "sharing.js", localizable: false, defer: false);
			SPPageContentManager.RegisterStartupScript(page, typeof(SPSharingUtility), "RenderLockdownModeInContainer", string.Format(CultureInfo.InvariantCulture, format, new object[3]
			{
				container.ClientID,
				web.Url,
				web.CurrentUser.IsSiteAdmin ? "true" : "false"
			}));
		}
	}
}
