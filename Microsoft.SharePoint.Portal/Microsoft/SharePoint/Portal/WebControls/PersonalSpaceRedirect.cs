using System;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PersonalSpaceRedirect : SPControl, IDesignTimeHtmlProvider
{
	public PersonalSpaceRedirect()
	{
		base.Load += LoadControl;
	}

	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		return "<span class='ms-descriptiontext'>" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(StringResourceManager.GetString(LocStringId.UserProfile_PersonalSpaceRedirect_Text)) + "</span>";
	}

	protected void LoadControl(object sender, EventArgs a)
	{
		try
		{
			bool flag = false;
			SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
			flag = userProfile.ID.ToString().Equals(contextWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID"], StringComparison.OrdinalIgnoreCase);
			if (!flag && contextWeb.CurrentUser.IsSiteAdmin)
			{
				SPUser owner = contextSite.Owner;
				SPUser secondaryContact = contextSite.SecondaryContact;
				if (false || (owner != null && (string.Equals(owner.LoginName, (string)userProfile["AccountName"].Value, StringComparison.OrdinalIgnoreCase) || string.Equals(owner.Sid, (string)userProfile["SID"].Value, StringComparison.OrdinalIgnoreCase))) || (secondaryContact != null && (string.Equals(secondaryContact.LoginName, (string)userProfile["AccountName"].Value, StringComparison.OrdinalIgnoreCase) || string.Equals(secondaryContact.Sid, (string)userProfile["SID"].Value, StringComparison.OrdinalIgnoreCase))))
				{
					string value = (string)userProfile["PersonalSpace"].Value;
					if (!string.IsNullOrEmpty(value) && PersonalSpaceGlobal.EnsureTrailingSlash(contextWeb.Url).EndsWith(value, StringComparison.OrdinalIgnoreCase))
					{
						flag = true;
						ULS.SendTraceTag(929593910u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "My Site redirection: site for {0} did not have a matching UserGuid web property, repairing.", owner.LoginName);
						bool allowUnsafeUpdates = contextWeb.AllowUnsafeUpdates;
						try
						{
							contextWeb.AllowUnsafeUpdates = true;
							contextWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID"] = userProfile.ID.ToString();
							contextWeb.Properties.Update();
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(929593911u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Medium, "My Site: PersonalSpaceRedirect: Failed to update User ID of web for site ownership verification: {0}.", ex);
						}
						finally
						{
							contextWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
						}
					}
					else
					{
						RedirectToSiteContentsPage(contextWeb);
					}
				}
			}
			bool flag2 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "Public") == "0";
			if (!flag || (!string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "PortalUrl")) && !flag2))
			{
				bool flag3 = false;
				HttpContext current = HttpContext.Current;
				if (current != null)
				{
					string text = current.Request.Headers["x-nomysitepublicredirect"];
					if (text != null && (text[0] == 'T' || text[0] == 't'))
					{
						flag3 = true;
					}
				}
				if (flag3)
				{
					SPUtility.Redirect("_layouts/blank.htm", SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
				}
				else if (userProfile.CanPersonalize)
				{
					RedirectToPublicPage(contextWeb);
				}
				else
				{
					RedirectToSiteContentsPage(contextWeb);
				}
			}
			else
			{
				RedirectToGlobalPrivatePage();
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(929593912u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Medium, "My Site: PersonalSpaceRedirect: Unknown error: {0}.", ex2);
		}
	}

	internal static string GetOwnerAccountName(SPWeb web)
	{
		string accountName = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			try
			{
				using SPSite sPSite = new SPSite(web.Site.ID);
				SPUser owner = sPSite.Owner;
				accountName = owner.LoginName;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(947206258u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Medium, "RedirectToPublicPage: Error loading web owner for public page redirection (web ID = {0}): {1}.", web.ID, ex2);
			}
		});
		if (string.IsNullOrEmpty(accountName))
		{
			string text = web.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID"];
			if (!string.IsNullOrEmpty(text))
			{
				Guid guid = new Guid(text);
				try
				{
					UserProfile userProfile = new UserProfileManager().GetUserProfile(guid);
					accountName = (string)userProfile["AccountName"].Value;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(947206259u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Medium, "RedirectToPublicPage: Error loading web owner from UserGuid for public page redirection (web ID = {0}): {1}.", web.ID, ex);
				}
			}
		}
		return accountName;
	}

	internal static void RedirectToPublicPage(SPWeb web)
	{
		string ownerAccountName = GetOwnerAccountName(web);
		if (string.IsNullOrEmpty(ownerAccountName))
		{
			ErrorUtility.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.UserProfileLoader_Error_UserNotFound_Text));
			return;
		}
		try
		{
			string userProfileURL = UserProfileGlobal.GetUserProfileURL(SPServiceContext.Current, "?accountname=", ownerAccountName);
			ULS.SendTraceTag(2188687u, ULSCat.msoulscat_mypersonalspace_cs, ULSTraceLevel.Medium, "Redirecting to public profile page, URL = '{0}', user ID = '{1}'.", userProfileURL, web.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID"]);
			PersonalSpacePublicRedirect.RedirectIfNoLoops(userProfileURL, publicPage: true, ignoreHops: true);
		}
		catch (Exception ex)
		{
			if (!(ex is ThreadAbortException))
			{
				ULS.SendTraceTag(926036324u, ULSCat.msoulscat_mypersonalspace_cs, ULSTraceLevel.Unexpected, "Error loading user profile for public page redirection, user ID = '{0}': {1}.", web.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID"], ex);
				ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.UserProfileLoader_Error_UserNotFound_Text));
			}
		}
	}

	internal static void RedirectToGlobalPrivatePage()
	{
		try
		{
			UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
			Uri remotePersonalSiteHostUrl = userProfile.RemotePersonalSiteHostUrl;
			if (remotePersonalSiteHostUrl != null)
			{
				string text = UrlUtility.EnsureTrailingSlash(remotePersonalSiteHostUrl.AbsoluteUri) + "_layouts/MySite.aspx";
				string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "MySiteRedirect");
				if (!string.IsNullOrEmpty(value))
				{
					text = UrlUtility.SafeAppendQueryStringParameter(text, "MySiteRedirect", value);
				}
				PersonalSpacePublicRedirect.RedirectIfNoLoops(text, publicPage: false, ignoreHops: false);
			}
		}
		catch (ThreadAbortException)
		{
		}
		catch (RemotePersonalSiteHostException ex2)
		{
			ULS.SendTraceTag(8439380u, ULSCat.msoulscat_mypersonalspace_cs, ULSTraceLevel.High, "Error while checking user's My Site location: {0}.", ex2);
			ErrorUtility.RedirectToStandardErrorPage(ex2.Message);
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(926036325u, ULSCat.msoulscat_mypersonalspace_cs, ULSTraceLevel.Medium, "Error while checking user's My Site location (silently ignored): {0}.", ex3);
		}
	}

	private static void RedirectToSiteContentsPage(SPWeb web)
	{
		string url = UrlUtility.EnsureTrailingSlash(web.Url) + SPUtility.GetLayoutsFolder(web) + "/viewlsts.aspx";
		SPUtility.Redirect(url, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	protected override void Render(HtmlTextWriter output)
	{
	}
}
