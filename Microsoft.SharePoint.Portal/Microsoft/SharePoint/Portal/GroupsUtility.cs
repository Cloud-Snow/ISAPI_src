using System;
using System.Globalization;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

internal sealed class GroupsUtility
{
	private GroupsUtility()
	{
	}

	internal static bool IsMySiteHostUrl(string url)
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU25))
		{
			return false;
		}
		return url.EndsWith("MySite.aspx", StringComparison.OrdinalIgnoreCase);
	}

	internal static string GetGroupDocViewUrl(UserProfile currentUser, string query)
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU25))
		{
			return "";
		}
		string additionalNodes = SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "GroupDocuments.aspx");
		string text = SPUrlUtility.CombineUrl(currentUser.PersonalUrl.AbsolutePath, additionalNodes);
		return text + query;
	}

	internal static string GetAbsoluteGroupStatusDocumentsUrl(string groupId)
	{
		string strUrl = UrlUtility.EnsureTrailingSlash(SPContext.Current.Web.ServerRelativeUrl) + SPUtility.ContextLayoutsFolder + "/GroupStatus.aspx";
		strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "Id", groupId);
		return UrlUtility.SafeAppendQueryStringParameter(strUrl, "Target", "DOCUMENTS");
	}

	internal static string GetGroupDocumentsFullUrl()
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GroupAppRouter))
		{
			return GetGroupAppUrl(SPContext.Current.Web, GroupConstants.GroupAppRoute.Files);
		}
		string text = SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "GroupsDocuments.aspx");
		if (SPAlternateUrl.ContextUri.Query != null && !string.IsNullOrEmpty(SPAlternateUrl.ContextUri.Query))
		{
			text = SPUrlUtility.CombineUrl(text, SPAlternateUrl.ContextUri.Query);
		}
		return SPUrlUtility.CombineUrl(SPContext.Current.Web.Url, text);
	}

	internal static SPList GetGroupDocumentList(SPWeb web)
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU23))
		{
			return web.DefaultDocumentLibrary();
		}
		return web.Lists["documents"];
	}

	internal static string GetUserSettingsUrl(string query)
	{
		string strUrl = string.Empty;
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile(bCreateIfNotExist: true);
		if (userProfile != null && userProfile.PersonalUrl != null && !string.IsNullOrEmpty(userProfile.PersonalUrl.AbsolutePath))
		{
			strUrl = UrlUtility.EnsureTrailingSlash(userProfile.PersonalUrl.ToString());
		}
		else
		{
			ULS.SendTraceTag(7610402u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "User profile call failed while building user settings url. Falling back to non-my-site url.");
		}
		strUrl = SPUrlUtility.CombineUrl(UrlUtility.EnsureTrailingSlash(strUrl), UrlUtility.EnsureTrailingSlash(SPUtility.ContextLayoutsFolder));
		strUrl = SPUrlUtility.CombineUrl(UrlUtility.EnsureTrailingSlash(strUrl), "userDisp.aspx");
		return strUrl + query;
	}

	internal static string GetGroupAppUrl(SPWeb groupWeb, GroupConstants.GroupAppRoute route)
	{
		string strUrl = SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "Group.aspx");
		strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "GroupId", groupWeb.AllProperties["GroupId"].ToString());
		strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "AppId", route.ToString());
		return SPUrlUtility.CombineUrl(SPContext.Current.Web.Url, strUrl);
	}

	internal static XsltListViewWebPart CreateXsltListViewWebPart(SPList groupDocumentList)
	{
		SPView defaultView = groupDocumentList.DefaultView;
		XsltListViewWebPart xsltListViewWebPart = (XsltListViewWebPart)SPWebPartManager.CreateWebPartFromList(groupDocumentList);
		xsltListViewWebPart.ViewFlag = "1";
		xsltListViewWebPart.XmlDefinition = defaultView.HtmlSchemaXml;
		xsltListViewWebPart.ViewGuid = defaultView.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture);
		xsltListViewWebPart.ListDisplayName = groupDocumentList.Title;
		xsltListViewWebPart.ListUrl = SPUrlUtility.CombineUrl(groupDocumentList.ParentWeb.ServerRelativeUrl, groupDocumentList.RootFolder.Url);
		xsltListViewWebPart.ChromeType = PartChromeType.None;
		xsltListViewWebPart.DisableColumnFiltering = false;
		xsltListViewWebPart.InplaceSearchEnabled = false;
		xsltListViewWebPart.DisableViewSelectorMenu = true;
		return xsltListViewWebPart;
	}

	internal static bool IsGroupSite(SPContext currentContext)
	{
		if (currentContext != null && currentContext.Web != null)
		{
			if (!(currentContext.Web.WebTemplate == "GROUP"))
			{
				if (currentContext.Web.AllProperties != null)
				{
					return currentContext.Web.AllProperties["GroupId"] != null;
				}
				return false;
			}
			return true;
		}
		return false;
	}

	internal static bool IsCustomList(string url)
	{
		if (url.EndsWith("FldNew.aspx", StringComparison.OrdinalIgnoreCase) || url.EndsWith("FldNewEx.aspx", StringComparison.OrdinalIgnoreCase) || url.EndsWith("ListEdit.aspx", StringComparison.OrdinalIgnoreCase) || url.EndsWith("FldEditEx.aspx", StringComparison.OrdinalIgnoreCase) || url.EndsWith("FormEdt.aspx", StringComparison.OrdinalIgnoreCase) || url.EndsWith("SimpleListSettings.aspx", StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		if (SPContext.Current != null && SPContext.Current.List != null)
		{
			return SPContext.Current.List.BaseTemplate == SPListTemplateType.GenericList;
		}
		return false;
	}

	internal static bool ShouldRedirectToGroupDocuments(string url)
	{
		if (url != null && !url.EndsWith("GroupRecycleBin.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("GroupsDocuments.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("Group.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("upload.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("aclinv.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("EditForm.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("DispForm.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("userEdit.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("checkin.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("listform.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("CreateNewDocument.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("copy.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("copyresults.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("People.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("Versions.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("osssearchresults.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("SharedWithUs.aspx", StringComparison.OrdinalIgnoreCase) && !url.EndsWith("pendingreq.aspx", StringComparison.OrdinalIgnoreCase))
		{
			return !IsCustomList(url);
		}
		return false;
	}

	internal static bool ShouldRedirectListSettingsPage(string url)
	{
		return url?.EndsWith("ListEdit.aspx", StringComparison.OrdinalIgnoreCase) ?? false;
	}

	internal static void EnsureGroupHasCorrectFeaturesAndPermissions(SPWeb web)
	{
		if (web == null || web.Site == null)
		{
			ULS.SendTraceTag(7700613u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupsUtility.EnsureGroupHasCorrectFeaturesAndPermissions: Web or Site is null.");
			return;
		}
		SPFeatureCollection features = web.Features;
		if (features != null)
		{
			Guid guid = new Guid("87294C72-F260-42f3-A41B-981A2FFCE37A");
			if (features[guid] != null)
			{
				RemoveFeatureFromGroup(web, guid);
			}
			Guid mUIWebFeatureId = MySiteConstants.MUIWebFeatureId;
			if (features[mUIWebFeatureId] == null)
			{
				AddFeatureToGroup(web, mUIWebFeatureId);
			}
		}
		if (!IsNoACPOn(web.Site))
		{
			SetNoACP(web);
		}
	}

	internal static void RemoveFeatureFromGroup(SPWeb web, Guid featureToRemove)
	{
		if (web == null)
		{
			ULS.SendTraceTag(7700614u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupsUtility.RemoveFeatureFromGroup: Web is null.");
			return;
		}
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool isNewToken)
			{
				try
				{
					if (elevatedWeb != null)
					{
						SPFeatureCollection features = elevatedWeb.Features;
						features.Remove(featureToRemove, force: true);
						ULS.SendTraceTag(7700616u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupsUtility.RemoveFeatureFromGroup: Successfully removed feature: {0} from the group site: {1}.", featureToRemove.ToString(), web.Url);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7700617u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Unexpected, "GroupsUtility.RemoveFeatureFromGroup: Exception was encountered while removing group feature" + ex.ToString());
				}
			});
		}
	}

	internal static void AddFeatureToGroup(SPWeb web, Guid featureToAdd)
	{
		if (web == null)
		{
			ULS.SendTraceTag(7700618u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupsUtility.AddFeatureToGroup: Web is null.");
			return;
		}
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool isNewToken)
			{
				try
				{
					if (elevatedWeb != null)
					{
						SPFeatureCollection features = elevatedWeb.Features;
						features.Add(featureToAdd, force: true);
						ULS.SendTraceTag(7700620u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupsUtility.AddFeatureToGroup: Successfully removed feature: {0} from the group site: {1}.", featureToAdd.ToString(), web.Url);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7700621u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Unexpected, "GroupsUtility.AddFeatureToGroup: Exception was encountered while adding group feature" + ex.ToString());
				}
			});
		}
	}

	private static bool IsNoACPOn(SPSite groupSite)
	{
		if (groupSite == null)
		{
			ULS.SendTraceTag(7700622u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupsUtility.IsNoACPOn: group site is null.");
			return false;
		}
		return (groupSite.DenyPermissionsMask & SPBasePermissions.AddAndCustomizePages) == SPBasePermissions.AddAndCustomizePages;
	}

	private static void SetNoACP(SPWeb web)
	{
		if (web == null || web.Site == null)
		{
			ULS.SendTraceTag(7700623u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupsUtility.SetNoACP: Web or Site is null.");
			return;
		}
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool isNewToken)
			{
				try
				{
					elevatedSite.DenyPermissionsMask = SPBasePermissions.AddAndCustomizePages | elevatedSite.DenyPermissionsMask;
					ULS.SendTraceTag(7700624u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupsUtility.SetNoACP: Successfully turned on NoScript on the group site: " + elevatedSite.Url);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7700625u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Unexpected, "GroupsUtility.SetNoACP: Exception was encountered while setting NoAcp for group. " + ex.ToString());
				}
			});
		}
	}
}
