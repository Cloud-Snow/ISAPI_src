using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Sharing;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal static class MySiteDocumentLibraryUtil
{
	internal const int MySiteDocumentLibraryListTemplateID = 700;

	internal const string MySiteDocumentLibraryListUrl = "Documents";

	internal const string MySiteDocumentsAllViewBaseViewID = "51";

	internal const string MySiteDocumentsSharedWithMeViewBaseViewID = "54";

	internal const string MySiteFoldersSharedWithMeViewBaseViewID = "55";

	internal const string MySiteGroupDocumentsViewBaseViewID = "56";

	internal const string MySiteDocumentsSharedWithGroupViewBaseViewID = "57";

	internal const string AllItemsASPX = "/Forms/All.aspx";

	internal const string OneDriveNextASPX = "/onedrive.aspx";

	private const string ODBNewUXOffPropertyName = "ODBNewUXOff";

	private static SPLog s_log;

	internal static string MySiteDocumentLibraryListDefaultViewUrl
	{
		get
		{
			string text = null;
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteDocumentLibraryListDefaultViewUrl", TaggingUtilities.ReserveTag(8235170u), TaggingUtilities.ReserveTag(8235171u), TaggingUtilities.ReserveTag(8235200u));
			bool flag = false;
			try
			{
				if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OneDriveNext) && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OneDriveNextRedirect) && SPUtility.IsCompatibilityLevel15Up)
				{
					bool value = false;
					if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OneDriveNextSettings))
					{
						HttpCookie httpCookie = null;
						HttpContext current = HttpContext.Current;
						if (current != null)
						{
							httpCookie = current.Request.Cookies["odbn"];
						}
						if (httpCookie != null)
						{
							value = httpCookie.Value == "0";
							ULS.SendTraceTag(8235201u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Found odbn cookie vith value {0}.", httpCookie.Value);
						}
						else
						{
							SPSiteSubscription siteSubscription = SPContext.Current.SiteSubscription;
							if (siteSubscription != null)
							{
								SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
								if (settings != null && settings.TryGetProperty("ODBNewUXOff", out value))
								{
									ULS.SendTraceTag(8235202u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Found {0} site subscription property with value {1}.", "ODBNewUXOff", value);
								}
							}
							if (current != null)
							{
								httpCookie = new HttpCookie("odbn", value ? "0" : "1");
								httpCookie.HttpOnly = true;
								if (current.Request.IsSecureConnection)
								{
									httpCookie.Secure = true;
								}
								httpCookie.Expires = DateTime.Now.AddDays(1.0);
								current.Response.Cookies.Add(httpCookie);
							}
						}
					}
					if (!value)
					{
						text = SPUtility.ContextLayoutsFolder + "/onedrive.aspx";
						ULS.SendTraceTag(8235203u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Returning ODB Next view.");
						SPUserEngagement.WriteLog("ODBNextDefaultView");
					}
				}
			}
			catch (Exception ex)
			{
				flag = true;
				sPReliabilityMonitor.UnexpectedFailure(ex);
				ULS.SendExceptionTag(8235204u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ex);
			}
			if (string.IsNullOrEmpty(text))
			{
				text = "Documents/Forms/All.aspx";
				ULS.SendTraceTag(8235205u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Returning ODB classic view.");
				SPUserEngagement.WriteLog("ODBClassicDefaultView");
			}
			if (!flag)
			{
				sPReliabilityMonitor.Success();
			}
			return text;
		}
	}

	private static SPLog Log
	{
		get
		{
			if (s_log == null)
			{
				s_log = SPLog.GetInstance(typeof(MySiteDocumentLibraryUtil));
			}
			return s_log;
		}
	}

	internal static SPList GetMySiteDocumentLibrary(SPWeb web, bool fetchMetadata = true)
	{
		return GetListFromGuidStoredInWebProperties(web, "c_MySiteMyDocumentsListId", fetchMetadata);
	}

	internal static string GetMySiteDocumentLibraryFullUrl(SPWeb web, bool skip15CompatibilityCheck = false)
	{
		string result = null;
		if (web != null && (skip15CompatibilityCheck || web.Site.CompatibilityLevel >= 15))
		{
			result = web.Site.MakeFullUrl(MySiteDocumentLibraryListDefaultViewUrl);
		}
		return result;
	}

	internal static string GetMySiteDocumentLibraryByWebUrlOnly(string webFullUrl)
	{
		string result = null;
		if (webFullUrl != null)
		{
			result = SPUrlUtility.CombineUrl(webFullUrl, MySiteDocumentLibraryListDefaultViewUrl);
		}
		return result;
	}

	internal static string GetGlobalMySiteDocumentLibraryFullUrl(UserProfile profile, SPWeb web, bool skip15CompatibilityCheck = false)
	{
		if (profile.IsPersonalSiteHybridRemote)
		{
			return MySiteUtil.GetGlobalMySiteUrlForPage(profile, "AllDocuments");
		}
		return GetMySiteDocumentLibraryFullUrl(web, skip15CompatibilityCheck);
	}

	internal static string GetMySiteDocumentLibraryListUrl(SPWeb web, bool skip15CompatibilityCheck = false)
	{
		string result = null;
		if (web != null && (skip15CompatibilityCheck || web.Site.CompatibilityLevel >= 15))
		{
			result = web.Site.MakeFullUrl("Documents");
		}
		return result;
	}

	internal static SPView GetSharedWithMeView(SPList myDocLib)
	{
		return myDocLib.Views.GetViewByBaseViewId("54");
	}

	private static object GetSPObjectFromUrl(SPWeb web, string url, bool bDisposeWeb)
	{
		object obj;
		try
		{
			obj = web.GetObject(SPUrlUtility.CombineUrl(web.Url, url));
		}
		catch
		{
			obj = null;
		}
		if (obj == null)
		{
			SPWeb sPWeb = web.Site.OpenWeb(SPUrlUtility.CombineUrl(web.ServerRelativeUrl, url));
			if (sPWeb.Exists)
			{
				obj = sPWeb;
				if (bDisposeWeb)
				{
					sPWeb.Dispose();
				}
			}
		}
		return obj;
	}

	internal static string GetUniqueLibraryUrl(SPWeb web, string desiredUrl)
	{
		string text = desiredUrl.ToUpperInvariant();
		string localizedString = SPUtility.GetLocalizedString("$Resources:core,My_Files", null, web.Language);
		object obj = GetSPObjectFromUrl(web, text, bDisposeWeb: false);
		if (obj == null)
		{
			obj = web.Lists.TryGetList(localizedString);
		}
		object obj2 = obj;
		int num = 1;
		checked
		{
			while (obj2 != null)
			{
				num++;
				text = desiredUrl + num.ToString(CultureInfo.InvariantCulture);
				obj2 = GetSPObjectFromUrl(web, text, bDisposeWeb: true);
			}
			if (obj != null)
			{
				if (obj is SPFolder sPFolder)
				{
					sPFolder.MoveTo(text);
					sPFolder.Update();
					Log.InfoTag(2930574u, "Repath folder 'documents' to " + text);
				}
				else if (obj is SPFile sPFile)
				{
					sPFile.MoveTo(text);
					sPFile.Update();
					Log.InfoTag(2930575u, "Repath file 'documents' to " + text);
				}
				else if (obj is SPWeb sPWeb)
				{
					sPWeb.ServerRelativeUrl = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, text);
					sPWeb.Title = text;
					sPWeb.Update();
					sPWeb.Dispose();
					Log.InfoTag(2930576u, "Repath sub web 'documents' to " + text);
				}
			}
			SPList sPList = null;
			CultureInfo currentCulture = CultureInfo.CurrentCulture;
			CultureInfo currentUICulture = CultureInfo.CurrentUICulture;
			num = 1;
			bool flag = true;
			try
			{
				while (num <= web.Lists.Count)
				{
					sPList = web.Lists.TryGetList(localizedString);
					if (sPList != null)
					{
						if (flag)
						{
							SPUtility.SetThreadCulture(web);
							flag = false;
						}
						num++;
						sPList.Title = localizedString + num.ToString(CultureInfo.InvariantCulture);
						sPList.Update();
						Log.InfoTag(2941974u, "Repath file 'documents' to " + sPList.Title);
					}
					if (sPList == null)
					{
						break;
					}
				}
			}
			catch
			{
				Log.InfoTag(2941975u, "failed to Repath file 'documents'");
			}
			finally
			{
				SPUtility.SetThreadCulture(currentCulture, currentUICulture);
			}
			return desiredUrl;
		}
	}

	internal static string GetAllUsersLoginName(SPWeb web)
	{
		return UserProfileGlobal.GetAllUsersLoginName(web);
	}

	internal static void SetDocLibVersioning(SPList list, bool throwOnError)
	{
		Log.InfoTag(4057302u, "SetDocLibVersioning Start");
		if (list != null)
		{
			try
			{
				if (!list.EnableVersioning)
				{
					list.EnableVersioning = true;
					list.MajorVersionLimit = 500;
					list.Update();
					string output = string.Format(CultureInfo.InvariantCulture, "SetDocLibVersioning: Updated doclib {0} with version enabled and major version limit = {1}.", new object[2] { list.ID, 500 });
					Log.InfoTag(5837977u, output);
					ULS.SendTraceTag(7366234u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, output);
				}
				else
				{
					string output2 = string.Format(CultureInfo.InvariantCulture, "SetDocLibVersioning: Doclib {0} has already versioning enabled; major version limit not changed.", new object[1] { list.ID });
					Log.InfoTag(5837978u, output2);
					ULS.SendTraceTag(7366235u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, output2);
				}
			}
			catch (Exception ex)
			{
				string output3 = string.Concat("MySiteDocLib:MySiteDocumentLibraryUtil.SetDocLibVersioning: Exception occured while trying to enable and set the version of this Document Library: ", list.ID, ", error: ", ex.Message);
				Log.WarningTag(4057303u, output3);
				ULS.SendExceptionTag(7366236u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ex, output3);
				if (throwOnError)
				{
					throw;
				}
			}
		}
		Log.InfoTag(4057304u, "SetDocLibVersioning End");
	}

	internal static void ResetListPermissions(SPList list, bool allowGuestAccess)
	{
		Log.InfoTag(2468051u, "ResetListPermissions Start");
		if (list != null)
		{
			if (!list.HasUniqueRoleAssignments)
			{
				list.BreakRoleInheritance(copyRoleAssignments: true);
			}
			try
			{
				SPRoleDefinition byType = list.ParentWeb.RoleDefinitions.GetByType(SPRoleType.Administrator);
				string allUsersLoginName = GetAllUsersLoginName(list.ParentWeb);
				SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(allUsersLoginName, null, null, null);
				sPRoleAssignment.RoleDefinitionBindings.Add(byType);
				list.RoleAssignments.Add(sPRoleAssignment);
			}
			catch (Exception ex)
			{
				Log.WarningTag(2468052u, "ResetListPermissions: Failed to add temporary role assignment; permissions on library may be incorrect [SPWeb Url=" + list.ParentWeb.Url + "] Exception: " + ex);
			}
			Log.InfoTag(2468053u, "ResetListPermissions: Reset and then break role inheritance to copy role assignments from web");
			list.ResetRoleInheritance();
			list.BreakRoleInheritance(copyRoleAssignments: true);
			SPRoleAssignmentCollection roleAssignments = list.RoleAssignments;
			if (allowGuestAccess)
			{
				foreach (SPRoleAssignment item in roleAssignments)
				{
					SPRoleDefinitionBindingCollection roleDefinitionBindings = item.RoleDefinitionBindings;
					List<SPRoleDefinition> list2 = new List<SPRoleDefinition>();
					foreach (SPRoleDefinition item2 in roleDefinitionBindings)
					{
						if (item2.Type != SPRoleType.Guest)
						{
							list2.Add(item2);
						}
						else
						{
							Log.InfoTag(2468054u, "ResetListPermissions: Not removing " + item.Member.LoginName + " with Guest role");
						}
					}
					foreach (SPRoleDefinition item3 in list2)
					{
						Log.InfoTag(2468055u, "ResetListPermissions: Remove " + item3.Name + " permissions from " + item.Member.LoginName);
						roleDefinitionBindings.Remove(item3);
					}
					item.Update();
				}
			}
			else
			{
				Log.InfoTag(2468056u, "ResetListPermissions: Removing all role assignments");
				while (roleAssignments.Count > 0)
				{
					roleAssignments.Remove(0);
				}
			}
		}
		Log.InfoTag(2468057u, "ResetListPermissions End");
	}

	internal static SPList GetListFromGuidStoredInWebProperties(SPWeb web, string propertyName, bool fetchMetadata = true)
	{
		SPList result = null;
		if (web.AllProperties.ContainsKey(propertyName))
		{
			try
			{
				Guid uniqueId = new Guid(web.AllProperties[propertyName].ToString());
				result = web.Lists.GetList(uniqueId, fetchMetadata);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1680973u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryUtil.GetListFromGuidStoredInWebProperties:Exception", ex.ToString());
			}
		}
		return result;
	}

	internal static void AddSharedWithMeViewWebPart(SPList myDocLib)
	{
		if (myDocLib == null)
		{
			throw new ArgumentNullException("myDocLib", "SPList argument cannot be null.");
		}
		Log.InfoTag(2468058u, "AddSharedWithMeViewWebPart Start");
		ReplaceListViewWebPart(myDocLib, "54");
		Log.InfoTag(2468059u, "AddSharedWithMeViewWebPart End");
	}

	private static void ReplaceListViewWebPart(SPList myDocLib, string baseViewId)
	{
		if (myDocLib == null)
		{
			throw new ArgumentNullException("myDocLib", "SPList argument cannot be null.");
		}
		if (string.IsNullOrEmpty(baseViewId))
		{
			throw new ArgumentNullException("baseViewId", "string argument cannot be null or empty.");
		}
		SPView viewByBaseViewId = myDocLib.Views.GetViewByBaseViewId(baseViewId);
		if (viewByBaseViewId == null)
		{
			ULS.SendTraceTag(1881287u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Document Library view ID# " + baseViewId + " not found");
			throw new InvalidOperationException("Document Library view ID# " + baseViewId + " not found");
		}
		SPFile file = myDocLib.ParentWeb.GetFile(viewByBaseViewId.Url);
		if (file == null)
		{
			ULS.SendTraceTag(1881288u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Document Library view file for view ID# " + baseViewId + " not found");
			throw new InvalidOperationException("Document Library view file for view ID# " + baseViewId + " not found");
		}
		if (file.Exists)
		{
			try
			{
				using SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
				List<Microsoft.SharePoint.WebPartPages.WebPart> list = new List<Microsoft.SharePoint.WebPartPages.WebPart>();
				List<Microsoft.SharePoint.WebPartPages.WebPart> list2 = new List<Microsoft.SharePoint.WebPartPages.WebPart>();
				foreach (System.Web.UI.WebControls.WebParts.WebPart webPart4 in sPLimitedWebPartManager.WebParts)
				{
					Microsoft.SharePoint.WebPartPages.WebPart webPart2 = webPart4 as Microsoft.SharePoint.WebPartPages.WebPart;
					if (baseViewId == "54" && webPart2 is SharedWithMeViewWebPart)
					{
						list2.Add(webPart2);
					}
					else if (webPart2 is XsltListViewWebPart)
					{
						list.Add(webPart2);
					}
				}
				if (list.Count <= 0)
				{
					throw new InvalidOperationException("Original XSLT List View Web Part not found");
				}
				ULS.SendTraceTag(1050496u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Adding new web part");
				foreach (Microsoft.SharePoint.WebPartPages.WebPart item in list)
				{
					if (!item.IsClosed)
					{
						Log.InfoTag(2468060u, "ReplaceListViewWebPart: Close " + item.ID);
						sPLimitedWebPartManager.CloseWebPart(item);
						sPLimitedWebPartManager.SaveChanges(item);
					}
				}
				if (list2.Count <= 0)
				{
					Log.InfoTag(2468061u, "ReplaceListViewWebPart: Add web part for view " + viewByBaseViewId.Title);
					Microsoft.SharePoint.WebPartPages.WebPart webPart3 = null;
					if (baseViewId == "54")
					{
						webPart3 = new SharedWithMeViewWebPart();
					}
					if (webPart3 != null)
					{
						webPart3.Title = list[0].Title;
						webPart3.ZoneID = list[0].ZoneID;
						webPart3.TitleUrl = viewByBaseViewId.Url;
						sPLimitedWebPartManager.AddWebPart(webPart3, webPart3.ZoneID, 0);
					}
					else
					{
						Log.InfoTag(2468062u, "ReplaceListViewWebPart: Invalid base view ID specified: " + baseViewId);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1881289u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryFeatureReceiver.InitializeMySiteDocumentLibrary:ReplaceListViewWebPart:Exception", ex.ToString());
				throw;
			}
		}
		Log.InfoTag(2468063u, "ReplaceListViewWebPart End");
	}

	internal static void AddMyDocumentsHomePageWebPart(SPWeb web)
	{
		SPFile file = web.GetFile("Default.aspx");
		if (!file.Exists)
		{
			return;
		}
		Log.InfoTag(2468067u, "AddMyDocumentsHomePageWebPart - ENTER");
		try
		{
			SPList mySiteDocumentLibrary = GetMySiteDocumentLibrary(web);
			if (mySiteDocumentLibrary != null)
			{
				Guid guid = Guid.Empty;
				Guid guid2 = Guid.Empty;
				foreach (SPList list2 in web.Lists)
				{
					if (list2.RootFolder.Url.Equals("Shared Documents", StringComparison.OrdinalIgnoreCase))
					{
						guid = list2.ID;
					}
					else if (list2.RootFolder.Url.Equals("Personal Documents", StringComparison.OrdinalIgnoreCase))
					{
						guid2 = list2.ID;
					}
					if (guid != Guid.Empty && guid2 != Guid.Empty)
					{
						break;
					}
				}
				using SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
				List<System.Web.UI.WebControls.WebParts.WebPart> list = new List<System.Web.UI.WebControls.WebParts.WebPart>();
				foreach (System.Web.UI.WebControls.WebParts.WebPart webPart in sPLimitedWebPartManager.WebParts)
				{
					if (webPart is XsltListViewWebPart { ListId: var listId } xsltListViewWebPart && (listId.Equals(guid) || xsltListViewWebPart.ListId.Equals(guid2) || xsltListViewWebPart.ListId.Equals(mySiteDocumentLibrary.ID)))
					{
						Log.DebugTag(2469888u, "AddMyDocumentsHomePageWebPart - Removing web part: " + xsltListViewWebPart.Title + " (" + xsltListViewWebPart.GetType().ToString() + ")");
						list.Add(webPart);
					}
				}
				foreach (System.Web.UI.WebControls.WebParts.WebPart item in list)
				{
					sPLimitedWebPartManager.DeleteWebPart(item);
				}
				Log.DebugTag(2469889u, "AddMyDocumentsHomePageWebPart - Adding My Documents web part to default.aspx");
				sPLimitedWebPartManager.AddWebPart(SPWebPartManager.CreateWebPartFromList(mySiteDocumentLibrary), "MiddleLeftZone", 1);
				mySiteDocumentLibrary.RootFolder.Update();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680974u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryUtil.AddMyDocumentsHomePageWebPart:Exception", ex.ToString());
			throw;
		}
		Log.InfoTag(2469890u, "AddMyDocumentsHomePageWebPart - EXIT");
	}

	internal static void RemoveGroupDocumentViews(SPList list)
	{
		if (list == null)
		{
			return;
		}
		Log.InfoTag(7131525u, "RemoveGroupDocumentsViews Start");
		checked
		{
			try
			{
				SPViewCollection views = list.Views;
				int count = views.Count;
				int num = 0;
				for (int num2 = count - 1; num2 >= 0; num2--)
				{
					SPView sPView = views[num2];
					if (sPView.BaseViewID == "56" || sPView.BaseViewID == "57")
					{
						views.Delete(sPView.ID);
						if (++num == 2)
						{
							break;
						}
					}
				}
				if (num > 0)
				{
					list.Update();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7131526u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, "Exception in MySiteDocumentLibraryUtil.RemoveGroupDocumentsViews:{0}", ex.ToString());
			}
			Log.InfoTag(7131527u, "RemoveGroupDocumentsViews End");
		}
	}

	internal static void RemvoeSharedWithMeView(SPList myDocLib)
	{
		if (myDocLib == null)
		{
			throw new ArgumentNullException("myDocLib", "SPList argument cannot be null.");
		}
		Log.InfoTag(2469891u, "RemvoeSharedWithMeView Start");
		try
		{
			foreach (SPView view in myDocLib.Views)
			{
				if (view.BaseViewID == "54")
				{
					view.Hidden = true;
					view.Update();
					break;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2408540u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryUtil.RemvoeSharedWithMeView:Exception", ex.ToString());
			throw;
		}
		Log.InfoTag(2469892u, "RemvoeSharedWithMeView End");
	}

	internal static void EnsureSharedWithEveryoneFolder(SPList myDocLib)
	{
		if (myDocLib == null)
		{
			throw new ArgumentNullException("myDocLib", "SPList argument cannot be null.");
		}
		Log.InfoTag(2469893u, "EnsureSharedWithEveryoneFolder Start");
		SPWeb parentWeb = myDocLib.ParentWeb;
		SPRoleDefinition sPRoleDefinition = null;
		try
		{
			SPListItem sPListItem = null;
			try
			{
				sPRoleDefinition = SPDocumentSharingManager.GetRoleDefinitionFromWeb(parentWeb, Role.Edit);
				if (sPRoleDefinition != null)
				{
					string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_SharedWithEveryoneFolderName", null, parentWeb.Language);
					sPListItem = myDocLib.AddItem(myDocLib.RootFolder.Url, SPFileSystemObjectType.Folder, localizedString);
					SPUser owner = parentWeb.Site.Owner;
					if (owner != null)
					{
						sPListItem["Author"] = owner.ID;
						sPListItem["Editor"] = owner.ID;
					}
					sPListItem.Update();
					Log.DebugTag(2469894u, "EnsureSharedWithEveryoneFolder - folder created.");
				}
				else
				{
					Log.InfoTag(2469895u, "EnsureSharedWithEveryoneFolder - the View role was not found for this SPWeb. Folder not created.");
				}
			}
			catch (Exception ex)
			{
				Log.WarningTag(2469896u, "EnsureSharedWithEveryoneFolder - unable to create folder [SPWeb Url=" + parentWeb.Url + "] Exception: " + ex);
				sPListItem = null;
			}
			if (sPListItem != null)
			{
				if (!sPListItem.HasUniqueRoleAssignments)
				{
					sPListItem.BreakRoleInheritance(copyRoleAssignments: true);
					Log.DebugTag(2469897u, "EnsureSharedWithEveryoneFolder - folder role inheritance broken.");
				}
				GrantEveryonePermissions(sPListItem, sPRoleDefinition, parentWeb);
				Log.DebugTag(2469898u, "EnsureSharedWithEveryoneFolder - folder role assignments updated.");
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2359835u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryUtil.EnsureSharedWithEveryoneFolder:Exception", ex2.ToString());
			throw;
		}
		Log.InfoTag(2469899u, "EnsureSharedWithEveryoneFolder End");
	}

	internal static void EnsureListIncludedInMyFilesScope(SPList myDocLib)
	{
		if (myDocLib == null)
		{
			throw new ArgumentNullException("myDocLib", "SPList argument cannot be null.");
		}
		Log.InfoTag(4863313u, "EnsureListIncludedInMyFilesScope Start");
		try
		{
			if (myDocLib.ParentWeb.WebTemplateId == 21 && myDocLib.BaseTemplate == SPListTemplateType.MySiteDocumentLibrary && !myDocLib.IncludedInMyFilesScope)
			{
				myDocLib.IncludedInMyFilesScope = true;
				myDocLib.Update();
				ULS.SendTraceTag(4863314u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, "Updated IncludedInMyFilesScope for list '{0}' to true", myDocLib.ID);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4863315u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryUtil.EnsureListIncludedInMyFilesScope:Exception", ex.ToString());
			throw;
		}
		Log.InfoTag(4863316u, "EnsureListIncludedInMyFilesScope End");
	}

	private static void GrantEveryonePermissions(SPSecurableObject sharedFolder, SPRoleDefinition roleDefinition, SPWeb web)
	{
		string everyoneInMyOrgLoginName = UserProfileGlobal.GetEveryoneInMyOrgLoginName(web);
		SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(everyoneInMyOrgLoginName, null, null, null);
		sPRoleAssignment.RoleDefinitionBindings.Add(roleDefinition);
		sharedFolder.RoleAssignments.Add(sPRoleAssignment);
	}

	private static SPListItem GetSharedWithEveryoneFolder(SPList myDocLib)
	{
		if (myDocLib == null)
		{
			throw new ArgumentNullException("myDocLib", "SPList argument cannot be null.");
		}
		SPListItem sPListItem = null;
		SPWeb parentWeb = myDocLib.ParentWeb;
		string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_SharedWithEveryoneFolderName", null, parentWeb.Language);
		string strUrl = myDocLib.RootFolder.ServerRelativeUrl + "/" + localizedString;
		return parentWeb.GetListItem(strUrl);
	}

	internal static void RepermissionSharedWithEveryoneFolder(SPList myDocLib)
	{
		if (myDocLib == null)
		{
			throw new ArgumentNullException("myDocLib", "SPList argument cannot be null.");
		}
		Log.InfoTag(2487058u, "RepermissionSharedWithEveryoneFolder Start");
		SPWeb parentWeb = myDocLib.ParentWeb;
		try
		{
			string everyoneInMyOrgLoginName = UserProfileGlobal.GetEveryoneInMyOrgLoginName(parentWeb);
			string allUsersLoginName = GetAllUsersLoginName(parentWeb);
			bool flag = !string.Equals(everyoneInMyOrgLoginName, allUsersLoginName, StringComparison.OrdinalIgnoreCase);
			SPRoleDefinition sPRoleDefinition = null;
			if (flag)
			{
				sPRoleDefinition = SPDocumentSharingManager.GetRoleDefinitionFromWeb(parentWeb, Role.View);
				if (sPRoleDefinition == null)
				{
					Log.DebugTag(2487059u, "RepermissionSharedWithEveryoneFolder - role definition not found on web.");
				}
			}
			else
			{
				Log.DebugTag(2487060u, "RepermissionSharedWithEveryoneFolder - permissions should already be correct.");
			}
			if (sPRoleDefinition != null)
			{
				SPListItem sharedWithEveryoneFolder = GetSharedWithEveryoneFolder(myDocLib);
				if (sharedWithEveryoneFolder != null)
				{
					if (sharedWithEveryoneFolder.HasUniqueRoleAssignments)
					{
						sharedWithEveryoneFolder.ResetRoleInheritance();
						Log.DebugTag(2487061u, "RepermissionSharedWithEveryoneFolder - folder role inheritance reset.");
					}
					sharedWithEveryoneFolder.BreakRoleInheritance(copyRoleAssignments: true);
					Log.DebugTag(2487062u, "RepermissionSharedWithEveryoneFolder - folder role inheritance broken.");
					GrantEveryonePermissions(sharedWithEveryoneFolder, sPRoleDefinition, parentWeb);
					Log.DebugTag(2487063u, "RepermissionSharedWithEveryoneFolder - folder role assignments updated.");
				}
				else
				{
					Log.DebugTag(2487064u, "RepermissionSharedWithEveryoneFolder - folder not found, nothing to update.");
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2487065u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryUtil.RepermissionSharedWithEveryoneFolder:Exception", ex.ToString());
			throw;
		}
		Log.InfoTag(2487066u, "RepermissionSharedWithEveryoneFolder End");
	}

	internal static void UpdateDocumentsWebPartProperties(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list", "Null arugment in MySiteDocumentLibraryUtil.UpdateDocumentsWebPartProperties");
		}
		for (int i = 0; i < list.Views.Count; i = checked(i + 1))
		{
			SPView sPView = list.Views[i];
			if (sPView.BaseViewID == "51")
			{
				ULS.SendTraceTag(4745249u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, "MySiteDocumentLibraryUtil.UpdateDocumentsWebPartProperties: Updating view at: {0}", sPView.Url);
				sPView.Paged = true;
				sPView.RowLimit = 10u;
				sPView.Update();
				ULS.SendTraceTag(4745250u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, "MySiteDocumentLibraryUtil.UpdateDocumentsWebPartProperties: Updated view at: {0}", sPView.Url);
				break;
			}
		}
	}

	internal static void DeleteSharedFoldersXSLTListViewWebPart(SPWeb web)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteDocumentLibraryUtil.DeleteSharedFoldersXSLTListViewWebPart", TaggingUtilities.ReserveTag(5630081u), TaggingUtilities.ReserveTag(5630082u), TaggingUtilities.ReserveTag(5630083u));
		if (web == null)
		{
			throw new ArgumentNullException("web", "MySiteDocumentLibraryUtil.DeleteSharedFoldersXSLTListViewWebPart: SPWeb argument cannot be null.");
		}
		SPList mySiteDocumentLibrary = GetMySiteDocumentLibrary(web);
		if (mySiteDocumentLibrary == null)
		{
			ULS.SendTraceTag(5630084u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, "MySiteDocumentLibraryUtil.DeleteSharedFoldersXSLTListViewWebPart: MySiteDocumentLibrary list is not found");
			sPReliabilityMonitor.Success();
			return;
		}
		string empty = string.Empty;
		SPFile file = web.GetFile(MySiteDocumentLibraryListDefaultViewUrl);
		if (file.Exists)
		{
			empty = "MySiteDocumentLibraryUtil.DeleteSharedFoldersXSLTListViewWebPart: Deleting Shared Folders XSLTListViewWebPart from page " + MySiteDocumentLibraryListDefaultViewUrl;
			Log.InfoTag(5630085u, empty);
			ULS.SendTraceTag(5630086u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, empty);
			try
			{
				using (SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared))
				{
					List<Microsoft.SharePoint.WebPartPages.WebPart> list = new List<Microsoft.SharePoint.WebPartPages.WebPart>();
					foreach (System.Web.UI.WebControls.WebParts.WebPart webPart4 in sPLimitedWebPartManager.WebParts)
					{
						Microsoft.SharePoint.WebPartPages.WebPart webPart2 = webPart4 as Microsoft.SharePoint.WebPartPages.WebPart;
						if (webPart2 is XsltListViewWebPart)
						{
							string baseViewID = ((XsltListViewWebPart)webPart2).View.BaseViewID;
							if (!string.IsNullOrWhiteSpace(baseViewID) && baseViewID.Equals("55", StringComparison.OrdinalIgnoreCase))
							{
								list.Add(webPart2);
							}
						}
					}
					if (list.Count > 0)
					{
						empty = "Deleting SharedFolders XSLTListViewWebPart";
						Log.InfoTag(5630087u, empty);
						ULS.SendTraceTag(5630088u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, empty);
						foreach (XsltListViewWebPart item in list)
						{
							sPLimitedWebPartManager.DeleteWebPart(item);
						}
					}
				}
				sPReliabilityMonitor.Success();
				empty = "MySiteDocumentLibraryUtil.DeleteSharedFoldersXSLTListViewWebPart - End";
				Log.InfoTag(5630089u, empty);
				ULS.SendTraceTag(5630090u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, empty);
				return;
			}
			catch (Exception ex)
			{
				empty = "MySiteDocumentLibraryUtil.DeleteSharedFoldersXSLTListViewWebPart: failed to delete XSLTListViewWebPart: " + ex.ToString();
				Log.InfoTag(5630091u, empty);
				ULS.SendTraceTag(5630092u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, empty);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5630093u), empty);
				throw;
			}
		}
		empty = "MySiteDocumentLibraryUtil.DeleteSharedFoldersXSLTListViewWebPart: Shared folder XSLTListView web parts not deleted, page does not exist at \"" + MySiteDocumentLibraryListDefaultViewUrl + "\"";
		sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5630094u), empty);
	}

	internal static void RemoveSharedFoldersWebPart(SPWeb web)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteDocumentLibraryUtil.RemoveSharedFoldersWebPart", TaggingUtilities.ReserveTag(6914693u), TaggingUtilities.ReserveTag(6914694u), TaggingUtilities.ReserveTag(6914695u));
		if (web == null)
		{
			throw new ArgumentNullException("web", "MySiteDocumentLibraryUtil.RemoveSharedFoldersWebPart: SPWeb argument cannot be null.");
		}
		SPList mySiteDocumentLibrary = GetMySiteDocumentLibrary(web);
		if (mySiteDocumentLibrary == null)
		{
			ULS.SendTraceTag(6914696u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, "MySiteDocumentLibraryUtil.RemoveSharedFoldersWebPart: MySiteDocumentLibrary list is not found");
			sPReliabilityMonitor.Success();
			return;
		}
		string empty = string.Empty;
		SPFile file = web.GetFile(MySiteDocumentLibraryListDefaultViewUrl);
		if (file.Exists)
		{
			empty = "MySiteDocumentLibraryUtil.RemoveSharedFoldersWebPart: Deleting Shared Folders webpart from page " + MySiteDocumentLibraryListDefaultViewUrl;
			Log.InfoTag(6914697u, empty);
			ULS.SendTraceTag(6914698u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, empty);
			try
			{
				using (SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared))
				{
					List<Microsoft.SharePoint.WebPartPages.WebPart> list = new List<Microsoft.SharePoint.WebPartPages.WebPart>();
					foreach (System.Web.UI.WebControls.WebParts.WebPart webPart3 in sPLimitedWebPartManager.WebParts)
					{
						Microsoft.SharePoint.WebPartPages.WebPart webPart2 = webPart3 as Microsoft.SharePoint.WebPartPages.WebPart;
						if (webPart2 is SharedFoldersViewWebPart)
						{
							list.Add(webPart2);
						}
					}
					if (list.Count > 0)
					{
						empty = "Deleting SharedFoldersWebPart";
						Log.InfoTag(6914699u, empty);
						ULS.SendTraceTag(6914700u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, empty);
						foreach (Microsoft.SharePoint.WebPartPages.WebPart item in list)
						{
							sPLimitedWebPartManager.DeleteWebPart(item);
						}
					}
				}
				sPReliabilityMonitor.Success();
				empty = "MySiteDocumentLibraryUtil.RemoveSharedFoldersWebPart - End";
				Log.InfoTag(6914701u, empty);
				ULS.SendTraceTag(6914702u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, empty);
				return;
			}
			catch (Exception ex)
			{
				empty = "MySiteDocumentLibraryUtil.RemoveSharedFoldersWebPart: failed to delete SharedFoldersWebPart: " + ex.ToString();
				Log.InfoTag(6914703u, empty);
				ULS.SendTraceTag(6914704u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, empty);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6914705u), empty);
				throw;
			}
		}
		empty = "MySiteDocumentLibraryUtil.RemoveSharedFoldersWebPart: Shared folder web parts not deleted, page does not exist at \"" + MySiteDocumentLibraryListDefaultViewUrl + "\"";
		sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6914706u), empty);
	}

	internal static bool TryEnsureFileSavePostProcessingEnabled(SPList list, bool reenable)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		bool result = false;
		if (reenable && list.FileSavePostProcessingEnabled)
		{
			ULS.SendTraceTag(7632866u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, "Force-Reenable Reset flag MySiteDocumentLibrary.FileSavePostProcessingEnabled = false");
			list.FileSavePostProcessingEnabled = false;
			list.Update();
			result = true;
		}
		if (!list.FileSavePostProcessingEnabled)
		{
			list.FileSavePostProcessingEnabled = true;
			result = true;
		}
		return result;
	}

	internal static void DeleteSharedWithEveryoneFolder(SPList myDocLib)
	{
		if (myDocLib == null)
		{
			throw new ArgumentNullException("myDocLib", "SPList argument cannot be null.");
		}
		Log.InfoTag(8001683u, "DeleteSharedWithEveryoneFolder Start");
		SPWeb parentWeb = myDocLib.ParentWeb;
		try
		{
			GetSharedWithEveryoneFolder(myDocLib)?.Delete();
		}
		catch (Exception ex)
		{
			Log.WarningTag(8001684u, "DeleteSharedWithEveryoneFolder - unable to delete Shared With Everyone folder [SPWeb Url=" + parentWeb.Url + "] Exception: " + ex);
		}
		Log.InfoTag(8001685u, "DeleteSharedWithEveryoneFolder End");
	}
}
