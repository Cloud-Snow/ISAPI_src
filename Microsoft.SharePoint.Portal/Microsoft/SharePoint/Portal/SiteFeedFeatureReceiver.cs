using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

internal sealed class SiteFeedFeatureReceiver : SPFeatureReceiver
{
	private const int MySiteHostWebTemplateID = 54;

	private const int MySitePersonalSiteWebTemplateID = 21;

	private const int ProjectSiteWebTemplateID = 6115;

	private static Guid FollowingContentId = new Guid("A7A2793E-67CD-4dc1-9FD0-43F61581207A");

	private static readonly string[] dependentWebFeatureIDs = new string[1] { "EA23650B-0340-4708-B465-441A41C37AF7" };

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1958811u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureActivated: START: SiteFeedFeatureReceiver");
		if (properties.Feature.Parent == null || !(properties.Feature.Parent is SPWeb))
		{
			throw new ArgumentException("SiteFeedFeatureReceiver: the parent of the feature is not an SPWeb as expected.");
		}
		SPWeb sPWeb = properties.Feature.Parent as SPWeb;
		SPServiceContext context = SPServiceContext.GetContext(sPWeb.Site);
		if (!UserProfileApplicationProxy.IsAvailable(context))
		{
			throw new InvalidOperationException("SiteFeedFeatureReceiver: can only be enabled on the same farm where MySites are deployed.");
		}
		int webTemplateId = sPWeb.WebTemplateId;
		if (webTemplateId == 54 || webTemplateId == 21)
		{
			throw new InvalidOperationException("SiteFeedFeatureReceiver: cannot enable site feed feature on MySiteHost or MySite personal sites.");
		}
		string[] array = dependentWebFeatureIDs;
		foreach (string g in array)
		{
			Guid featureId = new Guid(g);
			if (sPWeb.Features[featureId] == null)
			{
				sPWeb.Features.Add(featureId, force: true);
			}
		}
		AutoFollowWeb(sPWeb);
		if (SPUtility.ShouldUpdateHomePageWithSiteFeed(sPWeb))
		{
			switch (webTemplateId)
			{
			case 1:
				ULS.SendTraceTag(2425482u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SiteFeedFeatureReceiver: Updating home page on Team Site to add Site Feed webpart on Web = [{0}]", sPWeb.Url);
				UpdateWikiHomePage(sPWeb);
				break;
			case 6115:
				ULS.SendTraceTag(2425483u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SiteFeedFeatureReceiver: Updating home page on Project Site to add Site Feed webpart on Web = [{0}]", sPWeb.Url);
				ProjectFunctionalityFeatureReceiver.AddSiteFeedWebPartToProjectHomePage(CreateNewSiteFeedWebPart(), sPWeb);
				break;
			}
		}
		else if (64 != sPWeb.WebTemplateId)
		{
			ULS.SendTraceTag(2425484u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SiteFeedFeatureReceiver: Not updating home page on Web = [{0}]", sPWeb.Url);
			string navigationStructureFilePath = GetNavigationStructureFilePath(properties);
			AddNavBar(navigationStructureFilePath, sPWeb);
		}
		ULS.SendTraceTag(1958812u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureActivated: END: SiteFeedFeatureReceiver on Web = [{0}]", sPWeb.Url);
	}

	private static void AutoFollowWeb(SPWeb web)
	{
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			try
			{
				SPUser sPUser = ((web.CurrentUser == null || web.CurrentUser.ID == web.Site.SystemAccount.ID) ? web.Author : web.CurrentUser);
				if (sPUser == null || sPUser.ID == web.Site.SystemAccount.ID || web.Features[FollowingContentId] == null)
				{
					return;
				}
				SPServiceContext context = SPServiceContext.GetContext(web.Site);
				ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(context);
				if (profileLoader != null)
				{
					UserProfileManager userProfileManager = profileLoader.GetUserProfileManager();
					if (userProfileManager != null)
					{
						UserProfile userProfile = userProfileManager.GetUserProfile(sPUser.LoginName);
						FollowedContent followedContent = new FollowedContent(userProfile, context, sPUser.UserToken);
						followedContent.Follow(new Uri(web.Url), null);
						ULS.SendTraceTag(2409822u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SiteFeedFeatureReceiver: automatically followed SPWeb '{0}' for user '{1}'", web.Url, sPUser.LoginName);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2483802u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteFeedFeatureReceiver: exception thrown while trying to auto-follow the web: {0}", ex.ToString());
			}
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1958813u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureDeactivating: START: SiteFeedFeatureReceiver");
		if (properties.Feature.Parent == null || !(properties.Feature.Parent is SPWeb))
		{
			throw new ArgumentException("SiteFeedFeatureReceiver: the parent of the feature is not an SPWeb as expected.");
		}
		SPWeb sPWeb = properties.Feature.Parent as SPWeb;
		string[] array = dependentWebFeatureIDs;
		foreach (string g in array)
		{
			sPWeb.Features.Remove(new Guid(g), force: true);
		}
		string[] filesToDelete = new string[1] { "newsfeed.aspx" };
		(from file in sPWeb.Files.OfType<SPFile>()
			where filesToDelete.Contains(file.Url, StringComparer.OrdinalIgnoreCase)
			select file).ToList().ForEach(delegate(SPFile file)
		{
			file.Delete();
		});
		string navigationStructureFilePath = GetNavigationStructureFilePath(properties);
		RemoveNavBar(navigationStructureFilePath, sPWeb);
		ULS.SendTraceTag(1958814u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "FeatureDeactivating: END: SiteFeedFeatureReceiver on Web = [{0}]", sPWeb.Url);
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		SPFeature feature = properties.Feature;
		if (!(feature.Parent is SPWeb sPWeb))
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "FeatureIsNotWebScope"));
		}
		string text;
		if ((text = upgradeActionName) != null && text == "SiteFeed_RemoveWhoCanSeeThisWebpart")
		{
			ULS.SendTraceTag(2451280u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteFeed_RemoveWhoCanSeeThisWebpart: START: SiteFeedFeatureReceiver on Web = [{0}]", sPWeb.Url);
			SiteFeed_RemoveWhoCanSeeThisWebpart(sPWeb);
			ULS.SendTraceTag(2451281u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteFeed_RemoveWhoCanSeeThisWebpart: END: SiteFeedFeatureReceiver on Web = [{0}]", sPWeb.Url);
		}
	}

	private static void SiteFeed_RemoveWhoCanSeeThisWebpart(SPWeb web)
	{
		if (web == null)
		{
			return;
		}
		SPFile file = web.GetFile("newsfeed.aspx");
		if (file != null && file.Exists)
		{
			ULS.SendTraceTag(2451282u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteFeedFeatureReceiver: Starting to remove WhoCanSeeThis webpart from newsfeed.aspx.");
			if (file.CheckOutType != SPFile.SPCheckOutType.None)
			{
				file.UndoCheckOut();
			}
			file.CheckOut();
			try
			{
				using SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
				List<System.Web.UI.WebControls.WebParts.WebPart> list = new List<System.Web.UI.WebControls.WebParts.WebPart>();
				foreach (System.Web.UI.WebControls.WebParts.WebPart webPart in sPLimitedWebPartManager.WebParts)
				{
					if (webPart.GetType().ToString() == "Microsoft.SharePoint.Portal.WebControls.WhoCanSeeThisWebPart" || webPart.GetType().ToString() == "Microsoft.SharePoint.WebPartPages.ErrorWebPart")
					{
						list.Add(webPart);
					}
				}
				foreach (System.Web.UI.WebControls.WebParts.WebPart item in list)
				{
					ULS.SendTraceTag(2451283u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteFeedFeatureReceiver: Deleting WhoCanSeeThis webpart from newsfeed.aspx.");
					sPLimitedWebPartManager.DeleteWebPart(item);
				}
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(2451284u, ULSCat.msoulscat_SPS_UserProfiles, ex, "SiteFeedFeatureReceiver: exception thrown while trying to remove WhoCanSeeThis webpart.");
				throw;
			}
			finally
			{
				file.CheckIn(string.Empty);
			}
			ULS.SendTraceTag(2451285u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteFeedFeatureReceiver: Successfully removed WhoCanSeeThis webpart from newsfeed.aspx.");
		}
		else
		{
			ULS.SendTraceTag(2451286u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteFeedFeatureReceiver: Could not find newsfeed.aspx.");
		}
		SiteFeed_RemoveWhoCanSeeThisWebpartFromWebpartCatalog(web);
	}

	private static void SiteFeed_RemoveWhoCanSeeThisWebpartFromWebpartCatalog(SPWeb web)
	{
		if (web == null)
		{
			return;
		}
		ULS.SendTraceTag(2451287u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteFeedFeatureReceiver: Start removing WhoCanSeeThis from webpart catalog on site {0}.", web.Url);
		SPDocumentLibrary sPDocumentLibrary = null;
		try
		{
			sPDocumentLibrary = (SPDocumentLibrary)web.GetCatalog(SPListTemplateType.WebPartCatalog);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(2451288u, ULSCat.msoulscat_SPS_UserProfiles, ex, "SiteFeedFeatureReceiver: Error fetching the webpart catalog on web {0} : {1}.", web.Url, ex.ToString());
		}
		if (sPDocumentLibrary != null)
		{
			List<SPListItem> list = new List<SPListItem>();
			try
			{
				SPQuery sPQuery = new SPQuery();
				sPQuery.Query = "<Where><Eq><FieldRef Name=\"BaseName\"/><Value Type=\"Text\">WhoCanSeeThis.dwp</Value></Eq></Where>";
				foreach (SPListItem item in sPDocumentLibrary.GetItems(sPQuery))
				{
					list.Add(item);
				}
				foreach (SPListItem item2 in list)
				{
					item2.Delete();
				}
			}
			catch (Exception ex2)
			{
				ULS.SendExceptionTag(2451289u, ULSCat.msoulscat_SPS_UserProfiles, ex2, "SiteFeedFeatureReceiver: Error deleting the WhoCanSeeThis webpart from the catalog on site {0} : {1}.", web.Url, ex2.ToString());
			}
		}
		ULS.SendTraceTag(2451290u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SiteFeedFeatureReceiver: End removing WhoCanSeeThis from webpart catalog on site {0}.", web.Url);
	}

	private static void UpdateWikiHomePage(SPWeb web)
	{
		SPList sPList = web.Lists.EnsureSitePagesLibrary();
		if (sPList != null)
		{
			ULS.SendTraceTag(2425485u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SiteFeedFeatureReceiver: Updating the home page with Site Feed webpart.");
			string localizedString = SPUtility.GetLocalizedString("$Resources:core,WikiPageHomePageName;", "core", web.Language);
			string text = sPList.RootFolder.ServerRelativeUrl + '/' + localizedString + ".aspx";
			SPFile sPFile = web.GetFile(text);
			if (!sPFile.Exists)
			{
				ULS.SendTraceTag(2425486u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SiteFeedFeatureReceiver: " + text + " does not exist. Will create a new one.");
				sPFile = SPUtility.CreateNewWikiPage(sPList, text);
			}
			SPUtility.ProvisionWikiPageHomePageWithSiteFeed(sPFile, CreateNewSiteFeedWebPart());
			ULS.SendTraceTag(2425487u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SiteFeedFeatureReceiver: Successfully updated the home page with Site Feed webpart.");
		}
		else
		{
			ULS.SendTraceTag(2425488u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SiteFeedFeatureReceiver: Cannot update home page with Site Feed webpart due to missing Site Pages Library.");
		}
	}

	internal static SiteFeedWebPart CreateNewSiteFeedWebPart()
	{
		SiteFeedWebPart siteFeedWebPart = new SiteFeedWebPart();
		siteFeedWebPart.ChromeType = PartChromeType.None;
		siteFeedWebPart.Title = "$Resources:spscore,SiteFeed_WebPart_Title;";
		siteFeedWebPart.Description = "$Resources:spscore,SiteFeed_WebPart_Description;";
		return siteFeedWebPart;
	}

	private static string GetNavigationStructureFilePath(SPFeatureReceiverProperties properties)
	{
		string value = properties.Feature.Properties["NavigationStructure"].Value;
		return Path.Combine(properties.Definition.RootDirectory, value);
	}

	private static XmlDocument ParseNavigationStructureFile(string filePath)
	{
		XmlReader reader = XmlReader.Create(filePath, null);
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.Load(reader);
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xmlDocument.NameTable);
		xmlNamespaceManager.AddNamespace(string.Empty, "http://schemas.microsoft.com/sharepoint/");
		return xmlDocument;
	}

	private static XmlNode GetNavBarNode(XmlDocument nav)
	{
		if (nav.FirstChild.FirstChild.ChildNodes.Count != 1)
		{
			throw new InvalidDataException("Unexpected number of NavBar elements.");
		}
		return nav.FirstChild.FirstChild.ChildNodes[0];
	}

	private static void AddNavBar(string filePath, SPWeb web)
	{
		if (web.Navigation == null || web.Navigation.QuickLaunch == null)
		{
			return;
		}
		XmlDocument nav = ParseNavigationStructureFile(filePath);
		XmlNode navBarNode = GetNavBarNode(nav);
		string value = navBarNode.Attributes["Url"].Value;
		foreach (SPNavigationNode item in web.Navigation.QuickLaunch)
		{
			if (item.Url.EndsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				return;
			}
		}
		string value2 = navBarNode.Attributes["Name"].Value;
		SPNavigationNode node = new SPNavigationNode(value2, value, isExternal: false);
		web.Navigation.QuickLaunch.AddAsLast(node);
		web.Update();
	}

	private static void RemoveNavBar(string filePath, SPWeb web)
	{
		if (web.Navigation == null || web.Navigation.QuickLaunch == null)
		{
			return;
		}
		XmlDocument nav = ParseNavigationStructureFile(filePath);
		XmlNode navBarNode = GetNavBarNode(nav);
		string value = navBarNode.Attributes["Url"].Value;
		foreach (SPNavigationNode item in web.Navigation.QuickLaunch)
		{
			if (item.Url.EndsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				web.Navigation.QuickLaunch.Delete(item);
				web.Update();
				break;
			}
		}
	}
}
