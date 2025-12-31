using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;

internal class SPCorporateCatalogUpgrader
{
	private const string AppSubtypeQueryFormat = "<Where>\r\n                <And>\r\n                    <Eq><FieldRef ID='{0}'/><Value Type='Integer'>{1}</Value></Eq>\r\n                    <Eq><FieldRef ID='{2}'/><Value Type='Boolean'>1</Value></Eq>\r\n                </And>\r\n            </Where>\r\n            <OrderBy Override='TRUE' UseIndexForOrderBy='TRUE' />";

	private const uint MaxItemsPerQuery = 100u;

	private SPList corporateCatalog;

	private SPLog log;

	internal SPCorporateCatalogUpgrader(SPList corporateCatalog, SPLog log)
		: this(corporateCatalog, validateListTemplate: true, log)
	{
	}

	internal SPCorporateCatalogUpgrader(SPList corporateCatalog, bool validateListTemplate, SPLog log)
	{
		if (corporateCatalog == null)
		{
			throw new ArgumentNullException("corporateCatalog");
		}
		if (log == null)
		{
			throw new ArgumentNullException("log");
		}
		this.log = log;
		if (validateListTemplate && corporateCatalog.TemplateFeatureId != GuidConstants.CorporateCatalogFeatureID)
		{
			this.log.ErrorTag(2474061u, "List {0} was not created from the Corporate Catalog list template", corporateCatalog.Title);
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_ListMustBeCorporateCatalog"));
		}
		this.corporateCatalog = corporateCatalog;
	}

	internal void UpdateViewFields(int baseViewID, IList<string> viewFieldsToBeRemoved, IList<string> viewFieldsToBeAdded)
	{
		SPCorporateCuratedGalleryHelper.UpdateViewFields(corporateCatalog, baseViewID, viewFieldsToBeRemoved, viewFieldsToBeAdded, log);
	}

	internal void EnsureDisabledContentView()
	{
		EnsureView(11, "$Resources:core,Marketplace_CorporateCatalog_DisabledContentView;", "<Where><Or><Eq><FieldRef Name=\"IsValidAppPackage\" /><Value Type=\"Boolean\">0</Value></Eq><Eq><FieldRef Name=\"IsAppPackageEnabled\" /><Value Type=\"Boolean\">0</Value></Eq></Or></Where>", "Title", "AppVersion", "Edit", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Modified", "IsAppPackageEnabled", "IsValidAppPackage", "FileLeafRef");
	}

	internal void EnsureView(int baseViewID, string viewName, string viewQuery, params string[] viewFields)
	{
		IList<SPView> viewsByBaseViewId = GetViewsByBaseViewId(corporateCatalog.Views, baseViewID);
		if (viewsByBaseViewId.Count != 0)
		{
			return;
		}
		log.InfoTag(2474062u, "Creating view with base view ID {0} for App Catalog on site {1}", baseViewID, corporateCatalog.ParentWebUrl);
		Dictionary<Guid, SPView> dictionary = new Dictionary<Guid, SPView>();
		foreach (SPView view in corporateCatalog.Views)
		{
			dictionary.Add(view.ID, view);
		}
		try
		{
			StringCollection stringCollection = new StringCollection();
			foreach (string value in viewFields)
			{
				stringCollection.Add(value);
			}
			corporateCatalog.Views.Add(viewName, stringCollection, viewQuery, null, null, 30u, bPaged: true, bMakeViewDefault: false, SPViewCollection.SPViewType.Html, bPersonalView: false, baseViewID);
			corporateCatalog.Update();
			log.InfoTag(2474063u, "Successfully created a view with base view ID {0} for App Catalog on site {1}", baseViewID, corporateCatalog.ParentWebUrl);
		}
		catch (Exception exception)
		{
			log.ErrorTag(2474064u, "Failed to create a view with base view ID {0} for App Catalog on site {1}.", exception, baseViewID, corporateCatalog.ParentWebUrl);
			foreach (SPView view2 in corporateCatalog.Views)
			{
				if (!dictionary.ContainsKey(view2.ID))
				{
					log.ErrorTag(2474065u, "Removing the view with ID {0} from App Catalog", view2.ID);
					corporateCatalog.Views.Delete(view2.ID);
					corporateCatalog.Update();
					log.InfoTag(2474066u, "Successfully removed the view with ID {0}", view2.ID);
					break;
				}
			}
			throw;
		}
	}

	internal void UpdateAllContentViews()
	{
		string[] viewFieldsToBeRemoved = new string[10] { "DocIcon", "LinkFilename", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Title", "AppVersion", "Modified", "Editor", "DownloadStatus" };
		string[] viewFieldsToBeAdded = new string[11]
		{
			"DocIcon", "LinkFilename", "Title", "AppVersion", "Edit", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Modified", "IsAppPackageEnabled",
			"FileLeafRef"
		};
		UpdateViewFields(1, viewFieldsToBeRemoved, viewFieldsToBeAdded);
	}

	internal void UpdateFeaturedViews()
	{
		string[] viewFieldsToBeRemoved = new string[8] { "DocIcon", "LinkFilename", "AppProductID", "AppMetadataLocale", "Title", "AppVersion", "AppShortDescription", "IsAppPackageEnabled" };
		string[] viewFieldsToBeAdded = new string[11]
		{
			"DocIcon", "LinkFilename", "Title", "AppVersion", "Edit", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Modified", "IsAppPackageEnabled",
			"FileLeafRef"
		};
		UpdateViewFields(10, viewFieldsToBeRemoved, viewFieldsToBeAdded);
	}

	internal void EnsureFieldsAndViews()
	{
		UpdateAllContentViews();
		UpdateFeaturedViews();
		EnsureDisabledContentView();
	}

	internal IList<SPView> GetViewsByBaseViewId(SPViewCollection views, int baseViewId)
	{
		string b = string.Format(CultureInfo.InvariantCulture, "{0}", new object[1] { baseViewId });
		List<SPView> list = new List<SPView>();
		foreach (SPView view in views)
		{
			if (string.Equals(view.BaseViewID, b, StringComparison.OrdinalIgnoreCase))
			{
				log.InfoTag(2474067u, "Found View ID={0} with base view ID {1}", view.ID, baseViewId);
				list.Add(view);
			}
		}
		return list;
	}

	internal void EnsureDocIconAndLinkFilenameInViews()
	{
		UpdateViewFields(1, new string[9] { "Title", "AppVersion", "Edit", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Modified", "IsAppPackageEnabled", "FileLeafRef" }, new string[10] { "DocIcon", "Title", "LinkFilename", "AppVersion", "Edit", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Modified", "IsAppPackageEnabled" });
		UpdateViewFields(10, new string[9] { "Title", "AppVersion", "Edit", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Modified", "IsAppPackageEnabled", "FileLeafRef" }, new string[10] { "DocIcon", "Title", "LinkFilename", "AppVersion", "Edit", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Modified", "IsAppPackageEnabled" });
		UpdateViewFields(11, new string[10] { "Title", "AppVersion", "Edit", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Modified", "IsAppPackageEnabled", "IsValidAppPackage", "FileLeafRef" }, new string[11]
		{
			"DocIcon", "Title", "LinkFilename", "AppVersion", "Edit", "AppProductID", "AppMetadataLocale", "IsDefaultAppMetadataLocale", "Modified", "IsAppPackageEnabled",
			"IsValidAppPackage"
		});
	}

	internal void UpdateAppSubtype()
	{
		string query = string.Format(CultureInfo.InvariantCulture, "<Where>\r\n                <And>\r\n                    <Eq><FieldRef ID='{0}'/><Value Type='Integer'>{1}</Value></Eq>\r\n                    <Eq><FieldRef ID='{2}'/><Value Type='Boolean'>1</Value></Eq>\r\n                </And>\r\n            </Where>\r\n            <OrderBy Override='TRUE' UseIndexForOrderBy='TRUE' />", new object[3]
		{
			GuidConstants.AppSubtypeIDFieldID,
			1,
			GuidConstants.IsValidAppPackageFieldID
		});
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = query;
		sPQuery.ViewFields = string.Format(CultureInfo.InvariantCulture, "<FieldRef Name='{0}' />", new object[1] { "AppSubtypeID" });
		sPQuery.RowLimit = corporateCatalog.ParentWeb.Site.WebApplication.MaxItemsPerThrottledOperation;
		if (sPQuery.RowLimit > 100)
		{
			sPQuery.RowLimit = 100u;
		}
		do
		{
			SPListItemCollection items = corporateCatalog.GetItems(sPQuery);
			int count = items.Count;
			for (int i = 0; i < count; i++)
			{
				SPListItem sPListItem = items[i];
				sPListItem[GuidConstants.AppSubtypeIDFieldID] = 16;
				sPListItem.SystemUpdate();
			}
			sPQuery.ListItemCollectionPosition = items.ListItemCollectionPosition;
		}
		while (sPQuery.ListItemCollectionPosition != null);
	}

	internal void UpdateViewScope()
	{
		int count = corporateCatalog.Views.Count;
		string text = 11.ToString(CultureInfo.InvariantCulture);
		string text2 = 10.ToString(CultureInfo.InvariantCulture);
		for (int i = 0; i < count; i++)
		{
			string text3 = string.Empty;
			try
			{
				SPView sPView = corporateCatalog.Views[i];
				text3 = sPView.Title;
				log.InfoTag(2474068u, "Updating view {0}", text3);
				if (string.Equals(sPView.BaseViewID, text, StringComparison.Ordinal) || string.Equals(sPView.BaseViewID, text2, StringComparison.Ordinal))
				{
					if (sPView.Scope != SPViewScope.Recursive)
					{
						sPView.Scope = SPViewScope.Recursive;
						sPView.Update();
						log.InfoTag(2474069u, "Successfully updated view {0}.", text3);
					}
					else
					{
						log.InfoTag(2474070u, "The scope of view {0} is already recursive. Skip.", text3);
					}
				}
			}
			catch (Exception exception)
			{
				if (MarketplaceUtilities.IsCriticalException(exception))
				{
					log.ErrorTag(2474071u, "Failed to update view {0}.", exception, text3);
					throw;
				}
				log.WarningTag(2474072u, "Not able to update view {0}. Skip it.", exception, text3);
			}
		}
		log.InfoTag(2474073u, "Successfully updated all views with base view ID {0} or {1} for {2} on site {3}", text, text2, corporateCatalog.Title, corporateCatalog.ParentWebUrl);
	}

	internal void EnsureIsValidAppPackageFieldInViews()
	{
		UpdateViewFields(1, new string[0], new string[1] { "IsValidAppPackage" });
	}
}
