using System;
using System.Collections;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents Variation Label objects that are managed from the "/_layouts/VariationLabels.aspx" page.</summary>
[ClientCallableType(ServerTypeId = "fd2e4d24-40a9-4e14-9233-05afe7bca149", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class VariationLabel
{
	internal enum HierarchyCreation
	{
		RootSitesOnly,
		SitesOnly,
		SitesAndPages
	}

	internal const string VariationsLabelDeletingPropertyName = "LabelIsPendingDeletion";

	internal const string VariationsLabelOwnerPropertyName = "LabelOwner";

	internal const char LoginNameSeparator = ',';

	internal const char EmailSeparator = ';';

	private Guid itemUniqueId;

	private int itemID;

	private string title;

	private string displayname;

	private string topWebUrl;

	private string language;

	private string locale;

	private bool isSource;

	private HierarchyCreation hierarchyCreationMode;

	private bool isHierarchyCreated;

	private string ownerCollection;

	private bool notifyOnUpdate;

	private TranslationSettings translationSettings;

	private bool isPendingDeletion;

	internal bool IsPendingDeletion => isPendingDeletion;

	internal bool NotifyOnUpdate => notifyOnUpdate;

	internal Guid ItemUniqueId => itemUniqueId;

	internal TranslationSettings TranslationSettings => translationSettings;

	/// <summary>Returns the title of the Variation Label, which is the unique string identifier of the label.</summary>
	/// <returns>The unique name of the Variation Label.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public string Title => title;

	/// <summary>Returns the URL of the top Publishing Web of the variation hierarchy of this label.</summary>
	/// <returns>URL of the top Publishing Web of the variation hierarchy of this label.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public string TopWebUrl
	{
		get
		{
			if (string.IsNullOrEmpty(topWebUrl))
			{
				return null;
			}
			return topWebUrl;
		}
	}

	/// <summary>Returns the user interface (UI) display name of the label.</summary>
	/// <returns>UI display name of the Label.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public string DisplayName
	{
		get
		{
			if (!string.IsNullOrEmpty(displayname))
			{
				return displayname;
			}
			return Title;
		}
	}

	/// <summary>Returns the Language of the Variation Label.</summary>
	/// <returns>The Language value of the Variation Label, in the format "languagecode2-country/regioncode2" that follows the RFC 1766 standard, where "languagecode2" is a lowercase two-letter code derived from ISO 639-1 and "country/regioncode2" is an uppercase two-letter code derived from ISO 3166. The value can be used to instantiate System.Globalization.CultureInfo objects by name.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public string Language
	{
		get
		{
			if (string.IsNullOrEmpty(language))
			{
				return null;
			}
			return language;
		}
	}

	/// <summary>Returns the Locale of the Variation Label.</summary>
	/// <returns>String value of the Locale of the Variation Label, in the format of the locale identifier number that can be used to instantiate System.Globalization.CultureInfo objects by culture identifier.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public string Locale => locale;

	/// <summary>Determines whether the Variation Label is set as the source label.</summary>
	/// <returns>Boolean value that indicates whether this is a source Variation Label.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public bool IsSource => isSource;

	internal HierarchyCreation HierarchyCreationMode => hierarchyCreationMode;

	internal bool IsHierarchyCreated => isHierarchyCreated;

	internal int BackingItemID => itemID;

	internal string Owners => ownerCollection;

	internal static bool IsMarkedAsPendingDeletion(SPListItem labelItem)
	{
		return labelItem.Properties.ContainsKey("LabelIsPendingDeletion");
	}

	internal static void MarkAsPendingDeletion(SPListItem labelItem)
	{
		if (!IsMarkedAsPendingDeletion(labelItem))
		{
			labelItem.Properties.Add("LabelIsPendingDeletion", "1");
			labelItem.SystemUpdate();
		}
	}

	internal static HierarchyCreation GetHierarchyCreationFromString(string hierarchyCreationModeString)
	{
		if (string.CompareOrdinal(hierarchyCreationModeString, "Root Sites Only") == 0)
		{
			return HierarchyCreation.RootSitesOnly;
		}
		if (string.CompareOrdinal(hierarchyCreationModeString, "Publishing Sites Only") == 0)
		{
			return HierarchyCreation.SitesOnly;
		}
		return HierarchyCreation.SitesAndPages;
	}

	internal static string GetHierarchyCreationStringFromMode(HierarchyCreation hierarchyCreationMode)
	{
		return hierarchyCreationMode switch
		{
			HierarchyCreation.RootSitesOnly => "Root Sites Only", 
			HierarchyCreation.SitesOnly => "Publishing Sites Only", 
			_ => "Publishing Sites and All Pages", 
		};
	}

	private VariationLabel(SPListItem item, string title, string topWebUrl, string displayName, string language, string locale, bool isSource, HierarchyCreation hierarchyCreationMode, bool isHierarchyCreated, string ownerCollection)
	{
		itemUniqueId = item.UniqueId;
		itemID = item.ID;
		this.title = title;
		displayname = displayName;
		this.topWebUrl = topWebUrl;
		this.language = language;
		this.locale = locale;
		this.isSource = isSource;
		this.hierarchyCreationMode = hierarchyCreationMode;
		this.isHierarchyCreated = isHierarchyCreated;
		try
		{
			notifyOnUpdate = CommonUtilities.GetBoolProperty(item["NotificationMode"], defaultVal: true);
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(1110611u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "The NotifyOnUpdate field was not found on the variation labels list. Assuming O14 Mode and skipping: {0}", ex.Message);
		}
		translationSettings = TranslationSettings.GenerateTranslationSettings(item);
		this.ownerCollection = ownerCollection;
		isPendingDeletion = IsMarkedAsPendingDeletion(item);
	}

	internal string GetOwnerEmails(SPWeb web)
	{
		if (string.IsNullOrEmpty(Owners))
		{
			return string.Empty;
		}
		string[] array = Owners.Split(',');
		StringBuilder stringBuilder = new StringBuilder();
		string[] array2 = array;
		foreach (string text in array2)
		{
			try
			{
				SPUser sPUser = web.AllUsers[text];
				if (sPUser != null)
				{
					stringBuilder.Append(sPUser.Email);
					stringBuilder.Append(';');
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(860449u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "label owner {0} was not found in {1}: {2}", text, web.Url, ex.Message);
			}
		}
		if (stringBuilder.Length > 0)
		{
			stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
		}
		return stringBuilder.ToString();
	}

	internal bool IsEqual(VariationLabel compareTo)
	{
		if (compareTo != null)
		{
			return TopWebUrl == compareTo.TopWebUrl;
		}
		return false;
	}

	internal static SPListItem GetVariationLabelItem(VariationSettings variationSettings, string label)
	{
		SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "Title", SPFieldType.Text, label);
		camlQuery.RowLimit = 2u;
		SPListItemCollection items = variationSettings.VariationLabelsList.GetItems(camlQuery);
		if (items.Count == 0)
		{
			return null;
		}
		return items[0];
	}

	internal static VariationLabel GetVariationLabel(VariationSettings variationSettings, string label)
	{
		SPListItem variationLabelItem = GetVariationLabelItem(variationSettings, label);
		if (variationLabelItem == null)
		{
			return null;
		}
		return GetVariationLabel(variationLabelItem);
	}

	internal static VariationLabel GetVariationLabel(CachedVariationSettings variationSettings, string label)
	{
		Hashtable allLabels = variationSettings.AllLabels;
		return allLabels[label] as VariationLabel;
	}

	internal static VariationLabel GetVariationLabel(SPListItem item)
	{
		string text = (string)item[SPBuiltInFieldId.Title];
		string displayName = (string)item["Flag Control Display Name"];
		string urlProperty = CommonUtilities.GetUrlProperty(item, "Top Web URL");
		string text2 = (string)item["Language"];
		string text3 = (string)item["Locale"];
		bool boolProperty = CommonUtilities.GetBoolProperty(item["Is Source"], defaultVal: false);
		string hierarchyCreationModeString = (string)item["Hierarchy Creation Mode"];
		HierarchyCreation hierarchyCreationFromString = GetHierarchyCreationFromString(hierarchyCreationModeString);
		bool boolProperty2 = CommonUtilities.GetBoolProperty(item["Hierarchy Is Created"], defaultVal: false);
		string text4 = null;
		if (item.Properties.ContainsKey("LabelOwner"))
		{
			text4 = item.Properties["LabelOwner"] as string;
		}
		return new VariationLabel(item, text, urlProperty, displayName, text2, text3, boolProperty, hierarchyCreationFromString, boolProperty2, text4);
	}

	internal void Update(PublishingWeb topPublishingWeb, SPWeb rootWeb, bool markHierarchyAsCreated)
	{
		string serverRelativeUrl = topPublishingWeb.Web.ServerRelativeUrl;
		ULS.SendTraceTag(1651914100u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "VariationLabel.Label, Title = {0}, newAreaServerRelativeUrl = {1}", Title, serverRelativeUrl);
		SPList variationLabelsList = CachedVariationSettings.GetVariationLabelsList(rootWeb);
		SPListItem itemByUniqueId = variationLabelsList.GetItemByUniqueId(itemUniqueId);
		bool allowUnsafeUpdates = false;
		try
		{
			allowUnsafeUpdates = itemByUniqueId.Web.AllowUnsafeUpdates;
			itemByUniqueId.Web.AllowUnsafeUpdates = true;
			itemByUniqueId["Top Web URL"] = serverRelativeUrl;
			if (markHierarchyAsCreated)
			{
				itemByUniqueId["Hierarchy Is Created"] = true;
			}
			itemByUniqueId.SystemUpdate();
			topWebUrl = CommonUtilities.GetUrlProperty(itemByUniqueId, "Top Web URL");
			isHierarchyCreated = markHierarchyAsCreated;
		}
		finally
		{
			itemByUniqueId.Web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	internal void MarkHierarchyIsCreated(SPWeb rootWeb, IVariationsLog lroLogger)
	{
		SPList variationLabelsList = CachedVariationSettings.GetVariationLabelsList(rootWeb);
		SPListItem itemByUniqueId = variationLabelsList.GetItemByUniqueId(itemUniqueId);
		bool allowUnsafeUpdates = false;
		try
		{
			allowUnsafeUpdates = itemByUniqueId.Web.AllowUnsafeUpdates;
			itemByUniqueId.Web.AllowUnsafeUpdates = true;
			itemByUniqueId["Hierarchy Is Created"] = true;
			itemByUniqueId.SystemUpdate();
			isHierarchyCreated = true;
			if (lroLogger.TypeOfOperation != LongRunningOperationJob.OperationType.VariationCreateHierarchies)
			{
				IVariationsLog variationsLog = VariationsLogFactory.CreateLogger(Microsoft.SharePoint.Publishing.Internal.Resources.GetString("VariationsCreateHierarchiesBackgroundJobTitle"), LongRunningOperationJob.OperationType.VariationCreateHierarchies, rootWeb);
				variationsLog.AddSuccess(Microsoft.SharePoint.Publishing.Internal.Resources.GetFormattedString("VariationCreateHierarchyLabelCompleted15", Title, topWebUrl));
				variationsLog.CloseSiteAndWeb();
			}
			else
			{
				lroLogger.AddSuccess(Microsoft.SharePoint.Publishing.Internal.Resources.GetFormattedString("VariationLabelSpawnCompleted", Title));
			}
		}
		finally
		{
			itemByUniqueId.Web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	internal void MarkHierarchyAsCreatedIfComplete(SPSite rootSite, SPWeb rootWeb, IVariationsLog lroLogger)
	{
		if (RelationshipListUtility.CreateHierarchyComplete(rootSite, ItemUniqueId))
		{
			VariationSettings.bihConsumer.BehaveAndThrow("VariationsList_CreateMultiLingualVariations_BeforeMarkingLabelCompletion", new SPException());
			MarkHierarchyIsCreated(rootWeb, lroLogger);
		}
	}
}
