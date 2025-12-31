using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.Upgrade;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Publishing;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class ProductCatalogResourcesFeatureHandler : SPFeatureReceiver
{
	private const string ProductCatalogItemCategoryInternalName = "ProductCatalogItemCategory";

	private const string ProductCatalogGroupNumberInternalName = "ProductCatalogGroupNumber";

	private const string ProductCatalogItemNumberInternalName = "ProductCatalogItemNumber";

	private const string ItemTaxonomyFieldGuidString = "B8A200AF-5C4B-422e-95D4-3A12BBEF493F";

	private const string UseForFacetedNavigation = "_Sys_Facet_IsFacetedTermSet";

	private const string MakeSiteColumnsIndexed = "MakeSiteColumnsIndexed";

	private static Guid itemTaxonomyFieldGuid = new Guid("B8A200AF-5C4B-422e-95D4-3A12BBEF493F");

	private static void AddFieldToProductContentType(SPWeb rootWeb, TaxonomyField taxonomyField, SPContentTypeId contentTypeId)
	{
		SPContentType sPContentType = rootWeb.ContentTypes[contentTypeId];
		if (sPContentType == null)
		{
			string formattedString = Resources.GetFormattedString("ContentTypeNotFoundInWeb", WssContentTypeId.ProductCatalogBase.ToString(), rootWeb.Url);
			ULS.SendTraceTag(591320u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, formattedString);
			throw new SPException(formattedString);
		}
		SPFieldLink fieldLink = new SPFieldLink(taxonomyField);
		try
		{
			sPContentType.FieldLinks.Add(fieldLink);
			sPContentType.Update();
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(591321u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, ex.Message);
			throw;
		}
	}

	private static void AddUserAsGroupManager(SPUser user, Group siteLocalGroup)
	{
		if (user == null || siteLocalGroup == null)
		{
			return;
		}
		try
		{
			siteLocalGroup.AddGroupManager(user.LoginName);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(82008u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Unable to add site collection administrator '{0}' as group manager to group '{1}'. Exception is {2}", user.LoginName, siteLocalGroup.Name, ex.Message);
		}
	}

	private static void ConnectTaxonomyFieldWithTermSet(TaxonomyField taxonomyField, TermStore termStore, TermSet termSet)
	{
		taxonomyField.TermSetId = termSet?.Id ?? Guid.Empty;
		taxonomyField.SspId = termStore?.Id ?? Guid.Empty;
		taxonomyField.IsPathRendered = false;
		taxonomyField.Open = true;
		taxonomyField.ShowInEditForm = true;
		taxonomyField.AllowMultipleValues = false;
		taxonomyField.CreateValuesInEditForm = false;
		taxonomyField.Update();
	}

	internal static string CreateFieldXml(string displayName, string description, string groupName, string staticName, string internalName, string fieldGuid, string type)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Field");
		xmlElement.SetAttribute("Type", type);
		xmlElement.SetAttribute("DisplayName", displayName);
		xmlElement.SetAttribute("StaticName", staticName);
		xmlElement.SetAttribute("Name", internalName);
		xmlElement.SetAttribute("ID", fieldGuid);
		xmlElement.SetAttribute("Group", groupName);
		xmlElement.SetAttribute("Description", description);
		return xmlElement.OuterXml;
	}

	private static TermSet CreateTermSetForGroup(Group siteLocalGroup)
	{
		TermSet termSetFromGroup = GetTermSetFromGroup(Resources.GetString("IBPCProductsTermSetName"), siteLocalGroup);
		termSetFromGroup.IsOpenForTermCreation = false;
		termSetFromGroup.SetCustomProperty("_Sys_Facet_IsFacetedTermSet", "True");
		return termSetFromGroup;
	}

	private static TermSet CreateTermSet(Group siteLocalGroup, string termSetName)
	{
		try
		{
			return siteLocalGroup.CreateTermSet(termSetName);
		}
		catch (Exception ex)
		{
			if (ex is ArgumentNullException || ex is ArgumentException)
			{
				ULS.SendTraceTag(82010u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Unable to create a term set with name '{0}'. Name is either empty or illegal.", termSetName);
				return null;
			}
			ULS.SendTraceTag(82011u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Unable to create a term set with name '{0}'. Exception is: {1}", termSetName, ex.Message);
			throw;
		}
	}

	private static void DeleteTermSet(TermSet termSet)
	{
		try
		{
			termSet.Delete();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(311361u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Unable to delete term set with name '{0}'. Exception is: {1}", termSet.Name, ex.Message);
			throw;
		}
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		SPSite site = properties.Feature.Parent as SPSite;
		CommonUtilities.ConfirmNotNull(site, "site");
		ULS.SendTraceTag(82012u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Product Catalog Resources Feature activation event handled.");
		if (!CommonUtilities.DoesFieldExists(site.RootWeb.Fields, itemTaxonomyFieldGuid))
		{
			site.RootWeb.Fields.AddFieldAsXml(CreateFieldXml("$Resources:cmscore,ib_pc_column_itemcategory;", "$Resources:cmscore,ib_pc_column_itemcategory_description;", "$Resources:cmscore,ib_pc_group_productcatalogcolumns;", "ProductCatalogItemCategory", "ProductCatalogItemCategory", "B8A200AF-5C4B-422e-95D4-3A12BBEF493F", "TaxonomyFieldType"));
		}
		if (!CommonUtilities.DoesFieldExists(site.RootWeb.Fields, itemTaxonomyFieldGuid))
		{
			string formattedString = Resources.GetFormattedString("IBPCFieldNotFoundInWeb", "B8A200AF-5C4B-422e-95D4-3A12BBEF493F", site.RootWeb.Url);
			ULS.SendTraceTag(591322u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, formattedString);
			throw new SPException(formattedString);
		}
		TaxonomySession taxonomySession = TaxonomyNavigation.CreateTaxonomySessionForEdit(site.RootWeb);
		if (taxonomySession.DefaultSiteCollectionTermStore == null)
		{
			ULS.SendTraceTag(82013u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Failed to add term set {0}. Unable to fetch the Term Store of the Site Collection", Resources.GetString("IBPCProductsTermSetName"));
			return;
		}
		Group siteLocalGroup = taxonomySession.DefaultSiteCollectionTermStore.GetSiteCollectionGroup(site);
		TaxonomyField taxonomyField = site.RootWeb.Fields[itemTaxonomyFieldGuid] as TaxonomyField;
		taxonomyField.ShowInViewForms = true;
		taxonomyField.ShowInDisplayForm = true;
		taxonomyField.ShowInEditForm = true;
		taxonomyField.ShowInNewForm = true;
		AddFieldToProductContentType(site.RootWeb, taxonomyField, WssContentTypeId.ProductCatalogBase);
		AddFieldToProductContentType(site.RootWeb, taxonomyField, WssContentTypeId.ProductCatalogWithImage);
		if (!taxonomyField.IsTermSetValid)
		{
			CmsSecurityUtilities.RunWithWebCulture(site.RootWeb, delegate
			{
				TermSet termSet = CreateTermSetForGroup(siteLocalGroup);
				AddUserAsGroupManager(site.Owner, siteLocalGroup);
				AddUserAsGroupManager(site.SecondaryContact, siteLocalGroup);
				SetTermSetOwner(site.Owner, termSet);
				taxonomySession.DefaultSiteCollectionTermStore.CommitAll();
				ConnectTaxonomyFieldWithTermSet(taxonomyField, taxonomySession.DefaultSiteCollectionTermStore, termSet);
			});
		}
		TermSet termSetFromGroup = GetTermSetFromGroup(Resources.GetString("WikiPageCategoriesTermSetName"), siteLocalGroup, createTermSetIfNotExists: false);
		if (termSetFromGroup != null)
		{
			DeleteTermSet(termSetFromGroup);
			taxonomySession.DefaultSiteCollectionTermStore.CommitAll();
		}
		site.RootWeb.AllowAutomaticASPXPageIndexing = false;
		site.RootWeb.ASPXPageIndexMode = WebASPXPageIndexMode.Never;
		site.RootWeb.Update();
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(82014u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Product Catalog Resources Feature deactivation event handled.");
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(82015u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Product Catalog Resources features installing.");
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(82016u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Product Catalog Resources features uninstalling.");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		CommonUtilities.ConfirmNotNull(upgradeActionName, "upgradeActionName");
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		if (properties.Feature.Parent is SPSite { RootWeb: var rootWeb })
		{
			SPLog instance = SPLog.GetInstance(typeof(ProductCatalogResourcesFeatureHandler));
			string text;
			if ((text = upgradeActionName) != null && text == "MakeSiteColumnsIndexed")
			{
				MakeFieldsIndexed(instance, rootWeb);
			}
		}
	}

	private static void MakeFieldsIndexed(SPLog log, SPWeb rootWeb)
	{
		log.Info("Begin: Make SPFields {0} and {1} in web at {2} indexed.", "ProductCatalogItemNumber", "ProductCatalogGroupNumber", rootWeb.Url);
		MakeFieldIndexed("ProductCatalogGroupNumber", rootWeb, log);
		MakeFieldIndexed("ProductCatalogItemNumber", rootWeb, log);
		log.Info("End: Make SPFields {0} and {1} in web at {2} indexed.", "ProductCatalogItemNumber", "ProductCatalogGroupNumber", rootWeb.Url);
	}

	private static void MakeFieldIndexed(string internalName, SPWeb web, SPLog log)
	{
		SPField sPField = BaseUpgradeAction.TryGetField(log, web.Fields, internalName);
		if (sPField != null && !sPField.Indexed)
		{
			try
			{
				log.Info("{0}.Indexed is false. Setting it to true.", internalName);
				sPField.Indexed = true;
				sPField.Update(pushChangesToLists: false);
				log.Info("{0.Indexed is now set to true.", internalName);
			}
			catch (Exception ex)
			{
				log.Warning("Error making field {0} indexed: {1}", internalName, ex);
			}
		}
	}

	private static TermSet GetTermSetFromGroup(string termSetName, Group siteLocalGroup, bool createTermSetIfNotExists = true)
	{
		foreach (TermSet termSet in siteLocalGroup.TermSets)
		{
			if (termSet.Name.Equals(termSetName, StringComparison.OrdinalIgnoreCase))
			{
				return termSet;
			}
		}
		if (!createTermSetIfNotExists)
		{
			return null;
		}
		return CreateTermSet(siteLocalGroup, termSetName);
	}

	private static void SetTermSetOwner(SPUser user, TermSet productCategoryTermSet)
	{
		if (user == null || productCategoryTermSet == null)
		{
			ULS.SendTraceTag(82017u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Unable to set term set owner on OOB term set. The user or term set is null. Term set owner will be the central admin user.");
			return;
		}
		try
		{
			productCategoryTermSet.Owner = user.LoginName;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(82018u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Unable to set '{0}' as term set owner of term set '{1}'. Exception is {2}", user.LoginName, productCategoryTermSet.Name, ex.Message);
			throw;
		}
	}
}
