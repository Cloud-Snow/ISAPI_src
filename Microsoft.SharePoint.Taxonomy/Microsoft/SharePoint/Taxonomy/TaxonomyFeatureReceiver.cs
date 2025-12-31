using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Security.Principal;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class TaxonomyFeatureReceiver : SPFeatureReceiver
{
	public const string catchAllGuid = "{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}";

	internal const string catchAllLabelGuid = "{8F6B6DD8-9357-4019-8172-966FCD502ED2}";

	internal const string keywordHTGuid = "{1390a86a-23da-45f0-8efe-ef36edadfb39}";

	private static int itemsExamined = 0;

	private static int itemsUpdated = 0;

	private static Guid featureId = new Guid("73EF14B1-13A9-416b-A9B5-ECECA2B0604C");

	private static readonly string[] TaxonomyHiddenListFieldNamesToIndex = new string[2] { "IdForTerm", "IdForTermSet" };

	public static Guid FeatureId => featureId;

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null || properties.Feature == null)
		{
			return;
		}
		SPSite sPSite = properties.Feature.Parent as SPSite;
		SPFeatureActivationPhase effectiveFeatureActivationPhase = SPFeatureActivationContext.Current.GetEffectiveFeatureActivationPhase(properties.Feature.DefinitionId);
		bool flag = false;
		if (sPSite.Features[featureId] == null)
		{
			flag = true;
		}
		if (sPSite == null)
		{
			return;
		}
		ULS.SendTraceTag(1634165298u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Activating Taxonomy Features");
		bool createdList = false;
		CreateHiddenList(sPSite.RootWeb, out createdList);
		if (!createdList && !flag)
		{
			TaxonomySession taxonomySession = new TaxonomySession(sPSite);
			foreach (TermStore termStore in taxonomySession.TermStores)
			{
				termStore.UpdateUsedTermsOnSite(sPSite);
			}
		}
		CreateFields(sPSite);
		if (effectiveFeatureActivationPhase != SPFeatureActivationPhase.CreatingSiteMaster)
		{
			bool allowUnsafeUpdates = sPSite.RootWeb.AllowUnsafeUpdates;
			try
			{
				sPSite.RootWeb.AllowUnsafeUpdates = true;
				MetadataHubFeatureReceiver.EnsureLogList(sPSite.RootWeb, isApplicationLog: false);
			}
			finally
			{
				sPSite.RootWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
			Syndicate(sPSite);
		}
	}

	private static void CreateFields(SPSite site)
	{
		try
		{
			_ = site.RootWeb.Fields[new Guid("{1390a86a-23da-45f0-8efe-ef36edadfb39}")];
		}
		catch (ArgumentException)
		{
			site.RootWeb.Fields.AddFieldAsXml(BuildFieldSchema(SPFieldType.Note.ToString(), "TaxKeywordTaxHTField", "TaxKeywordTaxHTField", string.Empty, null, string.Empty, "{1390a86a-23da-45f0-8efe-ef36edadfb39}", string.Empty, showInViewForms: false, hidden: true, canToggleHidden: true, demoteValueIntoStream: false, bDefaultListField: false));
		}
		TaxonomyField taxonomyField = null;
		taxonomyField = site.RootWeb.Fields.CreateNewField("TaxonomyFieldType", "$Resources:osrvcore,field_KeywordsFieldName") as TaxonomyField;
		SPFeatureActivationPhase effectiveFeatureActivationPhase = SPFeatureActivationContext.Current.GetEffectiveFeatureActivationPhase(FeatureIds.Taxonomy);
		if (effectiveFeatureActivationPhase != SPFeatureActivationPhase.CreatingSiteMaster)
		{
			Guid guid = new Guid("{23F27201-BEE3-471e-B2E7-B64FD8B7CA38}");
			if (!site.RootWeb.Fields.Contains(guid))
			{
				string strName = site.RootWeb.Fields.AddFieldAsXml(BuildFieldSchema("TaxonomyFieldType", "$Resources:osrvcore,field_KeywordsFieldName", "TaxKeyword", taxonomyField.LookupList, null, taxonomyField.LookupWebId.ToString(), "{23F27201-BEE3-471e-B2E7-B64FD8B7CA38}", "Term", showInViewForms: true, hidden: false, canToggleHidden: true, demoteValueIntoStream: false, bDefaultListField: true));
				taxonomyField = site.RootWeb.Fields.GetFieldByInternalName(strName) as TaxonomyField;
			}
			else
			{
				taxonomyField = site.RootWeb.Fields[guid] as TaxonomyField;
			}
			if (taxonomyField != null)
			{
				taxonomyField.OnAdded(SPAddFieldOptions.Default);
				taxonomyField.ShowInViewForms = true;
				taxonomyField.Group = "$Resources:osrvcore,field_KeywordsGroupName";
				taxonomyField.Description = "$Resources:osrvcore,field_KeywordsFieldDesc";
				taxonomyField.UserCreated = false;
				taxonomyField.IsKeyword = true;
				taxonomyField.AnchorId = Guid.Empty;
				taxonomyField.AllowDeletion = true;
				taxonomyField.Sealed = true;
				taxonomyField.Update();
			}
		}
		SPFieldLookup sPFieldLookup = null;
		try
		{
			sPFieldLookup = site.RootWeb.Fields[new Guid("{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}")] as SPFieldLookup;
		}
		catch (ArgumentException)
		{
			string strName2 = site.RootWeb.Fields.AddFieldAsXml(BuildFieldSchema(SPFieldType.Lookup.ToString(), Resources.GetString("CatchAllColumnName"), "TaxCatchAll", taxonomyField.LookupList, null, taxonomyField.LookupWebId.ToString(), "{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}", "CatchAllData", showInViewForms: false, hidden: true, canToggleHidden: true, demoteValueIntoStream: false, bDefaultListField: false));
			if (site.RootWeb.Fields.GetFieldByInternalName(strName2) is SPFieldLookup sPFieldLookup2)
			{
				sPFieldLookup2.AllowMultipleValues = true;
				sPFieldLookup2.AllowDeletion = true;
				sPFieldLookup2.Sealed = true;
				sPFieldLookup2.Update();
			}
		}
		SPFieldLookup sPFieldLookup3 = null;
		try
		{
			sPFieldLookup3 = site.RootWeb.Fields[new Guid("{8F6B6DD8-9357-4019-8172-966FCD502ED2}")] as SPFieldLookup;
		}
		catch (ArgumentException)
		{
			string strName3 = site.RootWeb.Fields.AddFieldAsXml(BuildFieldSchema(SPFieldType.Lookup.ToString(), Resources.GetString("CatchAllColumnName") + "1", "TaxCatchAllLabel", taxonomyField.LookupList, "{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}", taxonomyField.LookupWebId.ToString(), "{8F6B6DD8-9357-4019-8172-966FCD502ED2}", "CatchAllDataLabel", showInViewForms: false, hidden: true, canToggleHidden: true, demoteValueIntoStream: false, bDefaultListField: false));
			if (site.RootWeb.Fields.GetFieldByInternalName(strName3) is SPFieldLookup sPFieldLookup4)
			{
				sPFieldLookup4.AllowMultipleValues = true;
				sPFieldLookup4.AllowDeletion = true;
				sPFieldLookup4.Sealed = true;
				sPFieldLookup4.Update();
			}
		}
	}

	public static void MigrateKeywordsData(SPSite site)
	{
		if (site == null || !site.RootWeb.Exists)
		{
			throw new ArgumentException(Resources.GetString("ErrorInvalidSite"));
		}
		MigrateKeywordsDataInner(site, forceMigrate: true);
	}

	private static void MigrateKeywordsDataInner(SPSite site, bool forceMigrate)
	{
		ULS.SendTraceTag(1667314547u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Starting migration of keywords to taxonomy keywords.");
		SPField fieldByInternalName = site.RootWeb.Fields.GetFieldByInternalName("Keywords");
		if (fieldByInternalName == null)
		{
			ULS.SendTraceTag(1667314548u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Could not find Wss Keywords Field in site {0}.", site.Url);
			return;
		}
		ICollection<SPFieldTemplateUsage> collection = fieldByInternalName.ListsFieldUsedIn();
		SPWeb sPWeb = null;
		try
		{
			foreach (SPFieldTemplateUsage item in collection)
			{
				if (sPWeb == null || sPWeb.ID != item.WebID)
				{
					if (sPWeb != null)
					{
						sPWeb.Close();
						sPWeb = null;
					}
					sPWeb = site.OpenWeb(item.WebID);
				}
				try
				{
					SPList sPList = sPWeb.Lists[item.ListID];
					if (sPList == null)
					{
						ULS.SendTraceTag(1667314551u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Could not find list {0} in web {1} in site {2}.", item.ListID, item.WebID, site.Url);
					}
					else
					{
						MigrateKeywordsDataOnList(sPList, forceMigrate);
					}
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(1701720113u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Could not find list {0} in web {1} in site {2}.  May have been deleted", item.ListID, item.WebID, site.Url);
				}
				catch (SPException)
				{
					ULS.SendTraceTag(1701720114u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Could not find list {0} in web {1} in site {2}.  May have been deleted", item.ListID, item.WebID, site.Url);
				}
			}
		}
		finally
		{
			if (sPWeb != null)
			{
				sPWeb.Close();
				sPWeb = null;
			}
		}
		ULS.SendTraceTag(1667314552u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Finishing migration of keywords to taxonomy keywords.");
	}

	private static bool ContentTypeContainsCustomXsn(SPContentType contentType)
	{
		string value = contentType.XmlDocuments["http://schemas.microsoft.com/office/2006/metadata/customXsn"];
		if (!string.IsNullOrEmpty(value))
		{
			return true;
		}
		return false;
	}

	private static void MigrateKeywordsDataOnList(SPList list, bool forceMigrate)
	{
		if (list.BaseType != SPBaseType.DocumentLibrary)
		{
			return;
		}
		try
		{
			ULS.SendTraceTag(1667314553u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Migrating Keywords on list {0} in web {1} in site {2}.", list.Title, list.ParentWeb.Url, list.ParentWeb.Site.Url);
			bool flag = false;
			if (!list.Fields.ContainsFieldWithStaticName("TaxKeyword"))
			{
				SPField fieldByInternalName = list.ParentWeb.Site.RootWeb.Fields.GetFieldByInternalName("TaxKeyword");
				foreach (SPContentType contentType in list.ContentTypes)
				{
					if (!ContentTypeContainsCustomXsn(contentType))
					{
						contentType.FieldLinks.Add(new SPFieldLink(fieldByInternalName));
						contentType.Update(updateChildren: false, throwOnSealedOrReadOnly: false);
						flag = true;
					}
					else
					{
						ULS.SendTraceTag(1698065014u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Didn't add keywords field to list {0} in web {1} in site {2}.  Content type {3} had custom xsn.", list.Title, list.ParentWeb.Url, list.ParentWeb.Site.Url, contentType.Name);
					}
				}
				if (flag)
				{
					list.Update();
				}
			}
			if (list.ItemCount > 0 && (flag || forceMigrate))
			{
				SPQuery sPQuery = new SPQuery();
				sPQuery.ViewFields = "<FieldRef Name='Keywords'/><FieldRef Name='TaxKeyword'/><FieldRef Name='TaxKeywordTaxHTField'/><FieldRef Name='TaxCatchAll'/><FieldRef Name='CheckoutUser'/>";
				sPQuery.ViewAttributes = "Scope=\"RecursiveAll\"";
				if (!ContentIterator.UseLargeListQuerySemantics(list))
				{
					sPQuery.Query = "<Where><And><Neq><FieldRef Name='Keywords'/><Value Type='Text'></Value></Neq><IsNotNull><FieldRef Name='Keywords'/></IsNotNull></And></Where>";
				}
				sPQuery.Query += ContentIterator.ItemEnumerationOrderByID;
				ContentIterator.ItemProcessor itemProcessor = ProcessItem;
				ContentIterator.ItemProcessorErrorCallout errorCallout = ProcessItemError;
				itemsExamined = 0;
				itemsUpdated = 0;
				ContentIterator contentIterator = new ContentIterator();
				contentIterator.ProcessListItems(list, sPQuery, itemProcessor, errorCallout);
				ULS.SendTraceTag(1667314554u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Finished Migrating Keywords on list {0} in web {1} in site {2}.", list.Title, list.ParentWeb.Url, list.ParentWeb.Site.Url);
				if (itemsExamined > 0)
				{
					ULS.SendTraceTag(1698065015u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Migrating Keywords on list {0} in web {1} in site {2}.  Examined {3} list items, updated {4}", list.Title, list.ParentWeb.Url, list.ParentWeb.Site.Url, itemsExamined, itemsUpdated);
				}
			}
			else
			{
				ULS.SendTraceTag(1698065016u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Migrating Keywords on list {0} in web {1} in site {2}.  No changes made to list.", list.Title, list.ParentWeb.Url, list.ParentWeb.Site.Url);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698065017u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Exception occured while updating list.  Error was {0}", ex.Message + ex.StackTrace.ToString());
		}
	}

	private static bool ProcessItemError(SPListItem item, Exception err)
	{
		ULS.SendTraceTag(1667314736u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Exception occured while processing items");
		return true;
	}

	private static void ProcessItem(SPListItem currentItem)
	{
		checked
		{
			itemsExamined++;
			try
			{
				if (!string.IsNullOrEmpty(currentItem["Keywords"] as string))
				{
					itemsUpdated++;
					currentItem.SystemUpdate();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1667314737u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Exception {0} occured while processing item {1}.", ex.Message + ex.StackTrace.ToString(), currentItem.Url);
			}
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		if (properties.Feature.Parent is SPSite sPSite)
		{
			SubscriberUtility.RemoveLogList(sPSite.RootWeb);
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties == null || properties.Feature == null || !(properties.Feature.Parent is SPSite sPSite))
		{
			return;
		}
		if (!string.IsNullOrEmpty(upgradeActionName) && upgradeActionName.Equals("UpgradeKeywordsHidden"))
		{
			ULS.SendTraceTag(2418082u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Upgrading Keywords field to allow hidden");
			UpdateKeywordsCanToggleHidden(sPSite);
			return;
		}
		ULS.SendTraceTag(1634165302u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Upgrading Taxonomy Features");
		if (sPSite.RootWeb.Properties.ContainsKey("TaxonomyHiddenList"))
		{
			sPSite.RootWeb.Lists.Delete(new Guid(sPSite.RootWeb.Properties["TaxonomyHiddenList"]));
		}
		bool createdList = false;
		CreateHiddenList(sPSite.RootWeb, out createdList);
		CreateFields(sPSite);
	}

	internal static string BuildFieldSchema(string type, string displayName, string internalName, string lookupId, string fieldRefLookupId, string webId, string fieldId, string showField, bool showInViewForms, bool hidden, bool canToggleHidden, bool demoteValueIntoStream, bool bDefaultListField)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Field");
		xmlElement.SetAttribute("Type", type);
		xmlElement.SetAttribute("DisplayName", displayName);
		xmlElement.SetAttribute("StaticName", internalName);
		xmlElement.SetAttribute("Name", internalName);
		xmlElement.SetAttribute("ID", fieldId);
		xmlElement.SetAttribute("ShowInViewForms", showInViewForms ? "TRUE" : "FALSE");
		if (bDefaultListField)
		{
			xmlElement.SetAttribute("DefaultListField", "TRUE");
		}
		if (!string.IsNullOrEmpty(lookupId))
		{
			xmlElement.SetAttribute("List", lookupId);
		}
		if (!string.IsNullOrEmpty(webId))
		{
			xmlElement.SetAttribute("WebId", webId);
		}
		xmlElement.SetAttribute("Required", "FALSE");
		xmlElement.SetAttribute("Hidden", hidden ? "TRUE" : "FALSE");
		xmlElement.SetAttribute("CanToggleHidden", canToggleHidden ? "TRUE" : "FALSE");
		if (!string.IsNullOrEmpty(showField))
		{
			xmlElement.SetAttribute("ShowField", showField);
		}
		if (!string.IsNullOrEmpty(fieldRefLookupId))
		{
			xmlElement.SetAttribute("FieldRef", fieldRefLookupId);
		}
		if (demoteValueIntoStream)
		{
			xmlElement.SetAttribute("ForcePromoteDemote", "TRUE");
		}
		return xmlElement.OuterXml;
	}

	internal static bool EnsureHiddenListFieldsIndexed(SPList list)
	{
		bool flag = true;
		string[] taxonomyHiddenListFieldNamesToIndex = TaxonomyHiddenListFieldNamesToIndex;
		foreach (string fieldName in taxonomyHiddenListFieldNamesToIndex)
		{
			flag = flag && ContentIterator.EnsureFieldIndexedEx(list, fieldName, deferIndexCreation: true) != false;
			if (!flag)
			{
				break;
			}
		}
		return flag;
	}

	internal static SPList CreateHiddenList(SPWeb web, out bool createdList)
	{
		ULS.SendTraceTag(947531825u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Creating taxonomy hidden list");
		SPList sPList = null;
		createdList = false;
		bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
		web.AllowUnsafeUpdates = true;
		SPFeatureActivationPhase effectiveFeatureActivationPhase = SPFeatureActivationContext.Current.GetEffectiveFeatureActivationPhase(FeatureIds.Taxonomy);
		try
		{
			sPList = web.Lists["TaxonomyHiddenList"];
			if (!web.Properties.ContainsKey("TaxonomyHiddenList") || web.Properties["TaxonomyHiddenList"] != sPList.ID.ToString())
			{
				web.Properties["TaxonomyHiddenList"] = sPList.ID.ToString();
				web.Properties.Update();
			}
			if (effectiveFeatureActivationPhase != SPFeatureActivationPhase.CreatingSiteMaster)
			{
				SetHiddenListPermissions(web, sPList);
				createdList = true;
			}
		}
		catch (ArgumentException)
		{
			if (sPList == null)
			{
				Guid uniqueID = web.Lists.Add("TaxonomyHiddenList", Resources.GetString("HiddenListDesc"), SPListTemplateType.GenericList);
				SPList sPList2 = web.Lists[uniqueID];
				try
				{
					sPList2.Fields.Add("IdForTermStore", SPFieldType.Text, bRequired: false);
					sPList2.Fields.Add("IdForTerm", SPFieldType.Text, bRequired: true);
					sPList2.Fields.Add("IdForTermSet", SPFieldType.Text, bRequired: true);
					sPList2.Fields.Add("Term", SPFieldType.Text, bRequired: false);
					sPList2.Fields.Add("Path", SPFieldType.Text, bRequired: false);
					sPList2.Fields.Add("CatchAllData", SPFieldType.Text, bRequired: false);
					sPList2.Fields.Add("CatchAllDataLabel", SPFieldType.Text, bRequired: false);
					foreach (SPLanguage globalInstalledLanguage in SPLanguageSettings.GetGlobalInstalledLanguages(web.Site.CompatibilityLevel))
					{
						string text = globalInstalledLanguage.LCID.ToString(CultureInfo.InvariantCulture);
						sPList2.Fields.Add("Term" + text, SPFieldType.Text, bRequired: false);
						sPList2.Fields.Add("Path" + text, SPFieldType.Text, bRequired: false);
					}
					sPList2.Hidden = true;
					sPList2.EnableDeployWithDependentList = false;
					sPList2.EnableFolderCreation = false;
					sPList2.EnableSchemaCaching = true;
					sPList2.RootWebOnly = true;
					sPList2.AllowDeletion = false;
					sPList2.Update();
					if (effectiveFeatureActivationPhase != SPFeatureActivationPhase.CreatingSiteMaster)
					{
						SetHiddenListPermissions(web, sPList2);
					}
					createdList = true;
				}
				catch (Exception)
				{
					sPList2.Delete();
					throw;
				}
				if (web.Properties.ContainsKey("TaxonomyHiddenList"))
				{
					if (web.Properties["TaxonomyHiddenList"] != uniqueID.ToString())
					{
						sPList2.Delete();
						sPList = TaxonomyField.GetLookupList(web.Site);
					}
				}
				else
				{
					web.Properties.Add("TaxonomyHiddenList", uniqueID.ToString());
					web.Properties.Update();
					ULS.SendTraceTag(947531826u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Created taxonomy hidden list");
				}
				sPList = web.Lists[uniqueID];
			}
		}
		finally
		{
			web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
		return sPList;
	}

	private static void SetHiddenListPermissions(SPWeb web, SPList newList)
	{
		newList.BreakRoleInheritance(copyRoleAssignments: false);
		string value = new SecurityIdentifier(WellKnownSidType.AuthenticatedUserSid, null).Translate(typeof(NTAccount)).Value;
		SPRoleDefinition sPRoleDefinition = null;
		try
		{
			sPRoleDefinition = web.RoleDefinitions.GetByType(SPRoleType.Reader);
		}
		catch (ArgumentException)
		{
			sPRoleDefinition = new SPRoleDefinition();
			sPRoleDefinition.Name = Resources.GetString("ReaderRoleName");
			sPRoleDefinition.Description = Resources.GetString("ReaderRoleDescription");
			sPRoleDefinition.BasePermissions = SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.BrowseDirectories | SPBasePermissions.BrowseUserInfo | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.EnumeratePermissions;
			web.RoleDefinitions.Add(sPRoleDefinition);
			try
			{
				sPRoleDefinition = web.RoleDefinitions[Resources.GetString("ReaderRoleName")];
			}
			catch (SPException)
			{
				ULS.SendTraceTag(1684631863u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Cannot add new reader role to hidden list");
				sPRoleDefinition = null;
			}
		}
		if (sPRoleDefinition != null)
		{
			if (web.Site.WebApplication.UseClaimsAuthentication)
			{
				SPClaim claim = SPAllUserClaimProvider.CreateAuthenticatedUserClaim(authenticated: true);
				string loginName = SPClaimProviderManager.Local.EncodeClaim(claim);
				SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(loginName, string.Empty, string.Empty, string.Empty);
				sPRoleAssignment.RoleDefinitionBindings.Add(sPRoleDefinition);
				newList.RoleAssignments.AddToCurrentScopeOnly(sPRoleAssignment);
			}
			else
			{
				try
				{
					SPRoleAssignment sPRoleAssignment2 = new SPRoleAssignment(value, string.Empty, value, string.Empty);
					sPRoleAssignment2.RoleDefinitionBindings.Add(sPRoleDefinition);
					newList.RoleAssignments.AddToCurrentScopeOnly(sPRoleAssignment2);
				}
				catch (SPException ex3)
				{
					ULS.SendTraceTag(1718969136u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Failed to add role assignments to the taxonomy list on web {0}.  Error was {1}.", web.Url, ex3.ToString());
				}
			}
		}
		newList.AllowEveryoneViewItems = true;
		newList.AnonymousPermMask64 = SPBasePermissions.ViewListItems;
		newList.Update();
	}

	private static void Syndicate(SPSite site)
	{
		Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
		{
			using Subscriber subscriber = new Subscriber();
			subscriber.ProcessSite(site);
		});
	}

	private static void UpdateKeywordsCanToggleHidden(SPSite site)
	{
		try
		{
			Guid guid = new Guid("{23F27201-BEE3-471e-B2E7-B64FD8B7CA38}");
			if (site.RootWeb.AvailableFields.Contains(guid))
			{
				SPField sPField = site.RootWeb.AvailableFields[guid];
				if (sPField != null)
				{
					CommonUtilities.SetCanToggleHidden(sPField, canToggleHidden: true);
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(2418083u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Unable to find or update the keywords field: " + ex.ToString());
		}
	}
}
