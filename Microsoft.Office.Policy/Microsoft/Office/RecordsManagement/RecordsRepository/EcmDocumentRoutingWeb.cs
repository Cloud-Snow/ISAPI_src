using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

public class EcmDocumentRoutingWeb
{
	internal enum EcmDocumentRouterVersioningOptions
	{
		UseSharePointVersioning,
		AppendUniqueSuffixes
	}

	internal const string DropOffZoneRoutingForm = "DropOffZoneRoutingForm";

	internal const string WebServiceLeafUrl = "/_vti_bin/OfficialFile.asmx";

	private const int defaultStaleContentTimeLimit = 3;

	private const int defaultFolderMaxCount = 2000;

	private const string RouterManagerProperty = "_routerManagerEmail";

	private const string RouterVersioning = "_routerVersioning";

	private const string RouterSaveAuditLogs = "_routerSaveAuditLogs";

	private const string RouterPartitionFolders = "_routerPartitionFolders";

	private const string RouterFolderItemMax = "_routerFolderItemMax";

	private const string RouterFolderNameFormat = "_routerFolderNameFormat";

	private const string RouterEnableDirectSave = "_routerEnableDirectSave";

	private const string RouterEnableCrossSiteRouting = "_routerEnableCrossSiteRouting";

	private const string RouterPreRuleRouterName = "_routerPreRuleRouterName";

	private const string RouterEmailForProblems = "_routerEmailForProblems";

	private const string RouterEmailForStaleContent = "_routerEmailForStaleContent";

	private const string RouterStaleContentThreshold = "_routerStaleContentThreshold";

	private const string RouterAutoFolderSettings = "_routerAutoFolderSettings";

	private const string RouterEnforceRoutingProperty = "client_routerEnforceRouting";

	private const string DocumentCTAlreadyCleared = "_documentCTAlreadyCleared";

	internal const char RouterOwnerLoginNameSeparator = ',';

	private SPWeb myWeb;

	private bool isRoutingEnabled;

	private bool isEmailRoutingEnabled;

	private bool routingEnabledBoolReady;

	private bool emailRoutingEnabledBoolReady;

	private SPList routingRuleList;

	private SPList submittedEmailRecordsList;

	private string dropOffZoneUrl;

	private SPList dropOffZone;

	private EcmDocumentRouter router;

	private EcmDocumentRouterRuleCollection cachedRuleList;

	private EcmDocumentRouterRuleCollection uncachedRuleList;

	private string routerOwners;

	private bool versioningOptionReady;

	private EcmDocumentRouterVersioningOptions versioningOption;

	private bool saveAuditLogsReady;

	private bool saveAuditLogs;

	private bool enableDirectSaveReady;

	private bool enableDirectSave = true;

	private bool enableCrossSiteRoutingReady;

	private bool enableCrossSiteRouting;

	private bool emailWhenRoutingProblemsReady;

	private bool emailWhenRoutingProblems = true;

	private bool emailForStaleContentReady;

	private bool emailForStaleContent = true;

	private int staleContentTimeLimit = -1;

	private DocumentRouterAutoFolderSettings autoFolderSettingsProperty;

	private bool isDirty;

	private bool enforceRoutingReady;

	private bool enforceRouting = true;

	internal SPWeb ContextWeb => myWeb;

	public bool IsRoutingEnabled
	{
		get
		{
			if (!routingEnabledBoolReady)
			{
				isRoutingEnabled = Microsoft.Office.DocumentManagement.CommonUtility.RoutingHelpers.IsRoutingEnabledInWeb(myWeb);
				routingEnabledBoolReady = true;
			}
			return isRoutingEnabled;
		}
	}

	public bool IsEmailRoutingEnabled
	{
		get
		{
			if (!emailRoutingEnabledBoolReady)
			{
				if (IsRoutingEnabled)
				{
					SPFeature sPFeature = null;
					if (myWeb.Features != null)
					{
						sPFeature = myWeb.Features[Microsoft.Office.DocumentManagement.Internal.DlcFeatureIds.EmailRouting];
						isEmailRoutingEnabled = sPFeature != null;
						if (isEmailRoutingEnabled)
						{
							submittedEmailRecordsList = Utility.UniqueListManager.GetList("EmailSubmittedRecordsListID", myWeb, fThrowIfNotFound: true);
						}
					}
				}
				else
				{
					isEmailRoutingEnabled = false;
				}
				emailRoutingEnabledBoolReady = true;
			}
			return isEmailRoutingEnabled;
		}
	}

	internal EcmDocumentRouterRuleCollection CachedOrUncachedRuleList
	{
		get
		{
			if (uncachedRuleList != null)
			{
				return uncachedRuleList;
			}
			return ElevatedCachedRuleList;
		}
	}

	internal EcmDocumentRouterRuleCollection ElevatedCachedRuleList
	{
		get
		{
			if (cachedRuleList == null)
			{
				CommonUtilities.RunWithElevatedSiteAndWebEx(ContextWeb.Site, ContextWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElevated, SPWeb webElevated, bool isNewUserToken)
				{
					EcmDocumentRoutingWeb edrWeb = this;
					if (isNewUserToken)
					{
						edrWeb = new EcmDocumentRoutingWeb(webElevated);
					}
					cachedRuleList = EcmDocumentRouterRuleCache.GetRulesForWeb(edrWeb);
				});
			}
			return cachedRuleList;
		}
	}

	internal string WebServiceUrl
	{
		get
		{
			string strUrl = CommonUtilities.ConcatUrls(myWeb.ServerRelativeUrl, "/_vti_bin/OfficialFile.asmx");
			return myWeb.Site.MakeFullUrl(strUrl);
		}
	}

	internal string RoutingWebEmailAddress
	{
		get
		{
			SPIncomingEmailService value = SPFarm.Local.Services.GetValue<SPIncomingEmailService>(string.Empty);
			if (IsEmailRoutingEnabled && SubmittedEmailRecordsList != null && value != null)
			{
				return SubmittedEmailRecordsList.EmailAlias + "@" + value.ServerDisplayAddress;
			}
			return string.Empty;
		}
	}

	public EcmDocumentRouterRuleCollection RoutingRuleCollection
	{
		get
		{
			if (uncachedRuleList == null)
			{
				uncachedRuleList = new EcmDocumentRouterRuleCollection(this, forCaching: false);
			}
			return uncachedRuleList;
		}
	}

	internal SPList RoutingRuleList
	{
		get
		{
			if (IsRoutingEnabled && routingRuleList == null)
			{
				routingRuleList = EcmCommonUrls.GetList(myWeb, EcmCommonUrls.Id.RoutingRules);
			}
			return routingRuleList;
		}
	}

	internal SPList SubmittedEmailRecordsList => submittedEmailRecordsList;

	public EcmDocumentRouter Router
	{
		get
		{
			if (IsRoutingEnabled && router == null)
			{
				router = new EcmDocumentRouter(this);
			}
			return router;
		}
	}

	internal string RouterOwners
	{
		get
		{
			if (string.IsNullOrEmpty(routerOwners))
			{
				routerOwners = myWeb.Properties["_routerManagerEmail"];
			}
			return routerOwners;
		}
		set
		{
			routerOwners = value;
			SetWebPropertyAndDirtyBitIfAppropriate("_routerManagerEmail", value);
		}
	}

	internal string[] RouterOwnerEmailAddresses
	{
		get
		{
			string text = RouterOwners;
			string[] array = text.Split(',');
			string[] array2 = new string[array.Length];
			int num = 0;
			string[] array3 = array;
			foreach (string text2 in array3)
			{
				try
				{
					SPUser sPUser = myWeb.AllUsers[text2];
					if (sPUser != null)
					{
						array2[num] = sPUser.Email;
						num++;
					}
				}
				catch (SPException ex)
				{
					ULS.SendTraceTag(1701918774u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Router owner {0} was not found in {1}: {2}", text2, myWeb.Url, ex.Message);
				}
			}
			return array2;
		}
	}

	internal EcmDocumentRouterVersioningOptions Versioning
	{
		get
		{
			if (!versioningOptionReady)
			{
				string value = myWeb.Properties["_routerVersioning"];
				if (!string.IsNullOrEmpty(value))
				{
					versioningOption = (EcmDocumentRouterVersioningOptions)Enum.Parse(typeof(EcmDocumentRouterVersioningOptions), value);
				}
				versioningOptionReady = true;
			}
			return versioningOption;
		}
		set
		{
			versioningOption = value;
			versioningOptionReady = true;
			SetWebPropertyAndDirtyBitIfAppropriate("_routerVersioning", value.ToString());
		}
	}

	internal bool SaveAuditLogs
	{
		get
		{
			if (!saveAuditLogsReady)
			{
				string value = myWeb.Properties["_routerSaveAuditLogs"];
				if (!string.IsNullOrEmpty(value))
				{
					saveAuditLogs = bool.Parse(value);
				}
				saveAuditLogsReady = true;
			}
			return saveAuditLogs;
		}
		set
		{
			saveAuditLogs = value;
			saveAuditLogsReady = true;
			SetWebPropertyAndDirtyBitIfAppropriate("_routerSaveAuditLogs", value.ToString());
		}
	}

	internal DocumentRouterAutoFolderSettings AutoFolderSettings
	{
		get
		{
			if (autoFolderSettingsProperty == null)
			{
				string text = myWeb.Properties["_routerAutoFolderSettings"];
				if (string.IsNullOrEmpty(text))
				{
					autoFolderSettingsProperty = new DocumentRouterAutoFolderSettings();
				}
				else
				{
					autoFolderSettingsProperty = DocumentRouterAutoFolderSettings.CreateAutoFolderSettings(text);
				}
			}
			if (string.IsNullOrEmpty(autoFolderSettingsProperty.AutoFolderFolderNameFormat))
			{
				autoFolderSettingsProperty.AutoFolderFolderNameFormat = Utility.GetResourceString(PolicyResourceManager.Ids.DocumentRouterSettings_AutoFolder_DefaultFolderName);
			}
			return autoFolderSettingsProperty;
		}
	}

	internal int StaleContentTimeLimitInDays
	{
		get
		{
			if (staleContentTimeLimit < 0)
			{
				staleContentTimeLimit = 3;
				string text = myWeb.Properties["_routerStaleContentThreshold"];
				if (!string.IsNullOrEmpty(text))
				{
					staleContentTimeLimit = int.Parse(text, CultureInfo.InvariantCulture);
				}
			}
			return staleContentTimeLimit;
		}
		set
		{
			staleContentTimeLimit = value;
			SetWebPropertyAndDirtyBitIfAppropriate("_routerStaleContentThreshold", value.ToString(CultureInfo.InvariantCulture));
		}
	}

	internal bool EnableDirectSave
	{
		get
		{
			if (!enableDirectSaveReady)
			{
				string value = myWeb.Properties["_routerEnableDirectSave"];
				if (!string.IsNullOrEmpty(value))
				{
					enableDirectSave = bool.Parse(value);
				}
				enableDirectSaveReady = true;
			}
			return enableDirectSave;
		}
		set
		{
			enableDirectSave = value;
			enableDirectSaveReady = true;
			SetWebPropertyAndDirtyBitIfAppropriate("_routerEnableDirectSave", value.ToString());
		}
	}

	internal bool EnableCrossSiteRouting
	{
		get
		{
			if (!enableCrossSiteRoutingReady)
			{
				string value = myWeb.Properties["_routerEnableCrossSiteRouting"];
				if (!string.IsNullOrEmpty(value))
				{
					enableCrossSiteRouting = bool.Parse(value);
				}
				enableCrossSiteRoutingReady = true;
			}
			return enableCrossSiteRouting;
		}
		set
		{
			enableCrossSiteRouting = value;
			enableCrossSiteRoutingReady = true;
			SetWebPropertyAndDirtyBitIfAppropriate("_routerEnableCrossSiteRouting", value.ToString());
		}
	}

	internal bool EmailOwnerWhenProblemsExist
	{
		get
		{
			if (!emailWhenRoutingProblemsReady)
			{
				string value = myWeb.Properties["_routerEmailForProblems"];
				if (!string.IsNullOrEmpty(value))
				{
					emailWhenRoutingProblems = bool.Parse(value);
				}
				emailWhenRoutingProblemsReady = true;
			}
			return emailWhenRoutingProblems;
		}
		set
		{
			emailWhenRoutingProblems = value;
			emailWhenRoutingProblemsReady = true;
			SetWebPropertyAndDirtyBitIfAppropriate("_routerEmailForProblems", value.ToString());
		}
	}

	internal bool EmailOwnerWhenContentStale
	{
		get
		{
			if (!emailForStaleContentReady)
			{
				string value = myWeb.Properties["_routerEmailForStaleContent"];
				if (!string.IsNullOrEmpty(value))
				{
					emailForStaleContent = bool.Parse(value);
				}
				emailForStaleContentReady = true;
			}
			return emailForStaleContent;
		}
		set
		{
			emailForStaleContent = value;
			emailForStaleContentReady = true;
			SetWebPropertyAndDirtyBitIfAppropriate("_routerEmailForStaleContent", value.ToString());
		}
	}

	public string DropOffZoneUrl
	{
		get
		{
			if (dropOffZoneUrl == null)
			{
				dropOffZoneUrl = myWeb.Site.MakeFullUrl(DropOffZone.RootFolder.ServerRelativeUrl);
			}
			return dropOffZoneUrl;
		}
	}

	public SPList DropOffZone
	{
		get
		{
			if (dropOffZone == null)
			{
				dropOffZone = EcmCommonUrls.GetList(myWeb, EcmCommonUrls.Id.DropOffZone);
			}
			return dropOffZone;
		}
	}

	internal SPDocumentLibrary DropOffZoneDocLib => DropOffZone as SPDocumentLibrary;

	internal bool EnforceRouting
	{
		get
		{
			if (!enforceRoutingReady)
			{
				string value = myWeb.Properties["client_routerEnforceRouting"];
				if (!string.IsNullOrEmpty(value))
				{
					enforceRouting = bool.Parse(value);
				}
				enforceRoutingReady = true;
			}
			return enforceRouting;
		}
		set
		{
			enforceRouting = value;
			enforceRoutingReady = true;
			SetWebPropertyAndDirtyBitIfAppropriate("client_routerEnforceRouting", value.ToString());
		}
	}

	internal SPGroup OfficialFileSubmittersGroup => GetOFUGroup(myWeb);

	public EcmDocumentRoutingWeb(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		myWeb = web;
		ULS.SendTraceTag(1902537325u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: Routing Web created; this.Enabled={0} ", isRoutingEnabled.ToString());
	}

	private void SetWebPropertyAndDirtyBitIfAppropriate(string propertyKey, string propertyValue)
	{
		string text = myWeb.Properties[propertyKey];
		if (text != propertyValue)
		{
			myWeb.Properties[propertyKey] = propertyValue;
			isDirty = true;
		}
	}

	internal static SPGroup GetOFUGroup(SPWeb web)
	{
		SPGroupCollection siteGroups = web.SiteGroups;
		string text = web.Properties["_dlc_RepositoryUsersGroup"];
		SPGroup result = null;
		if (!string.IsNullOrEmpty(text))
		{
			result = siteGroups.GetByID(int.Parse(text, NumberFormatInfo.InvariantInfo));
		}
		return result;
	}

	internal static bool IsCurrentUserAllowedToSubmit(SPWeb web, SPListItem item)
	{
		if (web == null)
		{
			return false;
		}
		if (item != null)
		{
			SPSite site = web.Site;
			SPSite site2 = item.Web.Site;
			if (site2.WebApplication.Id == site.WebApplication.Id)
			{
				if (site2.WebApplication.ScopeExternalConnectionsToSiteSubscriptions)
				{
					if (site2.SiteSubscription != null && site.SiteSubscription != null)
					{
						return site2.SiteSubscription.Id == site.SiteSubscription.Id;
					}
					if (site2.SiteSubscription == null)
					{
						return site.SiteSubscription == null;
					}
					return false;
				}
				return true;
			}
		}
		return IsSubmitter(web);
	}

	private static bool IsSubmitter(SPWeb web)
	{
		if (web == null)
		{
			return false;
		}
		bool result = false;
		try
		{
			string text = web.Properties["_dlc_RepositoryUsersGroup"];
			if (!string.IsNullOrEmpty(text))
			{
				result = web.IsCurrentUserMemberOfGroup(int.Parse(text, NumberFormatInfo.InvariantInfo));
			}
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(1668117817u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: User does not have permissions to submit to this site. Exception: {0}", ex.Message);
			result = false;
		}
		return result;
	}

	internal static string GetListItemEditPropertiesUrl(SPListItem item)
	{
		return PublishingObjectStatus.GetUrlForListItemEditPage(item, isReusableContent: false, editMode: false);
	}

	internal static string GetUrlForListItemEditPage(string itemId, string RootFolderUrl, string webUrl, bool editMode)
	{
		StringBuilder stringBuilder = new StringBuilder();
		string baseUrlPath = SPUrlUtility.CombineUrl(webUrl, RootFolderUrl);
		stringBuilder.Append(editMode ? "Forms/EditForm.aspx" : "Forms/DispForm.aspx");
		stringBuilder.AppendFormat("?ID={0}", SPHttpUtility.UrlKeyValueEncode(itemId));
		return SPUrlUtility.CombineUrl(baseUrlPath, stringBuilder.ToString());
	}

	internal bool AddRule(EcmDocumentRouterRule rule, out int newItemId)
	{
		newItemId = 0;
		string text = ((rule != null && rule.Name != null) ? rule.Name : "<null>");
		ULS.SendTraceTag(1902537335u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: AddRule() invoked, rule.Name={0} ", text);
		if (!IsRoutingEnabled)
		{
			ULS.SendTraceTag(1902537336u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: AddRule() failed, because routing is not enabled on this SPWeb, rule.Name={0} ", text);
			return false;
		}
		SPList sPList = RoutingRuleList;
		SPListItem sPListItem = sPList.AddItem();
		newItemId = sPListItem.ID;
		ULS.SendTraceTag(2004449400u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: AddRule() has created new list item, UpdateRule will be called. rule.Name={0} ", text);
		return UpdateRuleListItem(sPListItem, rule);
	}

	internal bool UpdateRule(EcmDocumentRouterRule rule, SPListItem ruleToUpdate)
	{
		string text = ((ruleToUpdate != null && ruleToUpdate.Name != null) ? ruleToUpdate.Name : "<null>");
		ULS.SendTraceTag(1902537570u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: UpdateRule() invoked, rule.Name={0} ", text);
		if (!IsRoutingEnabled)
		{
			ULS.SendTraceTag(1902537571u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: UpdateRule() failed, because routing is not enabled on this SPWeb, rule.Name={0} ", text);
			return false;
		}
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("Update Routing Rule", 3000u, 200, -1);
		using (monitoredScopeWrapper.CreateScope())
		{
			return UpdateRuleListItem(ruleToUpdate, rule);
		}
	}

	internal bool RemoveRule(SPListItem ruleToUpdate)
	{
		string text = ((ruleToUpdate != null && ruleToUpdate.Name != null) ? ruleToUpdate.Name : "<null>");
		ULS.SendTraceTag(2004449634u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: RemoveRule() invoked, rule.Name={0} ", text);
		if (!IsRoutingEnabled)
		{
			ULS.SendTraceTag(2004449635u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: RemoveRule() failed, because routing is not enabled on this SPWeb, rule.Name={0} ", text);
			return false;
		}
		ruleToUpdate.Delete();
		ULS.SendTraceTag(2004449636u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: RemoveRule() succeeded, rule.Name={0} ", text);
		return true;
	}

	private bool UpdateRuleListItem(SPListItem ruleItem, EcmDocumentRouterRule rule)
	{
		if (rule != null && rule.Properties != null && rule.Properties.Keys != null)
		{
			string ruleName = ((!string.IsNullOrEmpty(rule.Name)) ? rule.Name : "<null>");
			SPContentType submittedContentType = rule.SubmittedContentType;
			RoutableContentType originalRoutableContentType = rule.RoutableSubmittedContentType;
			bool bIsDocSet = submittedContentType.Id.IsChildOf(DlcContentTypeIds.DocumentSet);
			rule.UpdateAutoFolderSettings();
			SPList sPList = DropOffZone;
			RoutableContentType rct = rule.RoutableSubmittedContentType;
			SPContentType sPContentType = sPList.ContentTypes[rct.LocalizedName];
			if (sPContentType == null)
			{
				SPContentTypeId id = new SPContentTypeId(rct.ID);
				sPContentType = sPList.ContentTypes[id];
			}
			if (sPContentType == null || sPContentType.EditFormTemplateName != "DropOffZoneRoutingForm" || bIsDocSet)
			{
				myWeb.ValidateFormDigest();
				CommonUtilities.RunWithElevatedSiteAndWebEx(myWeb.Site, myWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool isNewUserToken)
				{
					ULS.SendTraceTag(6136858u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Updating rule item {0}", ruleName);
					if (elevatedWeb == null)
					{
						ULS.SendTraceTag(6136859u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "elevatedWeb is null");
					}
					EcmDocumentRoutingWeb ecmDocumentRoutingWeb = new EcmDocumentRoutingWeb(elevatedWeb);
					try
					{
						SPList sPList2 = ecmDocumentRoutingWeb.DropOffZone;
						if (sPList2 == null)
						{
							ULS.SendTraceTag(6136860u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "elevatedDoz is null");
						}
						bIsDocSet = AdjustSubmittedContentTypeForDocumentSet(elevatedWeb, rule);
						if (bIsDocSet)
						{
							if (rule == null)
							{
								ULS.SendTraceTag(6136861u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "rule is null");
							}
							rct = rule.RoutableSubmittedContentType;
							if (originalRoutableContentType.LocalizedName == null)
							{
								ULS.SendTraceTag(6333081u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "originalRoutableContentType LocalizedName is null");
							}
							SPContentType sPContentType2 = sPList2.ContentTypes[originalRoutableContentType.LocalizedName];
							if (sPContentType2 == null)
							{
								SPContentTypeId id2 = new SPContentTypeId(originalRoutableContentType.ID);
								SPContentType sPContentType3 = elevatedWeb.AvailableContentTypes[id2];
								if (sPContentType3 == null)
								{
									ULS.SendTraceTag(6333082u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Failed to get elevatedSourceDocSetCT by Id: {0}", originalRoutableContentType.ID);
									sPContentType3 = elevatedWeb.AvailableContentTypes[originalRoutableContentType.LocalizedName];
									if (sPContentType3 == null)
									{
										ULS.SendTraceTag(6333083u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "elevatedSourceDocSetCT is null. Failed to get by localized name:", originalRoutableContentType.LocalizedName);
									}
								}
								ULS.SendTraceTag(1651079481u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: the Drop-Off Zone does not have the docset content type associated with this rule: {0}", sPContentType3.Name);
								bool flag = (sPContentType3.ParentWeb.AllowUnsafeUpdates = true);
								bool allowUnsafeUpdates = flag;
								sPContentType2 = sPList2.ContentTypes.Add(sPContentType3);
								if (sPContentType2 == null)
								{
									ULS.SendTraceTag(6333084u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "elevatedDocSetCT is null.");
								}
								sPContentType3.ParentWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
								ULS.SendTraceTag(1651079728u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: the content type {0} has been added to the Drop-Off Zone", sPContentType2.Name);
							}
						}
						if (rct == null)
						{
							ULS.SendTraceTag(6136862u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "rct is null");
						}
						SPContentType sPContentType4 = sPList2.ContentTypes[rct.LocalizedName];
						SPContentTypeId id3 = new SPContentTypeId(rct.ID);
						if (sPContentType4 == null)
						{
							sPContentType4 = sPList2.ContentTypes[id3];
						}
						if (sPContentType4 == null)
						{
							SPContentType sPContentType5 = elevatedWeb.AvailableContentTypes[rct.LocalizedName];
							if (sPContentType5 == null)
							{
								sPContentType5 = elevatedWeb.AvailableContentTypes[id3];
								if (sPContentType5 == null)
								{
									ULS.SendTraceTag(6333085u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "elevatedSourceCT is null");
								}
							}
							ULS.SendTraceTag(1902537585u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: the Drop-Off Zone does not have the content type associated with this rule: {0}", rule.ContentTypeString);
							if (sPList2.ContentTypes == null)
							{
								ULS.SendTraceTag(6136863u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "elevatedDoz.ContentTypes is null");
							}
							sPContentType4 = sPList2.ContentTypes.Add(sPContentType5);
							SPFolder rootFolder = sPList2.RootFolder;
							if (rootFolder == null)
							{
								ULS.SendTraceTag(6136864u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "elevatedFolder is null");
							}
							IList<SPContentType> uniqueContentTypeOrder = rootFolder.UniqueContentTypeOrder;
							if (uniqueContentTypeOrder != null)
							{
								rootFolder.UniqueContentTypeOrder = new List<SPContentType>(uniqueContentTypeOrder) { sPContentType4 };
								rootFolder.Update();
							}
							ULS.SendTraceTag(1902537586u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: the content type {0} has been added to the Drop-Off Zone", rule.ContentTypeString);
						}
						if (sPContentType4 == null)
						{
							ULS.SendTraceTag(6136865u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "elevatedCT is null");
						}
						if (sPContentType4.EditFormTemplateName != "DropOffZoneRoutingForm")
						{
							sPContentType4.Sealed = false;
							sPContentType4.ReadOnly = false;
							sPContentType4.EditFormTemplateName = "DropOffZoneRoutingForm";
							sPContentType4.Update(updateChildren: false, throwOnSealedOrReadOnly: true);
							ULS.SendTraceTag(1902537587u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: the appropriate Edit Form has been associated to content type {0} in the Drop-Off Zone", rule.ContentTypeString);
							ClearOutDefaultDocumentContentTypeIfFirstTime(sPList2, sPContentType4, ecmDocumentRoutingWeb.RoutingRuleList);
						}
						ULS.SendTraceTag(6136866u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Updated rule item {0}", ruleName);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6333086u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Failed to update rule {0}.Exception: {1}", rule.Name, ex);
						throw;
					}
				});
			}
			foreach (object key in rule.Properties.Keys)
			{
				object obj = rule.Properties[key];
				string value = ((obj != null) ? obj.ToString() : string.Empty);
				ruleItem[key.ToString()] = value;
			}
			ruleItem[SPBuiltInFieldId.ContentTypeId] = DlcContentTypeIds.RoutingRule;
			ruleItem[SPBuiltInFieldId.Title] = ruleItem[RouterFieldNames.RoutingRuleName];
			ULS.SendTraceTag(2004449639u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: UpdateRule() has set all properties on the list item, rule.Name={0}", ruleName);
			ruleItem.Update();
			ULS.SendTraceTag(1902537584u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: UpdateRule() has successfully updated the rule, rule.Name={0}", ruleName);
			return true;
		}
		if (rule == null)
		{
			ULS.SendTraceTag(1902537589u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "{0}", "Routing Engine: UpdateRule() failed, because this rule is null");
		}
		else if (rule.Properties == null)
		{
			ULS.SendTraceTag(1902537590u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "{0}", "Routing Engine: UpdateRule() failed, because this rule has a null property set");
		}
		else if (rule.Properties.Keys == null)
		{
			ULS.SendTraceTag(1902537591u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "{0}", "Routing Engine: UpdateRule() failed, because this rule has no properties");
		}
		return false;
	}

	private static bool AdjustSubmittedContentTypeForDocumentSet(SPWeb web, EcmDocumentRouterRule rule)
	{
		SPContentType submittedContentType = rule.SubmittedContentType;
		if (submittedContentType.Id.IsChildOf(DlcContentTypeIds.DocumentSet))
		{
			DocumentSetTemplate documentSetTemplate = DocumentSetTemplate.GetDocumentSetTemplate(submittedContentType);
			if (!rule.RouteToExternalLocation)
			{
				SPList list = web.GetList(rule.TargetPath);
				DocumentSet.ProvisionListForDocSet(list, documentSetTemplate);
			}
			SPContentType sPContentType = DocumentSet.GetShadowFromDocSetContentType(web, submittedContentType);
			if (sPContentType == null)
			{
				sPContentType = DocumentSet.CreateDocSetShadowContentType(web, submittedContentType);
			}
			string[] array = null;
			if (!string.IsNullOrEmpty(rule.Aliases))
			{
				array = rule.Aliases.Split(EcmDocumentRouterRule.ContentTypeNameSeparatorChar);
			}
			else
			{
				RoutableContentType fromString = RoutableContentType.GetFromString(rule.ContentTypeString);
				array = new string[1] { fromString.LocalizedName };
			}
			StringBuilder stringBuilder = new StringBuilder();
			bool flag = true;
			string[] array2 = array;
			foreach (string text in array2)
			{
				if (!flag)
				{
					stringBuilder.Append(EcmDocumentRouterRule.ContentTypeNameSeparatorChar);
				}
				stringBuilder.Append(text);
				if (flag)
				{
					SPContentType sPContentType2 = web.AvailableContentTypes[text];
					if (sPContentType2 != null)
					{
						SPContentType shadowFromDocSetContentType = DocumentSet.GetShadowFromDocSetContentType(web, sPContentType2);
						if (shadowFromDocSetContentType != null)
						{
							stringBuilder.Append(EcmDocumentRouterRule.ContentTypeNameSeparatorChar);
							stringBuilder.Append(shadowFromDocSetContentType.Name);
						}
					}
				}
				flag = false;
			}
			rule.Aliases = stringBuilder.ToString();
			rule.SubmittedContentType = sPContentType;
			return true;
		}
		return false;
	}

	private static void ClearOutDefaultDocumentContentTypeIfFirstTime(SPList dropOffZone, SPContentType addedCT, SPList routingList)
	{
		try
		{
			SPFolder rootFolder = dropOffZone.RootFolder;
			if ((rootFolder.Properties.ContainsKey("_documentCTAlreadyCleared") && !(rootFolder.Properties["_documentCTAlreadyCleared"].ToString() != true.ToString())) || routingList.ItemCount != 0)
			{
				return;
			}
			if (addedCT.Parent.Id != SPBuiltInContentTypeId.Document)
			{
				foreach (SPContentType contentType in dropOffZone.ContentTypes)
				{
					if (contentType.Parent.Id == SPBuiltInContentTypeId.Document)
					{
						dropOffZone.ContentTypes.Delete(contentType.Id);
						dropOffZone.Update();
						ULS.SendTraceTag(963929718u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "{0}", "Routing Engine: Removed default content type from Drop Off Library.");
					}
				}
			}
			rootFolder.Properties["_documentCTAlreadyCleared"] = true.ToString();
			rootFolder.Update();
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(963929719u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.High, "Routing Engine: Could not remove existing content type from Drop Off Library.  Exception message: {0}", ex.Message);
		}
	}

	internal void Update()
	{
		if (isDirty || AutoFolderSettings.IsDirty)
		{
			ULS.SendTraceTag(845509730u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "{0}", "Routing Engine: Web.Update() did work because there were changes");
			if (autoFolderSettingsProperty != null)
			{
				myWeb.Properties["_routerAutoFolderSettings"] = autoFolderSettingsProperty.ToString();
			}
			myWeb.Properties.Update();
			isDirty = false;
			AutoFolderSettings.IsDirty = false;
		}
		ULS.SendTraceTag(845509731u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "{0}", "Routing Engine: Web.Update(): Nothing changed");
	}

	internal void ProcessWaitingFiles(TimerJobUtility tju)
	{
		if (tju == null)
		{
			throw new ArgumentNullException("tju");
		}
		SPList doz = null;
		if (IsRoutingEnabled)
		{
			try
			{
				doz = DropOffZone;
				if (!doz.NoCrawl)
				{
					doz.NoCrawl = true;
					doz.Update();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1668118064u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.High, "Could not get Drop off zone list for {0}. Ensure it has not been deleted or re-activate the content organizer feature from the site features list: {1}: {2}", myWeb.Url, ex.Message, ex.StackTrace);
				doz = null;
			}
			if (doz != null)
			{
				using (new SPMonitoredScope("Process Waiting Files in web: " + myWeb.Url, (uint)(3000uL * (ulong)doz.ItemCount)))
				{
					bool isModerationEnabled = doz.EnableModeration;
					int failedItemCount = 0;
					StringCollection failedItemViewForms = new StringCollection();
					string dispFormUrlFormat = SPUrlUtility.CombineUrl(DropOffZoneUrl, "/Forms/DispForm.aspx?ID={0}");
					SPQuery sPQuery = new SPQuery();
					sPQuery.Query = ContentIterator.ItemEnumerationOrderByPath;
					sPQuery.ViewFields = ContentIterator.ItemCoreViewFields;
					tju.ProcessListItems(doz, sPQuery, fIterateInReverseOrder: true, delegate(SPListItem minimalItem)
					{
						SPListItem itemById = doz.GetItemById(minimalItem.ID);
						if (itemById.File != null)
						{
							if (itemById.File.CheckOutType == SPFile.SPCheckOutType.None)
							{
								if (!ProcessWaitingFile(itemById, isModerationEnabled))
								{
									failedItemCount++;
									if (failedItemCount < 10)
									{
										failedItemViewForms.Add(string.Format(CultureInfo.InvariantCulture, dispFormUrlFormat, new object[1] { itemById.ID.ToString(NumberFormatInfo.InvariantInfo) }));
									}
								}
							}
							else
							{
								ULS.SendTraceTag(1633760569u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: ProcessWaitingFiles : {0} cannot be routed because it checked out.", itemById.Url);
							}
						}
					}, delegate(SPListItem item, Exception e)
					{
						ULSEvent.eventDlcRtgProcessingFailedItem_ss.Send(item.Url, e.ToString());
						return false;
					});
					if (!tju.ShouldCancel(IterationGranularity.Web))
					{
						bool flag = false;
						DateTime utcNow = DateTime.UtcNow;
						int staleContentTimeLimitInDays = StaleContentTimeLimitInDays;
						List<string> list = new List<string>();
						SPDocumentLibrary dropOffZoneDocLib = DropOffZoneDocLib;
						IList<SPCheckedOutFile> checkedOutFiles = dropOffZoneDocLib.CheckedOutFiles;
						foreach (SPCheckedOutFile item in checkedOutFiles)
						{
							string checkedOutByEmail = item.CheckedOutByEmail;
							if (!list.Contains(checkedOutByEmail))
							{
								list.Add(checkedOutByEmail);
							}
							if (item.TimeLastModified.AddDays(staleContentTimeLimitInDays) < utcNow)
							{
								flag = true;
							}
						}
						foreach (string item2 in list)
						{
							SendEmailForCheckedOutFile(item2);
						}
						if (flag)
						{
							SendEmailForStaleCheckedOutFiles(staleContentTimeLimitInDays);
						}
						if (failedItemCount > 0)
						{
							SendEmailForInadequateRules(failedItemCount, failedItemViewForms);
						}
					}
					return;
				}
			}
			string url = myWeb.Url;
			ULSEvent.eventDropOffZoneJobDropOffZoneCantBeFound_s.Send(url);
		}
		else
		{
			string url2 = myWeb.Url;
			ULSEvent.eventDropOffZoneJobRoutingNotEnabled_s.Send(url2);
		}
	}

	internal bool ProcessWaitingFile(SPListItem item, bool isModerationEnabled)
	{
		if (item == null)
		{
			throw new ArgumentException();
		}
		bool result = false;
		if (isModerationEnabled && (item.ModerationInformation == null || item.ModerationInformation.Status != SPModerationStatusType.Approved))
		{
			ULS.SendTraceTag(926036598u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Didn't route file {0} because it is not approved.", item.Url);
			return result;
		}
		try
		{
			try
			{
				string routedDestination = string.Empty;
				Microsoft.Office.DocumentManagement.CommonUtility.EnsureSiteUsers(item);
				result = Router.RouteFileToFinalLocationNowAsSystem(item, myWeb, myWeb.CurrentUser, string.Empty, out routedDestination, out var _);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(2004449644u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Monitorable, "There was an error when routing file {0}: {1}", item.Url, ex.Message);
			}
			catch (ArgumentException ex2)
			{
				ULS.SendTraceTag(1701918775u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Monitorable, "There was an error when routing file {0}. {1}: {2}", item.Url, ex2.Message, ex2.StackTrace);
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(2020569712u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "There was an error when routing file {0}: {1}", item.Url, ex3.Message);
		}
		return result;
	}

	public void AddCustomRouter(string routerName, string assemblyName, string className)
	{
		Router r = new Router(routerName, assemblyName, className);
		Microsoft.Office.RecordsManagement.RecordsRepository.Router.AddRouterToList(r, RoutingRuleList);
	}

	public void RemoveCustomRouter(string routerName)
	{
		Microsoft.Office.RecordsManagement.RecordsRepository.Router.RemoveRouterFromList(routerName, RoutingRuleList);
	}

	internal void SendEmailForInadequateRules(int failedItemCount, StringCollection fileLinks)
	{
		string title = myWeb.Title;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<HTML>");
		stringBuilder.Append("<BODY>");
		if (Utility.IsWebRtl(myWeb))
		{
			Utility.OpenDiv(stringBuilder, "dir=rtl");
		}
		stringBuilder.AppendFormat(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobRulesInadequateEmailBody, CultureInfo.CurrentUICulture), new object[2]
		{
			failedItemCount.ToString(NumberFormatInfo.CurrentInfo),
			title
		});
		stringBuilder.Append("<br>");
		StringEnumerator enumerator = fileLinks.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				stringBuilder.AppendFormat("<a href=\"{0}\">{0}</a>", current);
				stringBuilder.Append("<br>");
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		stringBuilder.Append("<br>");
		stringBuilder.AppendFormat(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobRulesInadequateDocumentList, CultureInfo.CurrentUICulture), new object[1] { string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\">{0}</a>", new object[1] { DropOffZoneUrl }) });
		stringBuilder.Append("<br>");
		string text = myWeb.Site.MakeFullUrl(RoutingRuleList.RootFolder.ServerRelativeUrl);
		stringBuilder.AppendFormat(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobRulesInadequateCreateNewRule, CultureInfo.CurrentUICulture), new object[1] { string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\">{0}</a>", new object[1] { text }) });
		stringBuilder.Append("<br>");
		if (Utility.IsWebRtl(myWeb))
		{
			Utility.CloseDiv(stringBuilder);
		}
		stringBuilder.Append("</BODY>");
		stringBuilder.Append("</HTML>");
		try
		{
			SPWebApplication webApplication = myWeb.Site.WebApplication;
			if (!(webApplication.OutboundMailServiceInstance != null))
			{
				return;
			}
			string strFrom = myWeb.Title + " <" + webApplication.OutboundMailSenderAddress + ">";
			string strSubject = string.Format(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobRulesInadequateEmailSubject, CultureInfo.CurrentUICulture), new object[1] { title });
			string[] routerOwnerEmailAddresses = RouterOwnerEmailAddresses;
			foreach (string text2 in routerOwnerEmailAddresses)
			{
				if (!string.IsNullOrEmpty(text2))
				{
					Utility.SendEmail(webApplication, text2, strFrom, strSubject, stringBuilder.ToString(), bIsBodyHtml: true);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2004449646u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Error sending email about inadequate rules for site {0}.\n{1}\n{2}", myWeb.Url, ex.Message, ex.StackTrace);
		}
	}

	internal void SendEmailForCheckedOutFile(string checkedOutByEmail)
	{
		if (string.IsNullOrEmpty(checkedOutByEmail))
		{
			return;
		}
		string title = myWeb.Title;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<HTML>");
		stringBuilder.Append("<BODY>");
		if (Utility.IsWebRtl(myWeb))
		{
			Utility.OpenDiv(stringBuilder, "dir=rtl");
		}
		stringBuilder.Append(string.Format(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobCheckedOutFileEmailBody, CultureInfo.CurrentUICulture), new object[1] { title }));
		stringBuilder.Append("<br>");
		stringBuilder.Append("<br>");
		StringBuilder stringBuilder2 = new StringBuilder();
		stringBuilder2.Append("<a href=\"");
		stringBuilder2.Append(DropOffZoneUrl);
		stringBuilder2.Append("\">");
		stringBuilder2.Append(DropOffZoneUrl);
		stringBuilder2.Append("</a>");
		stringBuilder.Append(string.Format(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobRulesInadequateDocumentList, CultureInfo.CurrentUICulture), new object[1] { stringBuilder2.ToString() }));
		stringBuilder.Append("<br>");
		if (Utility.IsWebRtl(myWeb))
		{
			Utility.CloseDiv(stringBuilder);
		}
		stringBuilder.Append("</BODY>");
		stringBuilder.Append("</HTML>");
		try
		{
			SPWebApplication webApplication = myWeb.Site.WebApplication;
			if (webApplication.OutboundMailServiceInstance != null)
			{
				string strFrom = myWeb.Title + " <" + webApplication.OutboundMailSenderAddress + ">";
				string strSubject = string.Format(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobCheckedOutFileEmailSubject, CultureInfo.CurrentUICulture), new object[1] { title });
				Utility.SendEmail(webApplication, checkedOutByEmail, strFrom, strSubject, stringBuilder.ToString(), bIsBodyHtml: true);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2004449647u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Error sending email to {3} about checked out file for site {0}.\n{1}\n{2}", myWeb.Url, ex.Message, ex.StackTrace, checkedOutByEmail);
		}
	}

	internal void SendEmailForStaleCheckedOutFiles(int daysOld)
	{
		string title = myWeb.Title;
		string text = daysOld.ToString(CultureInfo.CurrentCulture);
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<HTML>");
		stringBuilder.Append("<BODY>");
		if (Utility.IsWebRtl(myWeb))
		{
			Utility.OpenDiv(stringBuilder, "dir=rtl");
		}
		stringBuilder.Append(string.Format(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobStaleCheckedOutFilesEmailBody, CultureInfo.CurrentUICulture), new object[2] { title, text }));
		stringBuilder.Append("<br>");
		stringBuilder.Append("<br>");
		string strUrl = SiteAdminUrls.GetUrl(SiteAdminPages.LibrarySettings, myWeb) + "?List=" + SPHttpUtility.UrlKeyValueEncode(DropOffZone.ID);
		string value = myWeb.Site.MakeFullUrl(strUrl);
		StringBuilder stringBuilder2 = new StringBuilder();
		stringBuilder2.Append("<a href=\"");
		stringBuilder2.Append(value);
		stringBuilder2.Append("\">");
		stringBuilder2.Append(value);
		stringBuilder2.Append("</a>");
		stringBuilder.Append(string.Format(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobStaleCheckedOutFilesEmailLink, CultureInfo.CurrentUICulture), new object[1] { stringBuilder2.ToString() }));
		stringBuilder.Append("<br>");
		stringBuilder.Append(string.Format(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobStaleCheckedOutFilesEmailInfo, CultureInfo.CurrentUICulture), new object[1] { text }));
		stringBuilder.Append("<br>");
		if (Utility.IsWebRtl(myWeb))
		{
			Utility.CloseDiv(stringBuilder);
		}
		stringBuilder.Append("</BODY>");
		stringBuilder.Append("</HTML>");
		try
		{
			SPWebApplication webApplication = myWeb.Site.WebApplication;
			if (!(webApplication.OutboundMailServiceInstance != null))
			{
				return;
			}
			string strFrom = myWeb.Title + " <" + webApplication.OutboundMailSenderAddress + ">";
			string strSubject = string.Format(CultureInfo.CurrentUICulture, PolicyResourceManager.GetString(PolicyResourceManager.Ids.DropOffZoneJobStaleCheckedOutFilesEmailSubject, CultureInfo.CurrentUICulture), new object[1] { title });
			string[] routerOwnerEmailAddresses = RouterOwnerEmailAddresses;
			foreach (string text2 in routerOwnerEmailAddresses)
			{
				if (!string.IsNullOrEmpty(text2))
				{
					Utility.SendEmail(webApplication, text2, strFrom, strSubject, stringBuilder.ToString(), bIsBodyHtml: true);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2004449648u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Error sending email about checked out files for site {0}.\n{1}\n{2}", myWeb.Url, ex.Message, ex.StackTrace);
		}
	}

	internal void SyncAllShadowContentTypes()
	{
		foreach (EcmDocumentRouterRule cachedOrUncachedRule in CachedOrUncachedRuleList)
		{
			RoutableContentType routableSubmittedContentType = cachedOrUncachedRule.RoutableSubmittedContentType;
			SPContentType matchingContentTypeFromWeb = routableSubmittedContentType.GetMatchingContentTypeFromWeb(myWeb);
			if (matchingContentTypeFromWeb != null)
			{
				SPContentType shadowFromDocSetContentType = DocumentSet.GetShadowFromDocSetContentType(myWeb, matchingContentTypeFromWeb);
				if (shadowFromDocSetContentType != null)
				{
					matchingContentTypeFromWeb = matchingContentTypeFromWeb.ParentWeb.ContentTypes[matchingContentTypeFromWeb.Id];
					shadowFromDocSetContentType = shadowFromDocSetContentType.ParentWeb.ContentTypes[shadowFromDocSetContentType.Id];
					DocumentSet.SyncShadowContentType(matchingContentTypeFromWeb, shadowFromDocSetContentType);
				}
			}
		}
	}

	internal RoutableContentType GetDocSetCTBestMatchForRouting(string incomingDocSetCTName)
	{
		SortedDictionary<string, EcmDocumentRouterRule> sortedDictionary = new SortedDictionary<string, EcmDocumentRouterRule>();
		bool allowUniversalCT = true;
		sortedDictionary = EcmDocumentRouter.GetSortedRuleList(Router.RoutingRules, incomingDocSetCTName, ref allowUniversalCT);
		RoutableContentType docSetCTBestMatchForRoutingCore = GetDocSetCTBestMatchForRoutingCore(incomingDocSetCTName, sortedDictionary, ruleEnabled: true);
		if (docSetCTBestMatchForRoutingCore != null)
		{
			ULS.SendTraceTag(1868312u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Found routable content type {0} for incoming docset name {1}", docSetCTBestMatchForRoutingCore.LocalizedName, incomingDocSetCTName);
		}
		else
		{
			docSetCTBestMatchForRoutingCore = GetDocSetCTBestMatchForRoutingCore(incomingDocSetCTName, sortedDictionary, ruleEnabled: false);
			if (docSetCTBestMatchForRoutingCore != null)
			{
				ULS.SendTraceTag(1868313u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Found routable content type {0} for incoming docset name {1}, but the rule is disabled", docSetCTBestMatchForRoutingCore.LocalizedName, incomingDocSetCTName);
			}
			else
			{
				ULS.SendTraceTag(1868314u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.High, "Routing Engine: Could not find routable content type for incoming docset name {0}", incomingDocSetCTName);
			}
		}
		return docSetCTBestMatchForRoutingCore;
	}

	private static RoutableContentType GetDocSetCTBestMatchForRoutingCore(string incomingDocSetCTName, SortedDictionary<string, EcmDocumentRouterRule> executionOrder, bool ruleEnabled)
	{
		foreach (EcmDocumentRouterRule value in executionOrder.Values)
		{
			if (value.Enabled != ruleEnabled)
			{
				continue;
			}
			if (value.RoutableSubmittedContentType.Matches(incomingDocSetCTName))
			{
				return value.RoutableSubmittedContentType;
			}
			string[] array = null;
			if (!string.IsNullOrEmpty(value.Aliases))
			{
				array = value.Aliases.Split(EcmDocumentRouterRule.ContentTypeNameSeparatorChar);
			}
			if (array == null)
			{
				continue;
			}
			string[] array2 = array;
			foreach (string ctString in array2)
			{
				RoutableContentType fromString = RoutableContentType.GetFromString(ctString);
				if (fromString != null && fromString.Matches(incomingDocSetCTName))
				{
					return fromString;
				}
			}
		}
		return null;
	}
}
