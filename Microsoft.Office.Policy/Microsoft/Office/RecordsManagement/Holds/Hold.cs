using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.OfficialFileWSProxy;
using Microsoft.Office.RecordsManagement.PolicyFeatures;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.RecordsManagement.Reporting;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.Holds;

/// <summary>Represents specific properties of a hold. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Hold
{
	public enum HoldProcessingResult
	{
		/// <summary>The hold processing was successful.</summary>
		Success,
		/// <summary>Generic failure</summary>
		Failure,
		/// <summary>The operation was successful and the location determined by the server is an implementation-specific default location (the Drop-Off Zone).</summary>
		InDropOffZone
	}

	internal enum HoldProcessingType
	{
		local,
		export
	}

	internal class HoldsListCache : IDisposable
	{
		private SPSite m_site;

		private SPWeb m_web;

		private bool m_assumeOwnership;

		private SPSite m_siteHub;

		private List<SPWeb> m_openedWebs;

		private Dictionary<string, SPList> m_holdsLists;

		private bool m_bCachedListsInited;

		public Dictionary<string, SPList> HoldsLists => m_holdsLists;

		public HoldsListCache(SPSite site, SPWeb web, bool assumeOwnership, SPUser user)
		{
			Init(site, web, assumeOwnership);
			CacheApplicableHoldsLists(web, user);
		}

		public HoldsListCache(SPSite site)
		{
			Init(site, null, assumeOwnership: false);
			EnsureCachedLists();
		}

		private void Init(SPSite site, SPWeb web, bool assumeOwnership)
		{
			if (site == null)
			{
				throw new ArgumentNullException("site");
			}
			m_site = site;
			m_web = web;
			m_assumeOwnership = assumeOwnership;
			m_openedWebs = new List<SPWeb>();
			m_holdsLists = new Dictionary<string, SPList>();
		}

		private void CacheApplicableHoldsLists(SPWeb web, SPUser user)
		{
			SPList sPList = null;
			SPWeb web2 = null;
			GetApplicableHoldsListUrls(web, out var _, out var scApplicableParentHolds);
			StringEnumerator enumerator = scApplicableParentHolds.GetEnumerator();
			while (enumerator.MoveNext())
			{
				try
				{
					sPList = GetListFromHoldUrl(web.Site, ref m_siteHub, enumerator.Current, out web2);
					if (sPList.DoesUserHavePermissions(user, SPBasePermissions.ViewListItems))
					{
						m_holdsLists.Add(enumerator.Current, sPList);
						m_openedWebs.Add(web2);
					}
					else
					{
						web2.Close();
					}
				}
				catch
				{
					ULS.SendTraceTag(880441446u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Unable to retrive holdsList from url ({0})", enumerator.Current);
				}
			}
			m_bCachedListsInited = true;
		}

		private void EnsureCachedLists()
		{
			if (!m_bCachedListsInited)
			{
				string blob = m_site.RootWeb.Properties["_Holds_List_Cache_"];
				StringCollection scHoldsList = DeserializeHoldCache(blob);
				PopulateHoldsListsFromCache(scHoldsList);
				m_bCachedListsInited = true;
			}
		}

		private void PopulateHoldsListsFromCache(StringCollection scHoldsList)
		{
			StringEnumerator enumerator = scHoldsList.GetEnumerator();
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				try
				{
					SPList listFromHoldUrlWrapper = GetListFromHoldUrlWrapper(current);
					m_holdsLists.Add(current, listFromHoldUrlWrapper);
				}
				catch
				{
					ULS.SendTraceTag(880441447u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Unable to retrive holdsList from url ({0})", current);
				}
			}
		}

		private SPList GetListFromHoldUrlWrapper(string holdListUrl)
		{
			SPWeb web;
			SPList listFromHoldUrl = GetListFromHoldUrl(m_site, ref m_siteHub, holdListUrl, out web);
			m_openedWebs.Add(web);
			return listFromHoldUrl;
		}

		public void Dispose()
		{
			if (m_openedWebs != null)
			{
				foreach (SPWeb openedWeb in m_openedWebs)
				{
					openedWeb.Close();
				}
				m_openedWebs = null;
			}
			if (m_siteHub != null)
			{
				m_siteHub.Close();
				m_siteHub = null;
			}
			if (m_web != null)
			{
				if (m_assumeOwnership)
				{
					m_web.Close();
				}
				m_web = null;
			}
			if (m_site != null)
			{
				if (m_assumeOwnership)
				{
					m_site.Close();
				}
				m_site = null;
			}
		}
	}

	private const string s_strHoldsListColumn_DisplayName = "Title";

	private const string s_strHoldsListColumn_DisplayLinkName = "LinkTitle";

	private const string s_strHoldsListColumn_CountInternal = "_dlc_HoldCount";

	private const string s_strHoldsNewFieldInternalName = "_dlc_Holds_Property";

	private const string s_strHoldsOldFieldInternalName = "_dlc_Holds";

	private const string s_strEdiscoveryClawHub = "eDiscovery_SiteSubscription_Hub";

	private const string s_strIsEdiscoveryClawHub = "Is_eDiscovery_SiteSubscription_Hub";

	private const string s_strEdiscoverySearchScope = "eDiscovery_SiteSubscription_SearchScope";

	internal const string s_guidHoldsField = "{8E069E34-1CBF-4522-A60D-4831525B8436}";

	internal const string s_strHoldsListCache = "_Holds_List_Cache_";

	internal const string strHoldEventDataTemplate = "<data HoldId='{0}'><HoldName>{1}</HoldName><UserComments>{2}</UserComments></data>";

	internal const string strNewHoldEventDataTemplate = "<data HoldId='{0}'><HoldName>{1}</HoldName><Description>{2}</Description><ManagedBy>{3}</ManagedBy></data>";

	private const string s_strWebProp_IsHoldEnabled = "IsHoldEnabled";

	private const string s_WebProp_HoldsListGuid = "HoldListID";

	private const string s_WebProp_HoldReportsListGuid = "HoldReportsListID";

	private const string s_strHoldExclusion = "HoldExcluded";

	private const string s_strBlockDeletion = "BlockDeletion";

	private const string s_strHasItemsOnHold = "HasItemsOnHold";

	private const string s_strHoldReportExtension = ".xlsx";

	private const string s_strHoldReportTemplateFileName = "hold.xlsx";

	private const string s_strLocalHold = "[local]/";

	private const string s_strExternalHold = "[external]/";

	private const string strCustomHoldProcessorRegistration = "_eDiscovery_CustomHoldsProcessor";

	private static string s_strActiveHoldsQueryNoOrderBy = string.Format(CultureInfo.InvariantCulture, "<Where><IsNull><FieldRef Name='{0}'/></IsNull></Where>", new object[1] { HoldsListColumn_HoldStatusInternal });

	private static string s_strHeldItemsQueryNoOrderBy = string.Format(CultureInfo.InvariantCulture, "<Where><Geq><FieldRef Name='{0}'/><Value Type=\"Integer\">{1}</Value></Geq></Where>", new object[2]
	{
		FieldId.HoldRecordStatus.ToString(),
		4096
	});

	private static readonly string s_strHeldItemsQuery = s_strHeldItemsQueryNoOrderBy + ContentIterator.ItemEnumerationOrderByID;

	private static readonly string s_strHeldItemsQueryIndexedForList = s_strHeldItemsQueryNoOrderBy + ContentIterator.ItemEnumerationOrderByNVPField;

	private static readonly string IsDeletableQueryNoOrderBy = string.Format(CultureInfo.InvariantCulture, "<Where><Or><And><Geq><FieldRef Name='{0}'/><Value Type=\"Integer\">{1}</Value></Geq><Leq><FieldRef Name='{0}'/><Value Type=\"Integer\">{2}</Value></Leq></And><And><Geq><FieldRef Name='{0}'/><Value Type=\"Integer\">{3}</Value></Geq><Leq><FieldRef Name='{0}'/><Value Type=\"Integer\">{4}</Value></Leq></And></Or></Where>", FieldId.HoldRecordStatus, 4352, 4369, 256, 273);

	private static readonly string IsDeletableQueryIndexedForList = IsDeletableQueryNoOrderBy + ContentIterator.ItemEnumerationOrderByNVPField;

	private static readonly string IsDeletableQuery = IsDeletableQueryNoOrderBy + ContentIterator.ItemEnumerationOrderByID;

	private static readonly string HasRecordsQueryNoOrderBy = string.Format(CultureInfo.InvariantCulture, "<Where><Or><Or><And><Geq><FieldRef Name='{0}'/><Value Type=\"Integer\">{1}</Value></Geq><Leq><FieldRef Name='{0}'/><Value Type=\"Integer\">{2}</Value></Leq></And><And><Geq><FieldRef Name='{0}'/><Value Type=\"Integer\">{3}</Value></Geq><Leq><FieldRef Name='{0}'/><Value Type=\"Integer\">{4}</Value></Leq></And></Or><Or><And><Geq><FieldRef Name='{0}'/><Value Type=\"Integer\">{5}</Value></Geq><Leq><FieldRef Name='{0}'/><Value Type=\"Integer\">{6}</Value></Leq></And><And><Geq><FieldRef Name='{0}'/><Value Type=\"Integer\">{7}</Value></Geq><Leq><FieldRef Name='{0}'/><Value Type=\"Integer\">{8}</Value></Leq></And></Or></Or></Where>", FieldId.HoldRecordStatus, 16, 17, 272, 273, 4112, 4113, 4368, 4369);

	internal static readonly string HasRecordsQueryIndexedForList = HasRecordsQueryNoOrderBy + ContentIterator.ItemEnumerationOrderByNVPField;

	internal static readonly string HasRecordsQuery = HasRecordsQueryNoOrderBy + ContentIterator.ItemEnumerationOrderByID;

	private static PerfmonManager perfmonManager;

	private static object lockObject = new object();

	internal static List<string> HoldRecordProperties = new List<string>
	{
		"ecm_RecordRestrictions",
		RecordFieldNames.ItemHoldRecordStatus,
		RecordFieldNames.ItemDeclaredRecord,
		"ecm_ItemIsLocked",
		"ecm_ItemLockHolders",
		"ecm_ItemDeleteBlockHolders",
		"IconOverlay",
		HoldsPropertyInternalName
	};

	internal static string s_strLockHoldItemsSettingString = "_dlc_holds_lockhelditemsetting";

	internal static string HoldsListColumn_CountInternal => "_dlc_HoldCount";

	/// <summary>Reserved for internal use.</summary>
	public static string HoldsListColumn_ReportDateInternal => "_dlc_HoldReportDate";

	/// <summary>Reserved for internal use.</summary>
	public static string HoldsListColumn_Description => "_dlc_Description";

	private static string HoldsListColumn_DescriptionFieldDef => "<Field Type='Note' DisplayName='$Resources:dlccore, HoldDiscoveryDescriptionFieldDisplayName;' StaticName='" + HoldsListColumn_Description + "' Name='" + HoldsListColumn_Description + "' Sealed='TRUE' />";

	/// <summary>Reserved for internal use.</summary>
	public static string HoldsListColumn_ManagedBy => "_dlc_ManagedBy";

	private static string HoldsListColumn_ManagedByFieldDef => "<Field Type='User' List='UserInfo' DisplayName='$Resources:dlccore, HoldDiscoveryManagedByFieldDisplayName;' StaticName='" + HoldsListColumn_ManagedBy + "' Name='" + HoldsListColumn_ManagedBy + "' Sealed='TRUE' />";

	/// <summary>Reserved for internal use.</summary>
	public static string HoldsListColumn_HoldStatusInternal => "_dlc_HoldStatus";

	private static string HoldsListColumn_HoldStatusInternalFieldDef => "<Field Type='HoldStatusField' DisplayName='$Resources:dlccore, HoldDiscoveryHoldStatusFieldDisplayName;' StaticName='" + HoldsListColumn_HoldStatusInternal + "' Name='" + HoldsListColumn_HoldStatusInternal + "' ShowInNewForm='FALSE' ShowInEditForm='FALSE' ShowInFileDlg='FALSE' ShowInDisplayForm='TRUE' Sealed='TRUE' ReadOnly='TRUE' />";

	public static string HoldsListColumn_HoldSearchQueries => "_dlc_HoldSearchQueries";

	internal static string HoldsListColumn_HoldSearchQueriesFieldDef => "<Field Type='Note' DisplayName='$Resources:dlccore, HoldDiscoveryQueriesFieldDisplayName;' StaticName='" + HoldsListColumn_HoldSearchQueries + "' Name='" + HoldsListColumn_HoldSearchQueries + "' ShowInNewForm='FALSE' ShowInEditForm='FALSE' ShowInFileDlg='FALSE' ShowInDisplayForm='FALSE' Sealed='TRUE' ReadOnly='TRUE' />";

	internal static string HoldsReportListColumn_SiteUrl => "_dlc_HoldReportList_SiteUrl";

	internal static string HoldsReportListColumn_SiteUrlFieldDef => "<Field Type='Text' DisplayName='$Resources:dlccore, HoldReports_SiteUrl;' StaticName='" + HoldsReportListColumn_SiteUrl + "' Name='" + HoldsReportListColumn_SiteUrl + "' Sealed='TRUE' />";

	internal static string HoldsReportListColumn_HoldItem => "_dlc_HoldReportList_HoldItem";

	internal static string HoldsReportListColumn_HoldItemFieldDef => "<Field Type='Text' DisplayName='$Resources:dlccore, HoldReports_HoldItem;' StaticName='" + HoldsReportListColumn_HoldItem + "' Name='" + HoldsReportListColumn_HoldItem + "' Sealed='TRUE' />";

	internal static string HoldsReportListColumn_HoldItemUrl => "_dlc_HoldReportList_HoldItemUrl";

	internal static string HoldsReportListColumn_HoldItemUrlFieldDef => "<Field Type='Text' DisplayName='$Resources:dlccore, HoldReports_HoldItemUrl;' StaticName='" + HoldsReportListColumn_HoldItemUrl + "' Name='" + HoldsReportListColumn_HoldItemUrl + "' Sealed='TRUE' />";

	internal static string HoldsFieldInternalName => "_dlc_Holds";

	internal static string HoldsLockName => "_dlc_holds_lock";

	internal static string SubmitFileHoldUrlPropertyName => "_dlc_hold_url";

	internal static string SubmitFileHoldCommentPropertyName => "_dlc_hold_comments";

	internal static string SubmitFileHoldIdPropertyName => "_dlc_hold_id";

	internal static string SubmitFileHoldSearchQuery => "_dlc_hold_searchqquery";

	internal static string SubmitFileHoldSearchContextUrl => "_dlc_hold_searchcontexturl";

	internal static int NumHoldCustomProcessingArgs => 5;

	internal static string SubmitFileHoldResult => "HoldsProcessingResult";

	public static string HoldsPropertyInternalName => "_dlc_Holds_Property";

	public static string HoldsRecordsStatusInternalName => FieldId.HoldRecordStatus.ToString();

	private static string HeldItemsQuery => s_strHeldItemsQuery;

	private static string HeldItemsQueryIndexedForList => s_strHeldItemsQueryIndexedForList;

	internal static string ActiveHoldsQuery => s_strActiveHoldsQueryNoOrderBy;

	/// <summary>Reserved for internal use.</summary>
	public static string HoldECBItemFeatureGuid => "9E56487C-795A-4077-9425-54A1ECB84282";

	internal static string HoldsListGuid => "HoldListID";

	internal static string BlockWebDeletionProperty => "DLC_BlockWebDeletion";

	internal static string HoldReportListUpgraded => "_dlc_holdReport_Upgraded";

	internal static PerfmonManager PerfmonManager
	{
		get
		{
			if (perfmonManager == null)
			{
				lock (lockObject)
				{
					if (perfmonManager == null)
					{
						perfmonManager = new PerfmonManager(POID.DLCInstance_Obj);
					}
				}
			}
			return perfmonManager;
		}
	}

	private static string holdReportGroupbyHoldsQuery => "<GroupBy Collapse=\"FALSE\"><FieldRef Name=\"" + HoldsReportListColumn_HoldItem + "\" /></GroupBy>\r\n                    <OrderBy>\r\n                        <FieldRef Name=\"" + HoldsReportListColumn_SiteUrl + "\" />\r\n                    </OrderBy>";

	private static uint maxItemsInView => 100u;

	private Hold()
	{
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="list">Reserved for internal use.</param>
	public static bool ProvisionList(SPList list)
	{
		bool fUpdateReqd = false;
		if (ProvisionList(list, ref fUpdateReqd))
		{
			if (fUpdateReqd)
			{
				list.Update();
			}
			return true;
		}
		return false;
	}

	private static bool ProvisionList(SPList list, ref bool fUpdateReqd)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (!IsHoldEnabled(list.ParentWeb) || IsHoldExclusion(list))
		{
			ULS.SendTraceTag(842020961u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Hold.ProvisionList called on a web ({0}) that does not have hold enabled or on a list ({1}) that is IsHoldExclusion", list.ParentWebUrl, list.Title);
			return false;
		}
		ULS.SendTraceTag(842020962u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Hold.ProvisionList on web ({0}) and list ({1})", list.ParentWebUrl, list.Title);
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemDeleting, 1000);
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemFileMoving, 1000);
		SPField fieldToEnsure = list.ParentWeb.AvailableFields[FieldId.HoldRecordStatus];
		SPFieldCollection fields = list.Fields;
		bool flag = Records.EnsureListField(fields, fieldToEnsure);
		fUpdateReqd = fUpdateReqd || flag;
		if (!IsHoldUsed(list.ParentWeb))
		{
			MarkWebForHoldsUse(list.ParentWeb);
		}
		return true;
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="list">Reserved for internal use.</param>
	public static bool UnProvisionList(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		ULS.SendTraceTag(842020964u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Hold.UnProvisionList on web ({0}) and list ({1})", list.ParentWebUrl, list.Title);
		AllowListDeletion(list, fAllow: true);
		return true;
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="web">Reserved for internal use.</param>
	public static bool ProvisionWeb(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		CultureUtility.RunWithWebCulture(web, delegate
		{
			ULS.SendTraceTag(842020965u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Hold.ProvisionWeb on web ({0})", web.ServerRelativeUrl);
			SPList sPList = Utility.UniqueListManager.GetList("HoldListID", web, fThrowIfNotFound: false);
			if (sPList == null)
			{
				sPList = CreateHoldsList(web);
				ProvisionFieldsForHoldsList(sPList);
				ProtectSpecialList(sPList);
			}
			AddEventHandlersForHoldsList(sPList);
			sPList.Audit.AuditFlags = SPAuditMaskType.All;
			sPList.Audit.Update();
			SPList list = Utility.UniqueListManager.GetList("HoldReportsListID", web, fThrowIfNotFound: false);
			if (list == null)
			{
				list = CreateHoldReportsList(web);
				ProvisionFieldsForHoldsReportList(list);
				list.EnableVersioning = true;
				ProtectSpecialList(list);
			}
			web.Audit.AuditFlags = SPAuditMaskType.All;
			web.Audit.Update();
			MarkWebForHoldsUse(web);
			if (web.Site.RootWeb.ID == web.ID && string.Compare(web.WebTemplate, "OFFILE", StringComparison.OrdinalIgnoreCase) == 0)
			{
				SetLockHoldItemsProperty(web.Site, isLocked: false);
			}
			EnableHoldsAndBlockDelete(web, sPList, isOnUpgrade: false);
		});
		return true;
	}

	private static SPList CreateHoldsList(SPWeb web)
	{
		return Utility.UniqueListManager.EnsureSetupList("HoldListID", web, "$Resources:dlccore, HoldsListName;", "$Resources:dlccore, HoldsListDescription;", EcmCommonUrls.Id.HoldsList, SPListTemplateType.GenericList, fOnQuickLaunch: false, fHidden: true);
	}

	private static SPList CreateHoldReportsList(SPWeb web)
	{
		return Utility.UniqueListManager.EnsureSetupList("HoldReportsListID", web, "$Resources:dlccore, HoldReportsListName;", "$Resources:dlccore, HoldReportsListDescription;", EcmCommonUrls.Id.HoldReports, SPListTemplateType.DocumentLibrary, fOnQuickLaunch: false, fHidden: true);
	}

	internal static void EnableHoldsAndBlockDelete(SPWeb web, SPList list, bool isOnUpgrade)
	{
		if (web.Url == web.Site.RootWeb.Url)
		{
			AddHoldsListToCache(web, list);
			AddHoldRecordSiteEventHandlers(web.Site);
		}
		else
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web.Site.RootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				AddHoldsListToCache(webElev, list);
				AddHoldRecordSiteEventHandlers(siteElev);
			});
		}
		if (!isOnUpgrade)
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				SPList sPList = webElev.Lists[list.ID];
				sPList.BreakRoleInheritance(copyRoleAssignments: false);
				sPList.AnonymousPermMask64 = SPBasePermissions.EmptyMask;
				sPList.Update();
			});
		}
	}

	private static void AddEventHandlersForHoldsList(SPList list)
	{
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "Block Delete", typeof(HoldListEventReceiver), SPEventReceiverType.ItemDeleting, 1000);
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "New Hold", typeof(HoldListEventReceiver), SPEventReceiverType.ItemAdded, 1000);
		ULS.SendTraceTag(1647930990u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Block Delete & Item Added event receivers added to List {0}.", list.RootFolder.Url);
	}

	private static void AddHoldRecordSiteEventHandlers(SPSite site)
	{
		SPEventReceiverDefinitionCollection eventReceivers = site.EventReceivers;
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(eventReceivers, "ECM_HoldRecordPropertyPurgeEventReceiver", typeof(HoldRecordSiteEventReceiver), SPEventReceiverType.ItemAdding, 1000);
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(eventReceivers, "Web Deletion", typeof(HoldWebEventReceiver), SPEventReceiverType.WebDeleting, 1000);
		ULS.SendTraceTag(1698195065u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Block Web Delete (WebDeleting) & Purge Records and Holds Properties (ItemAdding) event handlers added to SPSite : {0}", site.Url);
	}

	internal static void ProvisionFieldsForHoldsReportList(SPList list)
	{
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(list, HoldsReportListColumn_SiteUrl, HoldsReportListColumn_SiteUrlFieldDef, fAddToDefaultView: true, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(list, HoldsReportListColumn_HoldItem, HoldsReportListColumn_HoldItemFieldDef, fAddToDefaultView: false, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(list, HoldsReportListColumn_HoldItemUrl, HoldsReportListColumn_HoldItemUrlFieldDef, fAddToDefaultView: false, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		list.Views.Add(SPUtility.GetLocalizedString("$Resources:dlccore, HoldReports_HoldViewName;", null, list.ParentWeb.Language), list.DefaultView.ViewFields.ToStringCollection(), holdReportGroupbyHoldsQuery, maxItemsInView, bPaged: true, bMakeViewDefault: true);
	}

	private static void ProvisionFieldsForHoldsList(SPList list)
	{
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(list, HoldsListColumn_Description, HoldsListColumn_DescriptionFieldDef, fAddToDefaultView: true, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(list, HoldsListColumn_ManagedBy, HoldsListColumn_ManagedByFieldDef, fAddToDefaultView: true, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(list, HoldsListColumn_HoldStatusInternal, HoldsListColumn_HoldStatusInternalFieldDef, fAddToDefaultView: true, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		Microsoft.Office.DocumentManagement.CommonUtility.EnsureSetupListField(list, HoldsListColumn_HoldSearchQueries, HoldsListColumn_HoldSearchQueriesFieldDef, fAddToDefaultView: false, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		Utility.EnsureSetupListDefaultView(list, new string[4] { "LinkTitle", HoldsListColumn_Description, HoldsListColumn_ManagedBy, HoldsListColumn_HoldStatusInternal }, fTryType: false);
	}

	private static void MarkWebForHoldsUse(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (!web.Properties.ContainsKey("IsHoldEnabled"))
		{
			ULS.SendTraceTag(842020966u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "s_strWebProp_IsHoldEnabled was not set on web ({0}), setting", web.ServerRelativeUrl);
			web.Properties.Add("IsHoldEnabled", "true");
			web.Properties.Update();
		}
	}

	public static void NominateEdiscoverySuscriptionHub(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		SPSiteSubscription siteSubscription = site.SiteSubscription;
		if (siteSubscription == null)
		{
			throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionNoSubscriptionForSite));
		}
		SPServiceContext context = SPServiceContext.GetContext(site);
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(context);
		if (settings.TryGetProperty("eDiscovery_SiteSubscription_Hub", out Guid value) && value != site.ID)
		{
			using SPSite sPSite = new SPSite(value);
			sPSite.RootWeb.AllowUnsafeUpdates = true;
			sPSite.RootWeb.Properties["Is_eDiscovery_SiteSubscription_Hub"] = bool.FalseString;
			sPSite.RootWeb.Properties.Update();
		}
		SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
		if (local != null)
		{
			SPSiteSubscriptionPropertyCollection properties = local.GetProperties(siteSubscription);
			properties.SetValue("eDiscovery_SiteSubscription_Hub", site.ID);
			properties.Update();
		}
		site.RootWeb.AllowUnsafeUpdates = true;
		site.RootWeb.Properties["Is_eDiscovery_SiteSubscription_Hub"] = bool.TrueString;
		site.RootWeb.Properties.Update();
	}

	public static SPSite GetEdiscoveryHub(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		SPSiteSubscription siteSubscription = site.SiteSubscription;
		if (siteSubscription == null)
		{
			throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionNoSubscriptionForSite));
		}
		SPSite result = null;
		SPServiceContext context = SPServiceContext.GetContext(site);
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(context);
		if (settings.TryGetProperty("eDiscovery_SiteSubscription_Hub", out Guid value))
		{
			result = new SPSite(value);
		}
		return result;
	}

	internal static bool IsEdiscoverySubscriptionHub(SPSite site)
	{
		try
		{
			string value = site.RootWeb.Properties["Is_eDiscovery_SiteSubscription_Hub"];
			if (!string.IsNullOrEmpty(value) && bool.TryParse(value, out var result))
			{
				return result;
			}
		}
		catch
		{
		}
		return false;
	}

	internal static void EnableEdiscoveryForAllSubscriptionSites(SPList clawHoldsList)
	{
		SPSiteSubscription siteSubscription = clawHoldsList.ParentWeb.Site.SiteSubscription;
		SPSiteSubscriptionSiteCollection sites = siteSubscription.Sites;
		IEnumerator<SPSite> typedEnumerator = sites.GetTypedEnumerator<SPSite>();
		while (typedEnumerator.MoveNext())
		{
			SPWeb rootWeb = typedEnumerator.Current.RootWeb;
			rootWeb.AllowUnsafeUpdates = true;
			AddHoldsListToCache(rootWeb, clawHoldsList);
			AddHoldRecordSiteEventHandlers(typedEnumerator.Current);
		}
	}

	internal static void SaveSearchScopeOnHub(string searchScope, SPSite hubSite)
	{
		hubSite.RootWeb.Properties["eDiscovery_SiteSubscription_SearchScope"] = searchScope;
		hubSite.RootWeb.Properties.Update();
	}

	internal static string RetrieveSearchScopeOnHub(SPSite hubSite)
	{
		return hubSite.RootWeb.Properties["eDiscovery_SiteSubscription_SearchScope"];
	}

	public static void RegisterCustomHoldProcessor(string strAssembly, string strClass, SPWebApplication webApp)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(strAssembly, "strAssembly");
		CommonUtilities.ConfirmNotNullOrEmptyString(strClass, "strClass");
		CommonUtilities.ConfirmNotNull(webApp, "webApp");
		IHoldsHandler value = Utility.CreateInstanceOfType<IHoldsHandler>(strAssembly, strClass, fThrowOnError: true, fCacheInstances: true);
		CommonUtilities.ConfirmNotNull(value, "ihhInstance");
		List<string> list = new List<string>(2);
		list.Add(strAssembly);
		list.Add(strClass);
		webApp.Properties["_eDiscovery_CustomHoldsProcessor"] = list;
		webApp.Update();
	}

	public static void UnRegisterCustomHoldProcessor(SPWebApplication webApp)
	{
		CommonUtilities.ConfirmNotNull(webApp, "webApp");
		webApp.Properties["_eDiscovery_CustomHoldsProcessor"] = null;
		webApp.Update();
	}

	internal static IHoldsHandler GetCustomHoldHandler(SPWebApplication webApp)
	{
		CommonUtilities.ConfirmNotNull(webApp, "webApp");
		IHoldsHandler result = null;
		object obj = webApp.Properties["_eDiscovery_CustomHoldsProcessor"];
		if (obj != null)
		{
			List<string> list = null;
			try
			{
				list = (List<string>)obj;
				string text = list[0];
				string text2 = list[1];
				if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2))
				{
					result = Utility.CreateInstanceOfType<IHoldsHandler>(text, text2, fThrowOnError: true, fCacheInstances: true);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(947482723u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Error Getting custom hold processor " + ex.Message, null);
			}
		}
		return result;
	}

	public static bool GetLockHoldItemsProperty(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		string strA = site.RootWeb.Properties[s_strLockHoldItemsSettingString];
		if (string.Compare(strA, bool.FalseString, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return false;
		}
		return true;
	}

	public static void SetLockHoldItemsProperty(SPSite site, bool isLocked)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		site.RootWeb.Properties[s_strLockHoldItemsSettingString] = isLocked.ToString();
		site.RootWeb.Properties.Update();
	}

	internal static string HoldItemDisplayName(SPListItem hold, bool withWeb)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (withWeb)
		{
			stringBuilder.Append(hold.Web.Title);
			stringBuilder.Append(" : ");
			stringBuilder.Append(hold.Title);
		}
		else
		{
			stringBuilder.Append(hold.Title);
		}
		return stringBuilder.ToString();
	}

	internal static SPListItem GetHoldFromUrl(SPSite site, ref SPSite hubSite, string holdUrl, out SPWeb web)
	{
		SPList sPList = null;
		string holdListUrl = holdUrl.Substring(0, holdUrl.LastIndexOf('/'));
		string value = holdUrl.Substring(holdUrl.LastIndexOf('/') + 1);
		sPList = GetListFromHoldUrl(site, ref hubSite, holdListUrl, out web);
		return sPList.GetItemById(Convert.ToInt32(value, NumberFormatInfo.InvariantInfo));
	}

	internal static void RemoveHoldsFromCache(SPWeb web, StringCollection scHoldsToRemove)
	{
		string blob = web.Site.RootWeb.Properties["_Holds_List_Cache_"];
		StringCollection stringCollection = DeserializeHoldCache(blob);
		StringEnumerator enumerator = scHoldsToRemove.GetEnumerator();
		while (enumerator.MoveNext())
		{
			stringCollection.Remove(enumerator.Current);
		}
		StringEnumerator enumerator2 = stringCollection.GetEnumerator();
		StringBuilder stringBuilder = new StringBuilder();
		while (enumerator2.MoveNext())
		{
			stringBuilder.Append(enumerator2.Current);
			stringBuilder.Append(';');
		}
		web.Site.RootWeb.Properties["_Holds_List_Cache_"] = stringBuilder.ToString();
	}

	internal static void GetApplicableHoldsListUrls(SPWeb web, out StringCollection scApplicableChildHolds, out StringCollection scApplicableParentHolds)
	{
		scApplicableChildHolds = new StringCollection();
		scApplicableParentHolds = new StringCollection();
		string blob = web.Site.RootWeb.Properties["_Holds_List_Cache_"];
		StringCollection stringCollection = DeserializeHoldCache(blob);
		bool isChildHold = false;
		bool isParentHold = false;
		if (stringCollection == null || stringCollection.Count <= 0)
		{
			return;
		}
		StringEnumerator enumerator = stringCollection.GetEnumerator();
		while (enumerator.MoveNext())
		{
			if (IsThisHoldApplicable(web, enumerator.Current, out isChildHold, out isParentHold))
			{
				if (isChildHold)
				{
					scApplicableChildHolds.Add(enumerator.Current);
				}
				if (isParentHold)
				{
					scApplicableParentHolds.Add(enumerator.Current);
				}
			}
		}
	}

	private static bool IsThisHoldApplicable(SPWeb web, string holdUrl, out bool isChildHold, out bool isParentHold)
	{
		bool result = false;
		isChildHold = false;
		isParentHold = false;
		string additionalNodes = ParseUrlAndGetHoldType(holdUrl, out var bIsLocalHold);
		if (bIsLocalHold)
		{
			additionalNodes = SPUrlUtility.CombineUrl(web.Site.ServerRelativeUrl, additionalNodes);
			string text = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, "/");
			string webUrlFromRelativeHoldUrl = GetWebUrlFromRelativeHoldUrl(additionalNodes);
			if (webUrlFromRelativeHoldUrl.StartsWith(text, StringComparison.OrdinalIgnoreCase))
			{
				result = true;
				isChildHold = true;
			}
			if (text.StartsWith(webUrlFromRelativeHoldUrl, StringComparison.OrdinalIgnoreCase))
			{
				result = true;
				isParentHold = true;
			}
		}
		else
		{
			result = true;
			isParentHold = true;
		}
		return result;
	}

	internal static SPList GetListFromHoldUrl(SPSite localSite, ref SPSite hubSite, string holdListUrl, out SPWeb web)
	{
		SPList result = null;
		SPSite sPSite = null;
		bool flag = false;
		web = null;
		hubSite = null;
		if (localSite == null)
		{
			throw new ArgumentException("localSite");
		}
		string additionalNodes = ParseUrlAndGetHoldType(holdListUrl, out var bIsLocalHold);
		string text = null;
		if (bIsLocalHold)
		{
			sPSite = localSite;
		}
		else
		{
			if (hubSite == null)
			{
				flag = true;
				hubSite = GetEdiscoveryHub(localSite);
			}
			sPSite = hubSite;
		}
		if (sPSite != null)
		{
			additionalNodes = SPUrlUtility.CombineUrl(sPSite.ServerRelativeUrl, additionalNodes);
			text = GetWebUrlFromRelativeHoldUrl(additionalNodes);
			web = sPSite.OpenWeb(text);
			try
			{
				result = web.GetList(additionalNodes);
			}
			catch
			{
				if (flag && hubSite != null)
				{
					hubSite.Close();
					hubSite = null;
				}
				web.Close();
				web = null;
				throw;
			}
		}
		return result;
	}

	private static void AddHoldsListToCache(SPWeb web, SPList list)
	{
		string text = web.Properties["_Holds_List_Cache_"];
		string holdSpecificUrl = GetHoldSpecificUrl(web.Site, list);
		string text2 = AddItemToHoldCache(holdSpecificUrl, text);
		if (text2 != text)
		{
			web.Properties["_Holds_List_Cache_"] = text2;
			web.Properties.Update();
			ULS.SendTraceTag(1647930992u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "List {0} added to the holdslist cache for the rootweb {1}. New cache value {2}", list.RootFolder.Url, web.Url, text2);
		}
	}

	/// <summary>Gets the list where the holds are stored for the specified Records Center.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list where the holds are stored for this Records Center.</returns>
	/// <param name="web">The Records Center for which you want the list where the holds are stored.</param>
	public static SPList GetHoldsList(SPWeb web)
	{
		return GetHoldsList(web, fThrowIfNotFound: true);
	}

	internal static SPList GetHoldsList(SPWeb web, bool fThrowIfNotFound)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return Utility.UniqueListManager.GetList("HoldListID", web, fThrowIfNotFound, PolicyResourceManager.Ids.ExceptionNoPermissionsOnHoldsList);
	}

	internal static SPListItem GetHold(SPWeb web, int holdID)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPList holdsList = GetHoldsList(web);
		if (holdsList == null)
		{
			throw new ArgumentException("web");
		}
		return holdsList.GetItemById(holdID);
	}

	internal static string GetHoldItemDisplayUrl(SPListItem hold)
	{
		string baseUrlPath = SPUrlUtility.CombineUrl(hold.ParentList.ParentWeb.Url, "/");
		baseUrlPath = SPUrlUtility.CombineUrl(baseUrlPath, hold.ParentList.RootFolder.Url);
		return SPUrlUtility.CombineUrl(baseUrlPath, "/DispForm.aspx?ID=" + hold.ID);
	}

	internal static HoldInfo[] GetExternalHoldsInfo(string siteUrl)
	{
		OfficialFileProxy officialFileProxy = new OfficialFileProxy(siteUrl);
		officialFileProxy.Credentials = CredentialCache.DefaultCredentials;
		return officialFileProxy.GetHoldsInfo();
	}

	internal static bool SendFile(string officialFileWsUrl, SPListItem itemToSend, string holdDisplayUrl, string holdIdString, string comments, string holdSearchQuery, string searchContextUrl, out string strMessage)
	{
		if (string.IsNullOrEmpty(officialFileWsUrl))
		{
			throw new ArgumentNullException("officialFileWsUrl");
		}
		if (itemToSend == null)
		{
			throw new ArgumentNullException("itemToSend");
		}
		if (string.IsNullOrEmpty(holdDisplayUrl))
		{
			throw new ArgumentNullException("holdDisplayUrl");
		}
		strMessage = string.Empty;
		RecordsRepositoryProperty[] properties = null;
		bool fileSubmittedSuccessfully = false;
		string additionalInfo = string.Empty;
		Uri itemUri = new Uri(SPUrlUtility.CombineUrl(itemToSend.Web.Url, itemToSend.File.Url));
		string contentType = itemToSend.ContentType.ToString();
		Uri destinationUri = new Uri(officialFileWsUrl);
		SPUser currentUser = itemToSend.Web.CurrentUser;
		string strCurrentUser = ((currentUser.LoginName == "SHAREPOINT\\system") ? string.Empty : currentUser.Name);
		CommonUtilities.RunWithElevatedSiteAndWebEx(itemToSend.Web.Site, itemToSend.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
		{
			SPListItem sPListItem = itemToSend;
			if (isNewUserToken)
			{
				sPListItem = CommonUtilities.GetListItemFromWeb(webElev, itemToSend.Url);
			}
			properties = RecordsRepositoryPropertiesFromListItem(sPListItem, holdDisplayUrl, comments, holdIdString, holdSearchQuery, searchContextUrl);
			SPFile.SendToOfficialFile(webElev, itemUri, sPListItem.File.OpenBinary(), properties, contentType, destinationUri, strCurrentUser, SPOfficialFileSubmissionMode.Manual, delegate(XmlDocument xmlDataResponse)
			{
				string strMessage2 = string.Empty;
				fileSubmittedSuccessfully = AddToHold.AnalyzeSubmissionResult(xmlDataResponse, out strMessage2);
			}, out additionalInfo);
		});
		return fileSubmittedSuccessfully;
	}

	internal static RecordsRepositoryProperty[] RecordsRepositoryPropertiesFromListItem(SPListItem item, string holdItemUrl, string holdComments, string holdIdString, string holdSearchQuery, string searchContextUrl)
	{
		List<RecordsRepositoryProperty> propertiesForSubmission = SPOfficialFileHost.GetPropertiesForSubmission(item, SPOfficialFileAction.Copy, bIncludeAuditHistory: true, false);
		RecordsRepositoryProperty recordsRepositoryProperty = new RecordsRepositoryProperty();
		recordsRepositoryProperty.Name = SubmitFileHoldUrlPropertyName;
		recordsRepositoryProperty.Value = holdItemUrl;
		recordsRepositoryProperty.Type = OfficialFileCore.CustomContentType;
		recordsRepositoryProperty.Other = string.Empty;
		propertiesForSubmission.Add(recordsRepositoryProperty);
		recordsRepositoryProperty = new RecordsRepositoryProperty();
		recordsRepositoryProperty.Name = SubmitFileHoldCommentPropertyName;
		recordsRepositoryProperty.Value = holdComments;
		recordsRepositoryProperty.Type = OfficialFileCore.CustomContentType;
		recordsRepositoryProperty.Other = string.Empty;
		propertiesForSubmission.Add(recordsRepositoryProperty);
		recordsRepositoryProperty = new RecordsRepositoryProperty();
		recordsRepositoryProperty.Name = SubmitFileHoldIdPropertyName;
		recordsRepositoryProperty.Value = holdIdString;
		recordsRepositoryProperty.Type = OfficialFileCore.CustomContentType;
		recordsRepositoryProperty.Other = string.Empty;
		propertiesForSubmission.Add(recordsRepositoryProperty);
		recordsRepositoryProperty = new RecordsRepositoryProperty();
		recordsRepositoryProperty.Name = SubmitFileHoldSearchQuery;
		recordsRepositoryProperty.Value = holdSearchQuery;
		recordsRepositoryProperty.Type = OfficialFileCore.CustomContentType;
		recordsRepositoryProperty.Other = string.Empty;
		propertiesForSubmission.Add(recordsRepositoryProperty);
		recordsRepositoryProperty = new RecordsRepositoryProperty();
		recordsRepositoryProperty.Name = SubmitFileHoldSearchContextUrl;
		recordsRepositoryProperty.Value = searchContextUrl;
		recordsRepositoryProperty.Type = OfficialFileCore.CustomContentType;
		recordsRepositoryProperty.Other = string.Empty;
		propertiesForSubmission.Add(recordsRepositoryProperty);
		return propertiesForSubmission.ToArray();
	}

	public static Dictionary<string, SPList> GetAllHoldsLists(SPSite site)
	{
		HoldsListCache holdsListCache = null;
		holdsListCache = new HoldsListCache(site);
		return holdsListCache.HoldsLists;
	}

	internal static void AddSearchQueryToHold(SPListItem hold, string strSearchQueryToAdd, string strContextUrl, DateTime time)
	{
		if (hold == null)
		{
			throw new ArgumentNullException("hold");
		}
		if (strSearchQueryToAdd == null)
		{
			throw new ArgumentNullException("strSearchQueryToAdd");
		}
		bool flag = true;
		string text = (string)hold[HoldsListColumn_HoldSearchQueries];
		SearchQueries searchQueries = new SearchQueries();
		if (!string.IsNullOrEmpty(text))
		{
			try
			{
				searchQueries.DeserializeSearchQueries(text);
				foreach (SearchInfo query in searchQueries.QueryList)
				{
					if (string.Compare(query.Query, strSearchQueryToAdd, StringComparison.OrdinalIgnoreCase) == 0 && string.Compare(query.ContextUrl, strContextUrl, StringComparison.OrdinalIgnoreCase) == 0)
					{
						ULS.SendTraceTag(1650669410u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Search with Query = '{0}' has been already performed hence not updating the SearchQueries", strSearchQueryToAdd);
						flag = false;
						break;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1650669411u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to deserialize the search queries. Input param strSearchQueries = {0}. Exception : {1} StackTrace: {2}", text, ex.Message, ex.StackTrace);
			}
		}
		if (flag)
		{
			SearchInfo searchInfo = new SearchInfo();
			searchInfo.Query = strSearchQueryToAdd;
			searchInfo.ContextUrl = strContextUrl;
			searchInfo.DatePerfomed = ReportBase.StrPrettyPrint(time);
			searchQueries.QueryList.Add(searchInfo);
			hold[HoldsListColumn_HoldSearchQueries] = searchQueries.SerializeSearchQueries();
			hold.Update();
			ULS.SendTraceTag(1650669412u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "New search query : {0} added to hold {1} successfully.", strSearchQueryToAdd, hold.Url);
		}
	}

	public static List<SPList> GetApplicableHoldsLists(SPWeb web)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		List<SPList> list = null;
		using (HoldsListCache holdsListCache = GetApplicableHoldsListsInternal(web))
		{
			if (holdsListCache != null)
			{
				list = new List<SPList>();
				Dictionary<string, SPList>.Enumerator enumerator = holdsListCache.HoldsLists.GetEnumerator();
				while (enumerator.MoveNext())
				{
					list.Add(enumerator.Current.Value);
					ULS.SendTraceTag(1647930993u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.VerboseEx, "GetApplicableHoldsLists : Following holds list obtained : {0}", enumerator.Current.Value);
				}
			}
		}
		return list;
	}

	[Obsolete("Use GetHolds to get a list of all hold items")]
	public static SPFieldMultiChoiceValue GetAllHoldsForItem(SPListItem item)
	{
		return GetAllHoldsForItemInternal(item);
	}

	private static SPFieldMultiChoiceValue GetAllHoldsForItemInternal(SPListItem item)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (item.Properties == null)
		{
			throw new ArgumentException("item");
		}
		return new SPFieldMultiChoiceValue((string)item.Properties[HoldsPropertyInternalName]);
	}

	public static List<SPListItem> GetHolds(SPListItem item)
	{
		CommonUtilities.ConfirmNotNull(item, "item");
		List<SPListItem> list = null;
		if (IsItemOnHold(item))
		{
			using HoldsListCache holdsListCache = GetApplicableHoldsListsInternal(item.Web);
			if (holdsListCache != null)
			{
				SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue(IsHoldEnabled(item.ParentList) ? ((string)item.Properties[HoldsPropertyInternalName]) : "");
				if (sPFieldMultiChoiceValue.Count != 0)
				{
					list = new List<SPListItem>();
					for (int i = 0; i < sPFieldMultiChoiceValue.Count; i++)
					{
						SPListItem holdFromUrlUsingHoldsListCache = GetHoldFromUrlUsingHoldsListCache(sPFieldMultiChoiceValue[i], holdsListCache);
						list.Add(holdFromUrlUsingHoldsListCache);
					}
				}
			}
		}
		return list;
	}

	internal static HoldsListCache GetApplicableHoldsListsInternal(SPWeb web)
	{
		HoldsListCache holdsLists = null;
		SPUser currentUser = web.CurrentUser;
		try
		{
			CommonUtilities.RunElevatedIfNecessary(web.Site, web, delegate(bool elevated)
			{
				SPSite siteElev = web.Site;
				SPWeb webElev = web;
				if (elevated)
				{
					siteElev = new SPSite(web.Site.ID, web.Site.Zone, SPUserToken.SystemAccount);
					siteElev.AllowUnsafeUpdates = true;
					webElev = siteElev.OpenWeb(web.ID);
				}
				CmsSecurityUtilities.RunWithAllowUnsafeUpdates(webElev, delegate
				{
					holdsLists = new HoldsListCache(siteElev, webElev, elevated, currentUser);
				});
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1647930994u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "GetApplicableHoldsListsInternal : Encountered following exception while attempting to obtain the holds lists {0}. Stack Trace : {1}", ex.Message, ex.StackTrace);
			throw new InvalidOperationException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionNoPermissionsOnHoldsList));
		}
		return holdsLists;
	}

	internal static SPListItem GetHoldFromUrlUsingHoldsListCache(string holdUrl, HoldsListCache holdsLists)
	{
		SPList sPList = null;
		string key = holdUrl.Substring(0, holdUrl.LastIndexOf('/'));
		string value = holdUrl.Substring(holdUrl.LastIndexOf('/') + 1);
		sPList = holdsLists.HoldsLists[key];
		return sPList.GetItemById(Convert.ToInt32(value, NumberFormatInfo.InvariantInfo));
	}

	/// <summary>Gets a list of items currently on hold for the specified SharePoint site.</summary>
	/// <returns>Gets an <see cref="T:Microsoft.SharePoint.SPList" /> object that represents a list of the items on hold for the specified site.</returns>
	/// <param name="web">The site for which you want the holds report.</param>
	public static SPList GetHoldReportsList(SPWeb web)
	{
		return GetHoldReportsList(web, fThrowIfNotFound: true);
	}

	internal static SPList GetHoldReportsList(SPWeb web, bool fThrowIfNotFound)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return Utility.UniqueListManager.GetList("HoldReportsListID", web, fThrowIfNotFound, PolicyResourceManager.Ids.IDS_Null);
	}

	/// <summary>Applies the specified hold to the specified document.</summary>
	/// <param name="holdID">The integer that identifies the list item that represents the hold.</param>
	/// <param name="item">The document to which you want the specified hold applied.</param>
	/// <param name="comments">Any comment you want to write to the audit log when the hold is applied to the specified document.</param>
	[Obsolete("Use SetHold(item, hold, comments)")]
	public static void SetHold(int holdID, SPListItem item, string comments)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		SetHold(item, GetHold(item.Web, holdID), comments);
	}

	/// <summary>Applies the specified hold to all the specified items.</summary>
	/// <returns>A Boolean value that represents whether the hold was successfully applied to the specified items.</returns>
	/// <param name="holdID">The integer that identifies the list item that represents the hold.</param>
	/// <param name="items">A collection of the list items to which you want the specified hold applied.</param>
	/// <param name="comments">Any comment you want to write to the audit log when the hold is applied to the specified documents.</param>
	[Obsolete("Use SetHold(items, hold, comments)")]
	public static bool SetHold(int holdID, SPListItemCollection items, string comments)
	{
		if (items == null)
		{
			throw new ArgumentNullException("items");
		}
		bool result = true;
		if (items.Count > 0)
		{
			result = SetHold(items, GetHold(items[0].Web, holdID), comments);
		}
		return result;
	}

	public static void SetHold(SPListItem item, SPListItem hold, string comments)
	{
		MonitoredScopeWrapper.RunWithMonitoredScope("Hold.SetHold", 20, delegate
		{
			SetHoldInternal(item, hold, comments, validate: true);
		});
	}

	private static void SetHoldsParameterValidation(SPListItem item, SPListItem hold)
	{
		SPWeb web = hold.Web;
		SPWeb web2 = item.Web;
		string value = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, "/");
		string text = SPUrlUtility.CombineUrl(web2.ServerRelativeUrl, "/");
		if (!text.StartsWith(value, StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.InvalidHold));
		}
		SPList holdsList = GetHoldsList(web);
		if (hold.ParentList.ID != holdsList.ID)
		{
			throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.InvalidHold));
		}
	}

	internal static void SetHoldInternal(SPListItem item, SPListItem hold, string comments, bool validate)
	{
		CommonUtilities.ConfirmNotNull(item, "item");
		CommonUtilities.ConfirmNotNull(hold, "hold");
		if (validate)
		{
			SetHoldsParameterValidation(item, hold);
		}
		SPList list = item.ParentList;
		SPWeb sPWeb = list.ParentWeb;
		SPSite site = sPWeb.Site;
		string itemUrl = SPUrlUtility.CombineUrl(sPWeb.ServerRelativeUrl, item.Url);
		string strHoldID = GetHoldSpecificUrl(site, hold);
		ULS.SendTraceTag(842020967u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Seting hold ({0}) on list item ({1}), comments: {2}", strHoldID, itemUrl, string.IsNullOrEmpty(comments) ? "(empty)" : comments);
		if (item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.Folder))
		{
			throw new InvalidOperationException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionNoHoldOnFolder));
		}
		if (item.FileSystemObjectType == SPFileSystemObjectType.File && item.File != null && item.File.LockType != SPFile.SPLockType.None)
		{
			throw new InvalidOperationException();
		}
		item.CheckPermissions(SPBasePermissions.EditListItems);
		IHoldsHandler customHoldHandler = GetCustomHoldHandler(site.WebApplication);
		HoldHandlerResult holdHandlerResult = HoldHandlerResult.SuccessContintueProcessing;
		if (customHoldHandler != null)
		{
			try
			{
				holdHandlerResult = customHoldHandler.OnSetHold(item, hold);
				ULS.SendTraceTag(2020569201u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Custom Hold Processor returned : {0}", new object[1] { holdHandlerResult.ToString() }));
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(947482724u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Custom Hold Processor has thrown following exception : {0}", new object[1] { ex.Message }));
				throw;
			}
			if (holdHandlerResult == HoldHandlerResult.Cancel)
			{
				return;
			}
		}
		if (hold[HoldsListColumn_HoldStatusInternal] != null)
		{
			ULS.SendTraceTag(842020970u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Item ({0}) passed to SetHold but hold is not active.", itemUrl);
			throw new InvalidOperationException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionHoldPendingRelease));
		}
		bool flag = false;
		try
		{
			bool flag2 = false;
			bool flag3 = item.File != null;
			SPFile.SPCheckOutType currentCheckOutType = SPFile.SPCheckOutType.None;
			if (flag3)
			{
				currentCheckOutType = item.File.CheckOutType;
			}
			if (flag3 && currentCheckOutType != SPFile.SPCheckOutType.None && !Utility.IsFileCheckedOutByUser(item.File, 1073741823))
			{
				ULS.SendTraceTag(842020971u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Item ({0}) is checked out ({1}), checking in.", itemUrl, (int)item.File.CheckOutType);
				item.File.CheckIn(Utility.GetResourceString(PolicyResourceManager.Ids.HoldForcedCheckIn));
				if (item.FileSystemObjectType == SPFileSystemObjectType.File && item.File != null && item.File.LockType != SPFile.SPLockType.None)
				{
					throw new InvalidOperationException();
				}
				currentCheckOutType = SPFile.SPCheckOutType.None;
				flag2 = true;
			}
			bool fHoldEnabledList = IsHoldEnabled(list);
			bool fHasItemsOnHold = fHoldEnabledList && HasItemsOnHold(list);
			if (!fHoldEnabledList || !fHasItemsOnHold)
			{
				CommonUtilities.RunWithElevatedSiteAndWebEx(site, sPWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
				{
					SPList sPList = webElev.Lists[list.ID];
					bool fUpdateReqd = false;
					if (!fHoldEnabledList)
					{
						ULS.SendTraceTag(842020968u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "ParentList ({0}) currently not flagged as having items on hold, Flagging as having items on hold (due to item: {1})", sPList.ID.ToString("B", CultureInfo.InvariantCulture), itemUrl);
						if (!ProvisionList(sPList, ref fUpdateReqd))
						{
							throw new InvalidOperationException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionHoldNotEnabledForList));
						}
					}
					if (!fHasItemsOnHold)
					{
						SPFolder rootFolder = sPList.RootFolder;
						rootFolder.Properties["HasItemsOnHold"] = bool.TrueString;
						rootFolder.Update();
						sPList.AllowDeletion = false;
						fUpdateReqd = true;
					}
					if (fUpdateReqd)
					{
						sPList.Update();
					}
				});
				sPWeb = site.OpenWeb(sPWeb.ID);
				flag = true;
				flag2 = true;
			}
			if (flag2)
			{
				item = sPWeb.GetListItem(itemUrl);
				list = item.ParentList;
			}
			SPFieldMultiChoiceValue allHoldsForItemInternal = GetAllHoldsForItemInternal(item);
			if (IsItemOnHold(allHoldsForItemInternal, strHoldID))
			{
				ULS.SendTraceTag(842020969u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "Item ({0}) already on hold.", itemUrl);
				throw new AlreadyOnHoldException();
			}
			if (HoldHandlerResult.SuccessContintueProcessing == holdHandlerResult)
			{
				CommonUtilities.RunWithElevatedSiteAndWebEx(sPWeb.Site, sPWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
				{
					SPListItem itemElev = item;
					if (isNewUserToken)
					{
						itemElev = CommonUtilities.GetListItemFromWeb(webElev, item.Url);
					}
					AddtoHoldsAsSystem(itemElev, strHoldID, currentCheckOutType);
				});
			}
			ULS.SendTraceTag(4035484u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully set hold {0} on item {1}.", hold.Title, item.Url);
			Utility.WriteItemCustomAuditEvent(list, itemUrl, PolicyResourceManager.Ids.AuditEvent_ItemHoldSet, PolicyResourceManager.Ids.AuditSource_Hold, string.Format(CultureInfo.InvariantCulture, "<data HoldId='{0}'><HoldName>{1}</HoldName><UserComments>{2}</UserComments></data>", new object[3] { strHoldID, hold.Title, comments }));
		}
		finally
		{
			if (sPWeb != null && flag)
			{
				sPWeb.Close();
			}
		}
	}

	private static void AddtoHoldsAsSystem(SPListItem itemElev, string holdUrl, SPFile.SPCheckOutType currentCheckOutType)
	{
		bool flag = false;
		SPList parentList = itemElev.ParentList;
		SPWeb web = itemElev.Web;
		SPSite site = web.Site;
		string url = itemElev.Url;
		string text = "(empty)";
		bool flag2 = false;
		bool flag3 = itemElev.File != null;
		if (flag3 && !string.IsNullOrEmpty(itemElev.File.Name))
		{
			text = itemElev.File.Name;
		}
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			if (flag3 && currentCheckOutType != SPFile.SPCheckOutType.None)
			{
				itemElev.File.UndoCheckOut();
				ULS.SendTraceTag(963851629u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Undo Checkout for Item (File) Name: {0}: URL : {1}", text, url);
				flag = true;
				itemElev = CommonUtilities.GetListItemFromWeb(web, url);
			}
			SPFieldMultiChoiceValue allHoldsForItemInternal = GetAllHoldsForItemInternal(itemElev);
			allHoldsForItemInternal.Add(holdUrl);
			itemElev.Properties[HoldsPropertyInternalName] = allHoldsForItemInternal.ToString();
			ULS.SendTraceTag(963851630u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Item's (URL : {0}) hold property updated. New value : {1}", url, allHoldsForItemInternal.ToString());
			bool flag4 = IsItemOnHold(itemElev);
			if (!flag4)
			{
				ULS.SendTraceTag(963851631u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Adding item to hold");
				Records.SetHoldStatus(itemElev, value: true);
				Records.BlockItemForDeletionAsSystem(itemElev, HoldsLockName, blockItem: true, updateNow: false);
				ULS.SendTraceTag(963851632u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Delete lock : {0} added to item URL : {1}", HoldsLockName, url);
				if (parentList.Fields.ContainsField(Expiration.ExpirationDateSavedFieldInternalName) && itemElev[Expiration.ExpirationDateFieldInternalName] != null && (!parentList.Fields.ContainsField(Policy.ExemptFieldInternalName) || !Policy.IsItemExempt(itemElev)))
				{
					itemElev[Expiration.ExpirationDateSavedFieldInternalName] = itemElev[Expiration.ExpirationDateFieldInternalName];
					itemElev[Expiration.ExpirationDateFieldInternalName] = null;
					ULS.SendTraceTag(963851633u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Expiration date moved to field {0} from {1}", Expiration.ExpirationDateSavedFieldInternalName.ToString(), Expiration.ExpirationDateFieldInternalName.ToString());
				}
			}
			if (!flag4 && GetLockHoldItemsProperty(site))
			{
				if (!Records.GetBoolIprProperty(parentList, "ecm_ListReadyForLocking"))
				{
					Records.ConfigureListForLockingAsSystem(parentList);
					if (itemElev.File == null || itemElev.File.ParentFolder == itemElev.ParentList.RootFolder)
					{
						itemElev.SystemUpdate();
						itemElev = CommonUtilities.GetListItemFromWeb(web, url);
					}
				}
				Records.LockItemAsSystem(itemElev, web, HoldsLockName);
				ULS.SendTraceTag(963851634u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Edit lock : {0} added to item URL : {1}", HoldsLockName, url);
				flag2 = true;
			}
			else
			{
				itemElev.SystemUpdate();
			}
			if (!flag2 && flag && flag3)
			{
				itemElev.File.CheckOut();
				ULS.SendTraceTag(963851635u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Checkout Item (File) Name: {0}: URL : {1}", text, url);
			}
		}
	}

	private static void RemoveFromHoldsAsSystem(SPListItem itemElev, SPFieldMultiChoiceValue holdsNewValue)
	{
		bool flag = false;
		bool flag2 = true;
		SPWeb web = itemElev.Web;
		SPList parentList = itemElev.ParentList;
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			if (itemElev.File != null && Utility.IsFileCheckedOutByUser(itemElev.File, 1073741823) && Utility.HasCheckedInVersion(itemElev.File))
			{
				itemElev.File.UndoCheckOut();
				ULS.SendTraceTag(963851636u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Undo Checkout for Item (File) Name: {0}: URL : {1}", string.IsNullOrEmpty(itemElev.File.Name) ? "(empty)" : itemElev.File.Name, itemElev.Url);
				flag = true;
				itemElev = CommonUtilities.GetListItemFromWeb(web, itemElev.Url);
			}
			if (holdsNewValue.Count == 0)
			{
				ULS.SendTraceTag(963851637u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Number of holds on item = 0. Proceeding to clear locks");
				Records.SetHoldStatus(itemElev, value: false);
				Records.BlockItemForDeletionAsSystem(itemElev, HoldsLockName, blockItem: false, updateNow: false);
				ULS.SendTraceTag(963851638u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Delete lock : {0} removed from item URL : {1}", HoldsLockName, itemElev.Url);
				itemElev.Properties[HoldsPropertyInternalName] = null;
				ULS.SendTraceTag(963851639u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Item holds updated. Item not on any hold.");
				if (parentList.Fields.ContainsField(Expiration.ExpirationDateSavedFieldInternalName) && itemElev[Expiration.ExpirationDateSavedFieldInternalName] != null && (!parentList.Fields.ContainsField(Policy.ExemptFieldInternalName) || !Policy.IsItemExempt(itemElev)))
				{
					itemElev[Expiration.ExpirationDateFieldInternalName] = itemElev[Expiration.ExpirationDateSavedFieldInternalName];
					itemElev[Expiration.ExpirationDateSavedFieldInternalName] = null;
					ULS.SendTraceTag(963851640u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Expiration date moved to field {0} from {1}", Expiration.ExpirationDateFieldInternalName.ToString(), Expiration.ExpirationDateSavedFieldInternalName.ToString());
				}
				itemElev.SystemUpdate();
				if (Records.IsLocked(itemElev))
				{
					flag2 = Records.UnlockItemAsSystem(itemElev, web, HoldsLockName, isCheckedOutToSystem: false);
					ULS.SendTraceTag(963851641u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Edit lock : {0} removed from item URL : {1}. Item still locked = {2}", HoldsLockName, itemElev.Url, flag2.ToString());
					itemElev = CommonUtilities.GetListItemFromWeb(web, itemElev.Url);
				}
			}
			else
			{
				itemElev.Properties[HoldsPropertyInternalName] = holdsNewValue.ToString();
				itemElev.SystemUpdate();
				ULS.SendTraceTag(963851642u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Item holds updated. Item still on hold.");
			}
			if (flag && flag2 && itemElev.File != null && itemElev.File.CheckOutType == SPFile.SPCheckOutType.None)
			{
				itemElev.File.CheckOut();
				ULS.SendTraceTag(963851824u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Checkout Item (File) Name: {0}: URL : {1}", string.IsNullOrEmpty(itemElev.File.Name) ? "(empty)" : itemElev.File.Name, itemElev.Url);
			}
		}
	}

	public static bool SetHold(SPListItemCollection items, SPListItem hold, string comments)
	{
		if (items == null)
		{
			throw new ArgumentNullException("items");
		}
		if (hold == null)
		{
			throw new ArgumentNullException("hold");
		}
		bool bSuccess = true;
		if (items.Count > 0)
		{
			ContentIterator contentIterator = new ContentIterator();
			contentIterator.ProcessItems(items, delegate(SPListItem item)
			{
				SetHold(item, hold, comments);
			}, delegate
			{
				bSuccess = false;
				return false;
			});
		}
		return bSuccess;
	}

	/// <summary>Releases the specified document from the specified hold.</summary>
	/// <param name="holdID">The integer that identifies the list item that represents the hold.</param>
	/// <param name="item">The document you want to releasethe specified hold from.</param>
	/// <param name="comments">Any comment you want to write to the audit log when the hold is released for the specified document.</param>
	[Obsolete("Use RemoveHold(item, hold, comments)")]
	public static void RemoveHold(int holdID, SPListItem item, string comments)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		RemoveHold(item, GetHold(item.Web, holdID), comments);
	}

	/// <summary>Releases all the specified items from the specified hold.</summary>
	/// <returns>A Boolean value that represents whether the hold was successfully removed from the specified items.</returns>
	/// <param name="holdID">The integer that identifies the list item that represents the hold.</param>
	/// <param name="items">A collection of the list items from which you want to release the hold.</param>
	/// <param name="comments">Any comment you want to write to the audit log when the hold is released for the specified documents.</param>
	[Obsolete("Use RemoveHold(items, hold, comments")]
	public static bool RemoveHold(int holdID, SPListItemCollection items, string comments)
	{
		if (items == null)
		{
			throw new ArgumentNullException("items");
		}
		bool result = true;
		if (items.Count > 0)
		{
			result = RemoveHold(items, GetHold(items[0].Web, holdID), comments);
		}
		return result;
	}

	public static void RemoveHold(SPListItem item, SPListItem hold, string comments)
	{
		MonitoredScopeWrapper.RunWithMonitoredScope("Hold.RemoveHold", 20, delegate
		{
			RemoveHoldImpl(item, hold, comments);
		});
	}

	private static void RemoveHoldImpl(SPListItem item, SPListItem hold, string comments)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (hold == null)
		{
			throw new ArgumentNullException("hold");
		}
		SPList parentList = item.ParentList;
		SPWeb parentWeb = parentList.ParentWeb;
		SPSite site = parentWeb.Site;
		string text = SPUrlUtility.CombineUrl(parentWeb.ServerRelativeUrl, item.Url);
		string holdSpecificUrl = GetHoldSpecificUrl(site, hold);
		ULS.SendTraceTag(858942329u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Removing hold ({0}) on list item ({1}), comments: {2}", holdSpecificUrl, text, string.IsNullOrEmpty(comments) ? "(empty)" : comments);
		item.CheckPermissions(SPBasePermissions.EditListItems);
		hold.ParentList.CheckPermissions(SPBasePermissions.ManageLists);
		SPFieldMultiChoiceValue sPFieldMultiChoiceValue = null;
		if (item.Properties[HoldsPropertyInternalName] != null)
		{
			sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue((string)item.Properties[HoldsPropertyInternalName]);
			SPFieldMultiChoiceValue sPFieldMultiChoiceValue2 = new SPFieldMultiChoiceValue();
			bool flag = false;
			for (int i = 0; i < sPFieldMultiChoiceValue.Count; i++)
			{
				if (sPFieldMultiChoiceValue[i] != holdSpecificUrl)
				{
					sPFieldMultiChoiceValue2.Add(sPFieldMultiChoiceValue[i]);
				}
				else
				{
					flag = true;
				}
			}
			if (!flag)
			{
				throw new InvalidOperationException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionItemNotOnHold));
			}
			List<SPListItem> list = new List<SPListItem>();
			list.Add(hold);
			RemoveHoldProcessHeldItem(item, sPFieldMultiChoiceValue2, list, bThrow: true);
			ULS.SendTraceTag(4035485u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully removed hold {0} from item {1}.", hold.Title, item.Url);
			Utility.WriteAuditEvent(item.Audit, PolicyResourceManager.Ids.AuditEvent_ItemHoldRemove, PolicyResourceManager.Ids.AuditSource_Hold, string.Format(CultureInfo.InvariantCulture, "<data HoldId='{0}'><HoldName>{1}</HoldName><UserComments>{2}</UserComments></data>", new object[3]
			{
				holdSpecificUrl,
				hold["Title"],
				comments
			}));
			return;
		}
		throw new InvalidDataException();
	}

	internal static bool RemoveHoldProcessHeldItem(SPListItem item, SPFieldMultiChoiceValue holdsNewValue, List<SPListItem> holds, bool bThrow)
	{
		IHoldsHandler customHoldHandler = GetCustomHoldHandler(item.Web.Site.WebApplication);
		HoldHandlerResult holdHandlerResult = HoldHandlerResult.SuccessContintueProcessing;
		if (customHoldHandler != null)
		{
			try
			{
				holdHandlerResult = customHoldHandler.OnRemoveHold(item, holds);
				ULS.SendTraceTag(947482725u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Custom Hold Processor returned : {0}", new object[1] { holdHandlerResult.ToString() }));
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(947482726u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Custom Hold Processor has thrown following exception : {0}", new object[1] { ex.Message }));
				if (bThrow)
				{
					throw;
				}
				return false;
			}
			if (holdHandlerResult == HoldHandlerResult.Cancel)
			{
				return false;
			}
		}
		try
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(item.Web.Site, item.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				bool flag = isNewUserToken;
				if (flag && !Utility.HasCheckedInVersion(item.File))
				{
					flag = false;
					ULS.SendTraceTag(1966742u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "RemoveHoldProcessHeldItem: Item has no checked-in version.  Proceding with non-elevated instance.");
				}
				if (flag && item.File != null && item.File.CheckOutType != SPFile.SPCheckOutType.None && !Utility.IsFileCheckedOutByUser(item.File, 1073741823))
				{
					SPUser currentUser = item.Web.CurrentUser;
					SPUser fileCheckedOutByUser = Utility.GetFileCheckedOutByUser(item.File);
					if (string.Equals(currentUser.LoginName, fileCheckedOutByUser.LoginName, StringComparison.Ordinal))
					{
						flag = false;
						ULS.SendTraceTag(3446942u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "RemoveHoldProcessHeldItem: Current user has the item checked out.  Proceding with non-elevated instance.");
					}
				}
				SPListItem itemElev = item;
				if (flag)
				{
					itemElev = CommonUtilities.GetListItemFromWeb(webElev, item.Url);
				}
				RemoveFromHoldsAsSystem(itemElev, holdsNewValue);
			});
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(947482727u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Error while removing item from hold.Exception : {0}", new object[1] { ex2.Message }));
			if (bThrow)
			{
				throw;
			}
			return false;
		}
		return true;
	}

	internal static void WriteHoldAuditLog(SPListItem item, SPListItem hold, string comments)
	{
		string text = null;
		string text2 = null;
		if (hold != null)
		{
			text = hold.ID.ToString(CultureInfo.InvariantCulture);
			text2 = hold["Title"].ToString();
		}
		Utility.WriteAuditEvent(item.Audit, PolicyResourceManager.Ids.AuditEvent_ItemHoldRemove, PolicyResourceManager.Ids.AuditSource_Hold, string.Format(CultureInfo.InvariantCulture, "<data HoldId='{0}'><HoldName>{1}</HoldName><UserComments>{2}</UserComments></data>", new object[3] { text, text2, comments }));
	}

	internal static void WriteHoldAuditLog(SPListItem item, string holdUrl)
	{
		Utility.WriteAuditEvent(item.Audit, PolicyResourceManager.Ids.AuditEvent_ItemHoldRemove, PolicyResourceManager.Ids.AuditSource_Hold, string.Format(CultureInfo.InvariantCulture, "<data HoldId='{0}'><HoldName>{1}</HoldName><UserComments>{2}</UserComments></data>", new object[3]
		{
			holdUrl,
			string.Empty,
			string.Empty
		}));
	}

	public static bool RemoveHold(SPListItemCollection items, SPListItem hold, string comments)
	{
		if (items == null)
		{
			throw new ArgumentNullException("items");
		}
		if (hold == null)
		{
			throw new ArgumentNullException("hold");
		}
		bool bSuccess = true;
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessItems(items, delegate(SPListItem item)
		{
			RemoveHold(item, hold, comments);
		}, delegate
		{
			bSuccess = false;
			return false;
		});
		return bSuccess;
	}

	internal static string GetHoldSpecificUrl(SPSite currentSite, SPListItem item)
	{
		string baseUrlPath = "[local]/";
		if (item.Web.Site.ID != currentSite.ID)
		{
			baseUrlPath = "[external]/";
		}
		string additionalNodes = item.Url.Substring(0, item.Url.LastIndexOf('/') + 1) + item.ID.ToString(CultureInfo.InvariantCulture);
		string text = item.Web.Site.ServerRelativeUrl.TrimEnd('/');
		string text2 = item.Web.ServerRelativeUrl.Substring(text.Length);
		if (string.IsNullOrEmpty(text2))
		{
			return SPUrlUtility.CombineUrl(baseUrlPath, additionalNodes);
		}
		return SPUrlUtility.CombineUrl(SPUrlUtility.CombineUrl(baseUrlPath, text2), additionalNodes);
	}

	private static string GetHoldSpecificUrl(SPSite currentSite, SPList item)
	{
		string baseUrlPath = "[local]/";
		if (item.ParentWeb.Site.ID != currentSite.ID)
		{
			baseUrlPath = "[external]/";
		}
		string text = item.ParentWeb.Site.ServerRelativeUrl.TrimEnd('/');
		string text2 = item.ParentWeb.ServerRelativeUrl.Substring(text.Length);
		if (string.IsNullOrEmpty(text2))
		{
			return SPUrlUtility.CombineUrl(baseUrlPath, item.RootFolder.Url);
		}
		return SPUrlUtility.CombineUrl(SPUrlUtility.CombineUrl(baseUrlPath, text2), item.RootFolder.Url);
	}

	internal static string GetWebUrlFromRelativeHoldUrl(string relativeHoldUrl)
	{
		if (string.IsNullOrEmpty(relativeHoldUrl))
		{
			throw new ArgumentNullException("relativeHoldUrl");
		}
		int num = relativeHoldUrl.LastIndexOf("/", StringComparison.Ordinal);
		if (num < 1)
		{
			throw new ArgumentNullException("relativeHoldUrl");
		}
		return relativeHoldUrl.Substring(0, 1 + relativeHoldUrl.LastIndexOf('/', num - 1));
	}

	private static string ParseUrlAndGetHoldType(string holdItemUrl, out bool bIsLocalHold)
	{
		bIsLocalHold = true;
		string text;
		if (holdItemUrl.StartsWith("[local]/", StringComparison.Ordinal))
		{
			text = holdItemUrl.Substring("[local]/".Length);
		}
		else
		{
			if (!holdItemUrl.StartsWith("[external]/", StringComparison.Ordinal))
			{
				throw new ArgumentException("holdItemUrl");
			}
			text = holdItemUrl.Substring("[external]/".Length);
			bIsLocalHold = false;
		}
		if (!text.StartsWith("/", StringComparison.Ordinal))
		{
			text = '/' + text;
		}
		return text;
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="holdID">Reserved for internal use.</param>
	/// <param name="web">Reserved for internal use.</param>
	[Obsolete("Holds are released asynchronously via a timer job. Use ReleaseHold to mark a hold as pending release.")]
	public static void RemoveHold(int holdID, SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (!IsHoldUsed(web))
		{
			return;
		}
		SPListItem hold = GetHold(web, holdID);
		ContentIterator ci = new ContentIterator();
		ci.ProcessLists(web.Lists, delegate(SPList list)
		{
			if (IsHoldEnabled(list))
			{
				ci.ProcessListItems(list, HeldItemsQueryIndexedForList, fRecursive: true, delegate(SPListItemCollection items)
				{
					RemoveHold(items, hold, null);
				}, (SPListItemCollection items, Exception e) => false);
			}
		}, (SPList list, Exception e) => false);
		hold[HoldsListColumn_HoldStatusInternal] = Utility.GetWebLangResourceString(web, PolicyResourceManager.Ids.HoldReadyForDelete);
		hold.SystemUpdate();
		hold = GetHold(web, holdID);
		hold.Delete();
	}

	/// <summary>Releases any documents on the specified SharePoint site from the specified hold.</summary>
	/// <param name="holdID">The integer that identifies the list item that represents the hold.</param>
	/// <param name="web">The site on which the documents you want released from this hold are located.</param>
	/// <param name="comments">Any comment you want to write to the audit log when the hold is released.</param>
	public static void ReleaseHold(int holdID, SPWeb web, string comments)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		ReleaseHold(GetHold(web, holdID), comments);
	}

	public static void ReleaseHold(SPListItem hold, string comments)
	{
		if (hold == null)
		{
			throw new ArgumentNullException("hold");
		}
		if (string.IsNullOrEmpty(comments))
		{
			comments = string.Empty;
		}
		SPList parentList = hold.ParentList;
		SPWeb parentWeb = parentList.ParentWeb;
		string itemUrl = SPUrlUtility.CombineUrl(parentWeb.ServerRelativeUrl, hold.Url);
		string title = hold.Title;
		string text = hold.ID.ToString(CultureInfo.InvariantCulture);
		ULS.SendTraceTag(859205683u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Releasing hold ({0}) on web ({1}), comments: {2}", text, parentWeb.Url, string.IsNullOrEmpty(comments) ? "(empty)" : comments);
		hold.CheckPermissions(SPBasePermissions.ManageLists);
		hold[HoldsListColumn_HoldStatusInternal] = Utility.GetWebLangResourceString(parentWeb, PolicyResourceManager.Ids.HoldIsPendingRelease);
		hold.SystemUpdate();
		Utility.WriteItemCustomAuditEvent(parentList, itemUrl, PolicyResourceManager.Ids.AuditEvent_HoldRelease, PolicyResourceManager.Ids.AuditSource_Hold, string.Format(CultureInfo.InvariantCulture, "<data HoldId='{0}'><HoldName>{1}</HoldName><UserComments>{2}</UserComments></data>", new object[3] { text, title, comments }));
	}

	/// <summary>Returns a value that indicates if the item is on hold.</summary>
	/// <returns>true if the specified document currently has a hold applied to it; otherwise, false.</returns>
	/// <param name="item">The document for which you want to determine if a hold has been applied.</param>
	public static bool IsItemOnHold(SPListItem item)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		return Records.IsOnHold(item);
	}

	/// <summary>Returns a value that indicates if the item is on hold.</summary>
	/// <returns>true if the specified document currently has the specified hold applied to it; otherwise, false. If the document has a hold applied to it other than the specified hold, this method still returns false.</returns>
	/// <param name="item">The document for which you want to determine if the specified hold has been applied.</param>
	/// <param name="holdID">The integer that identifies the list item that represents the hold.</param>
	public static bool IsItemOnHold(SPListItem item, int holdID)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (item.Properties == null)
		{
			throw new ArgumentException("item");
		}
		string strHoldID = holdID.ToString(CultureInfo.InvariantCulture);
		SPFieldMultiChoiceValue holdsValue = new SPFieldMultiChoiceValue((string)item.Properties[HoldsPropertyInternalName]);
		return IsItemOnHold(holdsValue, strHoldID);
	}

	private static bool IsItemOnHold(SPFieldMultiChoiceValue holdsValue, string strHoldID)
	{
		if (holdsValue != null && !string.IsNullOrEmpty(strHoldID))
		{
			for (int i = 0; i < holdsValue.Count; i++)
			{
				if (holdsValue[i] == strHoldID)
				{
					return true;
				}
			}
		}
		return false;
	}

	internal static string GetHoldReportName(SPSite itemSite, SPListItem hold)
	{
		if (hold == null)
		{
			throw new ArgumentNullException("hold");
		}
		return ReportBase.GetReportFileName(ReportBase.TrimReportName(ReportNameGenerator(itemSite, hold, 0)), ".xlsx");
	}

	public static SPListItemCollection GetHoldReports(SPListItem hold)
	{
		CommonUtilities.ConfirmNotNull(hold, "hold");
		return GetHoldReports(hold, bOnlyOneReport: false);
	}

	/// <summary>Gets the most current holds report for the specified document.</summary>
	/// <returns>A string that represents the most current holds report for the specified document.</returns>
	/// <param name="hold">The document for which you want to get a holds report.</param>
	public static string GetHoldReportName(SPListItem hold)
	{
		CommonUtilities.ConfirmNotNull(hold, "hold");
		string result = string.Empty;
		SPListItemCollection holdReports = GetHoldReports(hold, bOnlyOneReport: true);
		if (holdReports.Count > 0 && holdReports[0].File != null)
		{
			result = holdReports[0].File.Name;
		}
		return result;
	}

	private static SPListItemCollection GetHoldReports(SPListItem hold, bool bOnlyOneReport)
	{
		SPQuery sPQuery = new SPQuery();
		SPList holdReportsList = GetHoldReportsList(hold.Web);
		string text = SPUrlUtility.CombineUrl(hold.Web.ServerRelativeUrl, hold.Url);
		string text2 = string.Format(CultureInfo.InvariantCulture, "<Where><Eq><FieldRef Name='{0}'/><Value Type=\"Text\">{1}</Value></Eq></Where>", new object[2] { HoldsReportListColumn_HoldItemUrl, text });
		string text3 = "<OrderBy><FieldRef Name='Modified' /></OrderBy>";
		if (bOnlyOneReport)
		{
			text2 += text3;
			sPQuery.RowLimit = 1u;
		}
		sPQuery.Query = text2;
		return holdReportsList.GetItems(sPQuery);
	}

	internal static ExcelTemplateReport GetHoldReport(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return new ExcelTemplateReport(site, Path.Combine(ReportingFeatureReceiver.GetReportTemplatesDirectory(site.CompatibilityLevel), "hold.xlsx"), typeof(HoldReport).FullName, typeof(HoldReportGenerator).FullName);
	}

	internal static void ProcessAndReport(SPWeb web, ContentIterator ci, HoldReportsWriter reportsWriter, bool removeMissingHolds)
	{
		if (web == null)
		{
			throw new ArgumentException();
		}
		if (ci == null)
		{
			ci = new ContentIterator();
		}
		if (web.Features[DlcFeatureIds.Holds] != null)
		{
			SPList sPList = null;
			try
			{
				sPList = GetHoldReportsList(web);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1718366580u, ULSCat.msoulscat_DLC_Holds, ULSTraceLevel.High, "Trying to get hold report list for web {0} failed with the following exception:{1}.", web.ServerRelativeUrl, ex.Message);
			}
			if (sPList != null && !sPList.HasUniqueRoleAssignments && sPList.RootFolder.Properties[HoldReportListUpgraded] == null)
			{
				sPList.BreakRoleInheritance(copyRoleAssignments: false);
				sPList.AnonymousPermMask64 = SPBasePermissions.EmptyMask;
				sPList.Update();
			}
		}
		int pmh = PerfmonManager.PerfmonGetInstance(web.Site.ID);
		ci.ProcessLists(web.Lists, delegate(SPList list)
		{
			bool flag = Records.IsInPlaceRecordsEnabled(list);
			bool flag2 = IsHoldEnabled(list);
			if (flag || flag2)
			{
				if (ContentIterator.EnsureFieldIndexed(list, FieldId.HoldRecordStatus) == false)
				{
					ULS.SendTraceTag(1668115250u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Hold record status could not be indexed for list {0} in web {1}.", list.Title, list.ParentWebUrl);
				}
				if (!list.AllowDeletion && IsDeletable(list))
				{
					AllowListDeletion(list, GetAllowListDeletion(list));
					ULS.SendTraceTag(1668115251u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "List {0} has no holds or records that block deletion.", list.RootFolder.Url);
				}
			}
			if (flag2)
			{
				bool fFirstBatch = true;
				ci.ProcessListItems(list, HeldItemsQueryIndexedForList, fRecursive: true, delegate(SPListItemCollection items)
				{
					if (fFirstBatch && items.Count == 0 && HasItemsOnHold(list))
					{
						SPFolder rootFolder = list.RootFolder;
						rootFolder.Properties["HasItemsOnHold"] = bool.FalseString;
						rootFolder.Update();
						AllowListDeletion(list, GetAllowListDeletion(list));
						ULS.SendTraceTag(1647930995u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "List {0} has no holds.", list.RootFolder.Url);
					}
					ci.ProcessItems(items, delegate(SPListItem item)
					{
						if (IsItemOnHold(item))
						{
							SPFieldMultiChoiceValue allHoldsForItemInternal = GetAllHoldsForItemInternal(item);
							if (allHoldsForItemInternal.Count != 0)
							{
								ULS.SendTraceTag(1647930996u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Item {0} is on {1} holds.", item.Url, allHoldsForItemInternal.Count);
								reportsWriter.WriteReportsAndProcessMissingHolds(allHoldsForItemInternal, item, removeMissingHolds);
								ULS.PerfmonInstanceIncrement(pmh, PCID.DlcHoldsProcessed_Total, 1L);
							}
						}
					}, null);
				}, null);
			}
		}, (SPList list, Exception e) => false);
	}

	internal static StringCollection DeserializeHoldCache(string blob)
	{
		StringCollection stringCollection = new StringCollection();
		if (!string.IsNullOrEmpty(blob))
		{
			string[] array = blob.Split(';');
			string[] array2 = array;
			foreach (string value in array2)
			{
				if (!string.IsNullOrEmpty(value))
				{
					stringCollection.Add(value);
				}
			}
		}
		return stringCollection;
	}

	internal static bool IsItemInHoldCache(string item, string cache)
	{
		if (!string.IsNullOrEmpty(cache))
		{
			string[] array = cache.Split(';');
			string[] array2 = array;
			foreach (string text in array2)
			{
				if (text == item)
				{
					return true;
				}
			}
		}
		return false;
	}

	internal static string AddItemToHoldCache(string newItem, string cache)
	{
		if (!IsItemInHoldCache(newItem, cache))
		{
			cache = cache + ";" + newItem;
		}
		return cache;
	}

	internal static string ReportNameGenerator(SPSite itemSite, SPListItem hold, int reportNo)
	{
		if (hold == null)
		{
			throw new ArgumentNullException("hold");
		}
		StringBuilder stringBuilder = new StringBuilder(255);
		if (hold.Web.Site.ID != itemSite.ID)
		{
			stringBuilder.Append(itemSite.RootWeb.Title);
			stringBuilder.Append("_");
		}
		stringBuilder.Append(hold.Title);
		return ReportBase.GenerateReportFileName(PolicyResourceManager.Ids.IDS_Null, stringBuilder.ToString(), DateTime.MinValue, reportNo);
	}

	internal static Hashtable GetHoldReportParameters(SPListItem hold)
	{
		Hashtable hashtable = new Hashtable();
		SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue((string)hold[HoldsListColumn_ManagedBy]);
		hashtable["HoldName"] = hold.Title;
		hashtable["HoldDesc"] = (string)hold[HoldsListColumn_Description];
		hashtable["HoldManager"] = sPFieldLookupValue.LookupValue;
		hashtable["HoldDiscoveryQueries"] = (string)hold[HoldsListColumn_HoldSearchQueries];
		hashtable["RptDate"] = ReportBase.StrPrettyPrint(DateTime.UtcNow);
		return hashtable;
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="web">Reserved for internal use.</param>
	public static void ProcessAndReport(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		using HoldReportsWriter reportsWriter = new HoldReportsWriter(web.Site);
		ProcessAndReport(web, null, reportsWriter, removeMissingHolds: true);
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="web">Reserved for internal use.</param>
	/// <param name="holdID">Reserved for internal use.</param>
	[Obsolete("Please use ProcessAndReport(SPWeb)")]
	public static void ProcessAndReport(SPWeb web, int holdID)
	{
		throw new NotSupportedException();
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="web">Reserved for internal use.</param>
	public static bool IsHoldEnabled(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		bool flag = false;
		flag = IsHoldUsed(web);
		if (!flag)
		{
			StringCollection scChildHolds = null;
			StringCollection scParentHolds = null;
			CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				GetApplicableHoldsListUrls(webElev, out scChildHolds, out scParentHolds);
			});
			flag = scParentHolds.Count > 0;
		}
		return flag;
	}

	public static bool IsHoldEnabledForCurrentUser(SPWeb web)
	{
		HoldsListCache applicableHoldsListsInternal = GetApplicableHoldsListsInternal(web);
		return applicableHoldsListsInternal.HoldsLists.Count > 0;
	}

	internal static bool IsHoldUsed(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.Properties.ContainsKey("IsHoldEnabled");
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="list">Reserved for internal use.</param>
	public static bool IsHoldEnabled(SPList list)
	{
		return CommonUtilities.IsHoldEnabled(list);
	}

	internal static void ProtectSpecialList(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentException();
		}
		SPFolder rootFolder = list.RootFolder;
		rootFolder.Properties["HoldExcluded"] = bool.TrueString;
		rootFolder.Properties["BlockDeletion"] = bool.TrueString;
		rootFolder.Update();
		list.AllowDeletion = false;
		list.Update();
		ULS.SendTraceTag(1647930997u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "List {0} marked for hold exclusion and block deletion", list.RootFolder.Url);
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="list">Reserved for internal use.</param>
	public static bool IsHoldExclusion(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentException();
		}
		SPFolder rootFolder = list.RootFolder;
		if (rootFolder.Properties.ContainsKey("HoldExcluded"))
		{
			return bool.Parse((string)rootFolder.Properties["HoldExcluded"]);
		}
		return false;
	}

	internal static bool HasItemsOnHold(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentException();
		}
		bool result = false;
		SPFolder rootFolder = list.RootFolder;
		if (rootFolder.Properties.ContainsKey("HasItemsOnHold"))
		{
			result = bool.Parse((string)rootFolder.Properties["HasItemsOnHold"]);
		}
		return result;
	}

	internal static bool IsDeletable(SPList list)
	{
		return IsDeletable(list, null);
	}

	internal static bool IsDeletable(SPList list, SPFolder folder)
	{
		bool canDeleteList = true;
		if (list == null)
		{
			return false;
		}
		try
		{
			SPField fldHoldRecordStatus = CommonUtilities.TryGetField(list.Fields, FieldId.HoldRecordStatus);
			if (fldHoldRecordStatus != null)
			{
				Guid listId = list.ID;
				Guid folderId = ((folder != null) ? folder.UniqueId : Guid.Empty);
				CommonUtilities.RunWithElevatedSiteAndWebEx(list.ParentWeb.Site, list.ParentWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
				{
					SPList list2 = webElev.Lists[listId];
					SPFolder folder2 = ((folderId == Guid.Empty) ? null : webElev.GetFolder(folderId));
					canDeleteList = !Microsoft.Office.DocumentManagement.CommonUtility.CheckIfListContainsEx((fldHoldRecordStatus.Indexed && folder == null) ? IsDeletableQueryIndexedForList : IsDeletableQuery, list2, folder2, fRecursive: true, fDefaultOnThrottle: false, overrideThrottling: true);
				});
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(9057993u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Exception caught in Hold.IsDelete method. Exception: {0}", ex);
			canDeleteList = false;
		}
		return canDeleteList;
	}

	internal static bool CheckForItemsOnHold(SPList list, SPFolder folder)
	{
		if (HasItemsOnHold(list))
		{
			SPField sPField = CommonUtilities.TryGetField(list.Fields, FieldId.HoldRecordStatus);
			if (sPField != null)
			{
				return Microsoft.Office.DocumentManagement.CommonUtility.CheckIfListContainsEx(sPField.Indexed ? HeldItemsQueryIndexedForList : HeldItemsQuery, list, folder, fRecursive: true, fDefaultOnThrottle: true);
			}
		}
		return false;
	}

	internal static bool CheckForActiveHolds(SPList holdsList)
	{
		string strQuery = ActiveHoldsQuery + ContentIterator.ItemEnumerationOrderByID;
		return Microsoft.Office.DocumentManagement.CommonUtility.CheckIfListContains(strQuery, holdsList, holdsList.RootFolder, fRecursive: false);
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="list">Reserved for internal use.</param>
	public static bool GetAllowListDeletion(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentException();
		}
		bool result = true;
		SPFolder rootFolder = list.RootFolder;
		if (rootFolder.Properties.ContainsKey("BlockDeletion"))
		{
			result = !bool.Parse((string)rootFolder.Properties["BlockDeletion"]);
		}
		return result;
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="list">Reserved for internal use.</param>
	/// <param name="fAllow">Reserved for internal use.</param>
	public static void AllowListDeletion(SPList list, bool fAllow)
	{
		if (list == null)
		{
			throw new ArgumentException();
		}
		SPFolder rootFolder = list.RootFolder;
		rootFolder.Properties["BlockDeletion"] = (fAllow ? bool.FalseString : bool.TrueString);
		rootFolder.Update();
		bool flag = HasItemsOnHold(list);
		if (list.AllowDeletion != (!flag && fAllow))
		{
			list.AllowDeletion = !flag && fAllow;
			list.Update();
		}
	}

	internal static void BlockWebDeletion(SPWeb web, string strProvider)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (string.IsNullOrEmpty(strProvider))
		{
			throw new ArgumentNullException("strProvider");
		}
		bool flag = false;
		SPFieldMultiChoiceValue sPFieldMultiChoiceValue = null;
		string value = web.Properties[BlockWebDeletionProperty];
		if (!string.IsNullOrEmpty(value))
		{
			sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue(BlockWebDeletionProperty);
			if (!CheckIfProviderExists(sPFieldMultiChoiceValue, strProvider))
			{
				sPFieldMultiChoiceValue.Add(strProvider);
				flag = true;
			}
		}
		else
		{
			sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue(strProvider);
			flag = true;
		}
		if (flag)
		{
			SPEventReceiverDefinitionCollection sperdcol = web.Site.EventReceivers;
			CmsSecurityUtilities.RunWithAllowUnsafeUpdates(sperdcol.Web, delegate
			{
				Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(sperdcol, "Web Deletion", typeof(HoldWebEventReceiver), SPEventReceiverType.WebDeleting, 1000);
			});
			web.Properties[BlockWebDeletionProperty] = sPFieldMultiChoiceValue.ToString();
			web.Properties.Update();
		}
	}

	internal static bool UnblockWebDeletion(SPWeb web, string strProvider)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (string.IsNullOrEmpty(strProvider))
		{
			throw new ArgumentNullException("strProvider");
		}
		bool result = false;
		SPFieldMultiChoiceValue sPFieldMultiChoiceValue = null;
		string text = web.Properties[BlockWebDeletionProperty];
		if (!string.IsNullOrEmpty(text))
		{
			sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue(text);
			if (RemoveProviderIfExists(sPFieldMultiChoiceValue, strProvider, out var newProviders))
			{
				web.Properties[BlockWebDeletionProperty] = newProviders.ToString();
				web.Properties.Update();
				result = true;
			}
		}
		return result;
	}

	internal static bool CheckIfProviderExists(SPFieldMultiChoiceValue providers, string strProvider)
	{
		bool result = false;
		if (providers != null)
		{
			for (int i = 0; i < providers.Count; i++)
			{
				if (providers[i] == strProvider)
				{
					result = true;
					break;
				}
			}
		}
		return result;
	}

	internal static bool RemoveProviderIfExists(SPFieldMultiChoiceValue currentProviders, string strProvider, out SPFieldMultiChoiceValue newProviders)
	{
		bool result = false;
		newProviders = null;
		if (currentProviders != null)
		{
			for (int i = 0; i < currentProviders.Count; i++)
			{
				if (currentProviders[i] == strProvider)
				{
					result = true;
				}
				else
				{
					newProviders.Add(currentProviders[i].ToString());
				}
			}
		}
		return result;
	}
}
