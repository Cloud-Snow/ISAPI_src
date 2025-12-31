using System;
using System.IO;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement.Internal;

internal static class EcmCommonUrls
{
	public enum Id
	{
		DocumentsLib,
		DocumentsLibQuickLaunch,
		DropOffZone,
		RoutingRules,
		EmailRouting,
		HoldReports,
		HoldsList,
		TasksList,
		TasksListQuickLaunch,
		UploadExPageUrl,
		RecordsLib,
		ReportTemplatesLib,
		ReportMetadata,
		EDiscoverySourcesList,
		EDiscoverySourceGroupsList,
		EDiscoverySourceInstancesList,
		EDiscoveryCustodiansList,
		EDiscoverySavedSearchesList,
		EDiscoveryExportsList,
		EDiscoveryRootWebHoldList,
		DlpQueryMainPage,
		PreservationList,
		PolicyAssociationList,
		PolicyBindingList,
		PolicyDefinitionList,
		PolicyRuleList,
		DarTaskList,
		ProjectPolicyItemList,
		Count
	}

	private static readonly string[] s_rgstrUrls = new string[28]
	{
		"$Resources:dlccore,DocumentsFolder;", "$Resources:dlccore,DocumentsFolder;/Forms/AllItems.aspx", "$Resources:dlccore,DropOffZone_ListFolder;", "$Resources:dlccore,RoutingRuleList_ListFolder;", "$Resources:core,lists_Folder;/$Resources:dlccore,EmailRouting_EmailListFolder;", "$Resources:dlccore,HoldReportsListFolder;", "$Resources:core,lists_Folder;/$Resources:dlccore,HoldsListFolder;", "$Resources:core,lists_Folder;/$Resources:core,tasks_Folder;", "$Resources:core,lists_Folder;/$Resources:core,tasks_Folder;/AllItems.aspx", "UploadEx.aspx",
		"$Resources:dlccore,RecordsLib_ListFolder;", "$Resources:dlccore,Reporting_TemplateListFolder;", "$Resources:core,lists_Folder;/$Resources:dlccore,Reporting_MetadataListFolder;", "$Resources:core,lists_Folder;/$Resources:dlccore,SourcesListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,SourceGroupsListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,SourceInstancesListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,CustodiansListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,SavedSearchesListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,ExportsListUrl;", "$Resources:dlccore,RootWebHoldListUrl;",
		"DlpSearchExport.aspx", "$Resources:dlccore,PreservationListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,IPPolicyAssociationListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,IPPolicyBindingListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,IPPolicyDefinitionListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,IPPolicyRuleListUrl;", "$Resources:core,lists_Folder;/$Resources:dlccore,IPDarTaskListUrl;", "$Resources:dlccore,ProjectPolicyItemListUrl;"
	};

	internal static string GetUrlRaw(Id id)
	{
		return s_rgstrUrls[(int)id];
	}

	public static string GetUrl(SPWeb web, Id id)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return SPUtility.GetLocalizedString(GetUrlRaw(id), null, web.Language);
	}

	internal static string GetLayoutsUrl(SPWeb web, Id id)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return "/" + SPUtility.GetLayoutsFolder(web) + "/" + GetUrlRaw(id);
	}

	public static string GetServerRelativeUrl(SPWeb web, Id id)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return SPUrlUtility.CombineUrl(web.ServerRelativeUrl, GetUrl(web, id));
	}

	public static SPList GetList(SPWeb web, Id id)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.GetList(GetServerRelativeUrl(web, id));
	}

	public static bool TryGetList(SPWeb web, Id id, out SPList list)
	{
		list = null;
		try
		{
			list = GetList(web, id);
			return list != null;
		}
		catch
		{
		}
		return false;
	}

	public static bool DoesListExist(SPWeb web, Id id)
	{
		try
		{
			return GetList(web, id) != null;
		}
		catch (FileNotFoundException)
		{
		}
		return false;
	}
}
