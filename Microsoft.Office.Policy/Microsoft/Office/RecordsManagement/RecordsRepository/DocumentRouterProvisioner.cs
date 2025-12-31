using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

internal static class DocumentRouterProvisioner
{
	internal const string DropOffZoneRoutingForm = "DropOffZoneRoutingForm";

	internal const string DropOffZoneRecordSeriesName = "DropOffZoneRecordSeries";

	internal const string s_strWebProp_RRUGroupID = "_dlc_RepositoryUsersGroup";

	internal static readonly string RoutingListGroupByCTQuery = "<GroupBy Collapse=\"FALSE\"><FieldRef Name=\"" + RouterFieldNames.RoutingContentType + "\" /></GroupBy>\r\n            <OrderBy>\r\n                <FieldRef Name=\"" + RouterFieldNames.RoutingRulePriority + "\" />\r\n                <FieldRef Name=\"" + RouterFieldNames.RoutingRuleName + "\" />\r\n            </OrderBy>";

	internal static string RoutingListGroupByTargetQuery = "<GroupBy Collapse=\"FALSE\"><FieldRef Name=\"" + RouterFieldNames.RoutingTargetLibrary + "\" /></GroupBy><OrderBy><FieldRef Name=\"" + RouterFieldNames.RoutingTargetFolder + "\" /><FieldRef Name=\"" + RouterFieldNames.RoutingContentType + "\" /></OrderBy>";

	internal static string RoutingListGroupByCTViewName => Utility.GetResourceString(PolicyResourceManager.Ids.RoutingListGroupByCTViewName);

	internal static string RoutingListGroupByTargetViewName => Utility.GetResourceString(PolicyResourceManager.Ids.RoutingListGroupByTargetViewName);

	private static string[] RoutingListGroupByCTViewFields => new string[3]
	{
		"LinkTitle",
		RouterFieldNames.RoutingRulePriority,
		RouterFieldNames.RoutingTargetPath
	};

	private static string[] RoutingListGroupByTargetViewFields => new string[4]
	{
		"LinkTitle",
		RouterFieldNames.RoutingRulePriority,
		RouterFieldNames.RoutingContentType,
		RouterFieldNames.RoutingTargetPath
	};

	internal static void EnsureRoutingListContentTypes(SPList routingList)
	{
		CommonUtilities.ConfirmNotNull(routingList, "routingList");
		SPContentTypeCollection contentTypes = routingList.ContentTypes;
		CommonUtilities.ConfirmNotNull(contentTypes, "rcts");
		List<SPContentTypeId> list = new List<SPContentTypeId>(contentTypes.Count);
		foreach (SPContentType item in contentTypes)
		{
			if (item.Parent == null || !item.Parent.Id.IsChildOf(DlcContentTypeIds.RoutingRule))
			{
				list.Add(item.Id);
			}
		}
		foreach (SPContentTypeId item2 in list)
		{
			contentTypes.Delete(item2);
		}
	}

	internal static void UpdateRouterFieldOnList(SPList routingList)
	{
		Router.UpdateRouterFieldOnList(routingList);
	}

	internal static void EnsureRoutingListViews(SPList routingList)
	{
		CommonUtilities.ConfirmNotNull(routingList, "routingList");
		SPView sPView = null;
		SPView sPView2 = null;
		SPViewCollection views = routingList.Views;
		if (views == null)
		{
			ULS.SendTraceTag(2020569714u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Unexpected Null Views returned from List {0} in {1}", routingList.Title, routingList.ParentWebUrl);
			return;
		}
		if (views.Count > 0)
		{
			try
			{
				sPView = views[RoutingListGroupByCTViewName];
			}
			catch (ArgumentException)
			{
				sPView = null;
			}
			try
			{
				sPView2 = views[RoutingListGroupByTargetViewName];
			}
			catch (ArgumentException)
			{
				sPView2 = null;
			}
		}
		if (sPView == null)
		{
			StringCollection stringCollection = new StringCollection();
			stringCollection.AddRange(RoutingListGroupByCTViewFields);
			views.Add(RoutingListGroupByCTViewName, stringCollection, RoutingListGroupByCTQuery, 100u, bPaged: true, bMakeViewDefault: true);
		}
		if (sPView2 == null)
		{
			StringCollection stringCollection2 = new StringCollection();
			stringCollection2.AddRange(RoutingListGroupByTargetViewFields);
			views.Add(RoutingListGroupByTargetViewName, stringCollection2, RoutingListGroupByTargetQuery, 100u, bPaged: true, bMakeViewDefault: false);
		}
	}

	internal static void EnsureDropOffZoneContentTypes(SPList dropOffZone)
	{
		CommonUtilities.ConfirmNotNull(dropOffZone, "dropOffZone");
		SPContentTypeCollection contentTypes = dropOffZone.ContentTypes;
		CommonUtilities.ConfirmNotNull(contentTypes, "cts");
		foreach (SPContentType item in contentTypes)
		{
			if (!item.Sealed && !item.ReadOnly)
			{
				item.EditFormTemplateName = "DropOffZoneRoutingForm";
				item.Update(updateChildren: false, throwOnSealedOrReadOnly: true);
			}
		}
		dropOffZone.ContentTypesEnabled = true;
		SPField sPField = null;
		Guid routingExistingProperties = RouterFieldIds.RoutingExistingProperties;
		try
		{
			sPField = dropOffZone.Fields[routingExistingProperties];
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(1634546805u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Verbose, "Unable to retrieve {0} field", routingExistingProperties);
		}
		if (sPField == null)
		{
			string strFieldXml = string.Concat("<Field Type='Note' ID='", routingExistingProperties, "' DisplayName='$Resources:dlccore, DocumentRoutingExistingProperties_DisplayName;' StaticName='", RouterFieldNames.RoutingExistingProperties, "' Name='", RouterFieldNames.RoutingExistingProperties, "' Sealed='TRUE' ShowInDisplayForm='FALSE' ShowInNewForm='FALSE' ShowInEditForm='FALSE' ShowInFileDlg='FALSE' Required='FALSE'/>");
			sPField = CommonUtility.EnsureSetupListField(dropOffZone, RouterFieldNames.RoutingExistingProperties, strFieldXml, fAddToDefaultView: false, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		}
	}

	internal static void EnsureSetupOFUGroup(SPWeb web)
	{
		ULS.SendTraceTag(963342386u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Verbose, "Setting records repository user group.");
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPGroupCollection siteGroups = web.SiteGroups;
		SPGroup sPGroup = null;
		if (web.Properties.ContainsKey("_dlc_RepositoryUsersGroup"))
		{
			try
			{
				sPGroup = siteGroups.GetByID(int.Parse(web.Properties["_dlc_RepositoryUsersGroup"], NumberFormatInfo.InvariantInfo));
			}
			catch
			{
				ULSEvent.eventDlcRtgUserGroupGone_s.Send(web.Url);
			}
		}
		if (sPGroup != null)
		{
			return;
		}
		string text = Utility.FixSharePointGroupName(web.Name);
		string resourceString = Utility.GetResourceString(PolicyResourceManager.Ids.RecordsRepository_UGroupName);
		string name = (string.IsNullOrEmpty(text) ? Utility.GetResourceString(PolicyResourceManager.Ids.RecordsRepository_UGroupName0) : string.Format(CultureInfo.InvariantCulture, resourceString, new object[1] { text }));
		string resourceString2 = Utility.GetResourceString(PolicyResourceManager.Ids.RecordsRepository_OFUGroupRoleName);
		SPRoleDefinition sPRoleDefinition = null;
		try
		{
			sPRoleDefinition = web.RoleDefinitions[resourceString2];
		}
		catch (SPException)
		{
			sPRoleDefinition = new SPRoleDefinition();
			sPRoleDefinition.Name = resourceString2;
			sPRoleDefinition.Description = Utility.GetResourceString(PolicyResourceManager.Ids.RecordsRepository_OFUGroupRoleDesc);
			sPRoleDefinition.BasePermissions = SPBasePermissions.Open | SPBasePermissions.UseRemoteAPIs;
			SPWeb firstUniqueRoleDefinitionWeb = web.FirstUniqueRoleDefinitionWeb;
			firstUniqueRoleDefinitionWeb.RoleDefinitions.Add(sPRoleDefinition);
			sPRoleDefinition = firstUniqueRoleDefinitionWeb.RoleDefinitions[resourceString2];
		}
		int num = 0;
		try
		{
			while (true)
			{
				sPGroup = siteGroups[name];
				num++;
				name = string.Format(CultureInfo.InvariantCulture, Utility.GetResourceString(PolicyResourceManager.Ids.RecordsRepository_UGroupNameWithIndex), new object[2]
				{
					text,
					num.ToString(CultureInfo.InvariantCulture)
				});
			}
		}
		catch
		{
			SPUser systemAccount = web.Site.SystemAccount;
			siteGroups.Add(name, web.CurrentUser, systemAccount, Utility.GetResourceString(PolicyResourceManager.Ids.RecordsRepository_UGroupDesc));
			sPGroup = siteGroups[name];
			if (web.AssociatedOwnerGroup != null)
			{
				sPGroup.Owner = web.AssociatedOwnerGroup;
			}
			else
			{
				sPGroup.Owner = sPGroup;
			}
			sPGroup.Update();
			if (sPRoleDefinition != null)
			{
				SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(sPGroup);
				SPRoleDefinitionBindingCollection sPRoleDefinitionBindingCollection = new SPRoleDefinitionBindingCollection();
				sPRoleDefinitionBindingCollection.Add(sPRoleDefinition);
				sPRoleAssignment.ImportRoleDefinitionBindings(sPRoleDefinitionBindingCollection);
				web.FirstUniqueAncestorWeb.RoleAssignments.Add(sPRoleAssignment);
			}
			web.Properties["_dlc_RepositoryUsersGroup"] = sPGroup.ID.ToString(CultureInfo.InvariantCulture);
			web.Properties.Update();
		}
	}
}
