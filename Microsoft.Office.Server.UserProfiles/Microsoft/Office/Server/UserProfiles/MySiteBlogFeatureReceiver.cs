using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class MySiteBlogFeatureReceiver : SPFeatureReceiver
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	private static void ConfirmNotNull(object value, string parameterName)
	{
		if (value == null)
		{
			throw new ArgumentNullException(parameterName);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1869046895u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Activating MySite Blog Feature");
		ConfirmNotNull(properties, "properties");
		ConfirmNotNull(properties.Feature, "properties.Feature");
		SPSite sPSite = (SPSite)properties.Feature.Parent;
		if (sPSite == null)
		{
			return;
		}
		checked
		{
			uint num = (uint)CultureInfo.CurrentUICulture.LCID;
			ULS.SendTraceTag(1869046901u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "LCID used to create Blog is {0}.", num);
			try
			{
				CultureInfo cultureInfo = new CultureInfo((int)num);
				string text = (string.IsNullOrEmpty(sPSite.Owner.Name) ? sPSite.Owner.LoginName : sPSite.Owner.Name);
				sPSite.RootWeb.AllowUnsafeUpdates = true;
				SPWeb sPWeb = sPSite.RootWeb.Webs["Blog"];
				string text2 = "Blog";
				if (sPWeb == null || !sPWeb.Exists)
				{
					sPWeb = sPSite.RootWeb.Webs.Add(text2, StringResourceManager.GetStringWithCultureInfo("MySiteBlog_Name", cultureInfo), string.Format(cultureInfo, StringResourceManager.GetStringWithCultureInfo("MySiteBlog_Description", cultureInfo), new object[1] { text }), num, "BLOG", useUniquePermissions: false, bConvertIfThere: false);
				}
				sPSite.RootWeb.AllowUnsafeUpdates = true;
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
				{
					sPSite.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"] = sPWeb.ID.ToString();
					sPSite.RootWeb.Properties.Update();
				}
				if (sPSite.CompatibilityLevel < 15)
				{
					SPNavigationNode node = new SPNavigationNode(sPWeb.Title, text2, isExternal: false);
					sPSite.RootWeb.Navigation.AddToQuickLaunch(node, SPQuickLaunchHeading.Sites);
					SPList list = GetList(sPWeb, SPListTemplateType.Categories);
					if (list != null)
					{
						ClearList(list);
						AddNewItem(StringResourceManager.GetStringWithCultureInfo("MySiteBlog_Category_Work", cultureInfo), list);
						AddNewItem(StringResourceManager.GetStringWithCultureInfo("MySiteBlog_Category_Personal", cultureInfo), list);
						AddNewItem(StringResourceManager.GetStringWithCultureInfo("MySiteBlog_Category_Other", cultureInfo), list);
					}
					SPList list2 = GetList(sPWeb, SPListTemplateType.Posts);
					if (list2 != null)
					{
						Type typeFromHandle = typeof(BlogListEventReceiver);
						list2.EventReceivers.Add(SPEventReceiverType.ItemAdded, typeFromHandle.Assembly.FullName, typeFromHandle.FullName);
						list2.EventReceivers.Add(SPEventReceiverType.ItemDeleting, typeFromHandle.Assembly.FullName, typeFromHandle.FullName);
						list2.EventReceivers.Add(SPEventReceiverType.ItemUpdating, typeFromHandle.Assembly.FullName, typeFromHandle.FullName);
					}
				}
				try
				{
					string text3 = sPSite.RootWeb.AllProperties["vti_associatevisitorgroup"] as string;
					SPGroup sPGroup = null;
					if (!string.IsNullOrEmpty(text3))
					{
						int id = int.Parse(text3, CultureInfo.InvariantCulture);
						sPGroup = sPSite.RootWeb.SiteGroups.GetByID(id);
					}
					SPList list3 = GetList(sPWeb, SPListTemplateType.Comments);
					list3.WriteSecurity = 2;
					SPRoleDefinition byType = sPWeb.RoleDefinitions.GetByType(SPRoleType.Contributor);
					list3.BreakRoleInheritance(copyRoleAssignments: true);
					sPWeb.AllowUnsafeUpdates = true;
					if (sPGroup != null)
					{
						SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(sPGroup);
						sPRoleAssignment.RoleDefinitionBindings.Add(byType);
						list3.RoleAssignments.Add(sPRoleAssignment);
					}
					else
					{
						SPServiceContext context = SPServiceContext.GetContext(sPSite);
						Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(context);
						Guid partitionID = rawPartitionID;
						Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(context);
						Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = proxy.GetPersonalSiteConfiguration(partitionID);
						bool flag = !sPSite.RootWeb.Site.WebApplication.UseClaimsAuthentication;
						string[] array = personalSiteConfiguration.PersonalSiteReaders.Split(Microsoft.Office.Server.UserProfiles.DS.GetAccountDelimiters(), StringSplitOptions.RemoveEmptyEntries);
						string[] array2 = array;
						foreach (string text4 in array2)
						{
							try
							{
								string text5 = text4;
								if (flag && SPClaimProviderManager.IsEncodedClaim(text5))
								{
									try
									{
										text5 = SPClaimProviderManager.Local.ConvertClaimToIdentifier(text5);
									}
									catch (ArgumentException)
									{
										ULS.SendTraceTag(1835234361u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Ignored one non-Windows identity claim user '{0}' for the personal site reader.", text5);
										goto end_IL_03b0;
									}
								}
								SPRoleAssignment sPRoleAssignment2 = new SPRoleAssignment(text5, null, null, null);
								sPRoleAssignment2.RoleDefinitionBindings.Add(byType);
								list3.RoleAssignments.Add(sPRoleAssignment2);
								end_IL_03b0:;
							}
							catch (Exception ex2)
							{
								ULS.SendTraceTag(1869047137u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Ignored one invalid user for the personal site reader ({0}): {1}.", text4, ex2);
							}
						}
					}
					list3.Update();
				}
				finally
				{
					sPWeb.AllowUnsafeUpdates = false;
				}
			}
			finally
			{
				sPSite.RootWeb.AllowUnsafeUpdates = false;
			}
			ULS.SendTraceTag(1869047138u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Successfully activated MySite Blog Feature");
		}
	}

	private static SPList GetList(SPWeb web, SPListTemplateType type)
	{
		foreach (SPList list in web.Lists)
		{
			if (list.BaseTemplate == type)
			{
				return list;
			}
		}
		return null;
	}

	private static void ClearList(SPList list)
	{
		SPListItemCollection items = list.Items;
		checked
		{
			for (int num = items.Count - 1; num >= 0; num--)
			{
				SPListItem sPListItem = items[num];
				sPListItem.Delete();
			}
		}
	}

	private static SPListItem AddNewItem(string category, SPList list)
	{
		SPListItem sPListItem = list.Items.Add();
		sPListItem["Title"] = category;
		sPListItem.Update();
		return sPListItem;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="properties"></param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1869047141u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Deactivating MySite Blog Feature");
		ULS.SendTraceTag(1869047148u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "MySite Blog Feature Deactivated");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		ULS.SendTraceTag(1950356u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MySiteBlogfeaturereceiver.FeatureUpgrading: begin");
		ConfirmNotNull(properties, "properties");
		ConfirmNotNull(properties.Feature, "properties.Feature");
		checked
		{
			try
			{
				SPSite sPSite = properties.Feature.Parent as SPSite;
				string text = sPSite.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"];
				if (!string.IsNullOrEmpty(text))
				{
					Guid gWebId = new Guid(text);
					using SPWeb sPWeb = sPSite.OpenWeb(gWebId);
					if (sPWeb != null)
					{
						if (string.Equals(upgradeActionName, "RemoveBlogListEventReceiver", StringComparison.Ordinal))
						{
							SPList list = GetList(sPWeb, SPListTemplateType.Posts);
							if (list != null)
							{
								Type typeFromHandle = typeof(BlogListEventReceiver);
								SPEventReceiverDefinitionCollection eventReceivers = list.EventReceivers;
								for (int num = eventReceivers.Count - 1; num >= 0; num--)
								{
									if (eventReceivers[num].Class == typeFromHandle.FullName)
									{
										eventReceivers[num].Delete();
									}
								}
							}
						}
						else if (string.Equals(upgradeActionName, "MySiteBlog_DeactivateO14Navigation", StringComparison.Ordinal))
						{
							Guid featureId = new Guid("6ADFF05C-D581-4C05-A6B9-920F15EC6FD9");
							if (sPWeb.Features[featureId] != null)
							{
								sPWeb.Features.Remove(featureId, force: true);
								ULS.SendTraceTag(2745360u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MySiteBlog_DeactivateO14Navigation: deactivated MySiteNavigation feature (id=" + featureId.ToString() + ") on [Blog web url=" + sPWeb.Url + "]");
							}
						}
					}
					else
					{
						ULS.SendTraceTag(1950357u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MySiteBlogfeaturereceiver.FeatureUpgrading: The blog web does not exist for this my site: {0}", sPSite.Url);
					}
				}
				else
				{
					ULS.SendTraceTag(1950358u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MySiteBlogfeaturereceiver.FeatureUpgrading: The URI_BlogWebId property does not exist on the my site root web");
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1950359u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MySiteBlogfeaturereceiver.FeatureUpgrading: Exception in the upgrader: {0}", ex);
			}
			ULS.SendTraceTag(1950360u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MySiteBlogfeaturereceiver.FeatureUpgrading: end");
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MySiteBlogFeatureReceiver()
	{
	}
}
