using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class ProfilePagesBdcAccessor
{
	private const int MaxTypeDescriptorNestingLevel = 20;

	internal const string TaskpaneActionPropertyName = "IsTaskpaneAction";

	internal const string ProfileHostUrlId = "Profile_HostURL";

	internal const string CurrentVersion = "16";

	internal const string VersionPropertyName = "Office Version";

	internal const string ProfilePageActionName = "View Profile";

	internal const string ProfilePageActionNameO12 = "View Profile (SharePoint 2007)";

	private Microsoft.SharePoint.BusinessData.Administration.Entity entity;

	private AdministrationMetadataCatalog adminMetadataCatalog;

	private MethodInstance finder;

	private List<Association> associations;

	public MethodInstance Finder
	{
		get
		{
			if (finder == null)
			{
				foreach (MethodInstance methodInstance in Entity.MethodInstances)
				{
					if (methodInstance.MethodInstanceType == MethodInstanceType.SpecificFinder && methodInstance.IsDefault)
					{
						finder = methodInstance;
						break;
					}
				}
			}
			return finder;
		}
	}

	public Microsoft.SharePoint.BusinessData.Administration.Entity Entity => entity;

	public AdministrationMetadataCatalog AdminMetadataCatalog => adminMetadataCatalog;

	public List<Association> Associations
	{
		get
		{
			if (associations == null)
			{
				associations = new List<Association>();
				foreach (Association item in Entity.AssociationsWithEntityAsSource)
				{
					if (item.MethodInstanceType.Equals(MethodInstanceType.AssociationNavigator) && !IsMultiSourceAssociation(item))
					{
						associations.Add(item);
					}
				}
			}
			return associations;
		}
	}

	public Microsoft.SharePoint.BusinessData.Administration.Action DefaultAction => Entity.DefaultAction;

	public string SystemInstanceName
	{
		get
		{
			string result = null;
			Microsoft.SharePoint.BusinessData.Administration.LobSystem lobSystem = entity.LobSystem;
			using (IEnumerator<Microsoft.SharePoint.BusinessData.Administration.LobSystemInstance> enumerator = lobSystem.LobSystemInstances.GetEnumerator())
			{
				if (enumerator.MoveNext())
				{
					Microsoft.SharePoint.BusinessData.Administration.LobSystemInstance current = enumerator.Current;
					result = current.Name;
				}
			}
			return result;
		}
	}

	internal ProfilePagesBdcAccessor(string entityNamespace, string entityName, AdministrationMetadataCatalog adminMetadataCatalog)
	{
		if (!string.IsNullOrEmpty(entityNamespace) && !string.IsNullOrEmpty(entityName) && adminMetadataCatalog != null)
		{
			this.adminMetadataCatalog = adminMetadataCatalog;
			entity = adminMetadataCatalog.GetEntity(entityNamespace, entityName);
		}
	}

	internal static string GetHostUrl(AdministrationMetadataCatalog catalog)
	{
		string result = null;
		if (catalog != null)
		{
			foreach (Property property in catalog.Properties)
			{
				if (property.Name.Equals("Profile_HostURL"))
				{
					result = property.Value as string;
				}
			}
		}
		return result;
	}

	internal static void SetHostUrl(string hostUrl, SPServiceContext context)
	{
		if (!(context != null))
		{
			return;
		}
		BdcServiceApplicationProxy defaultBdcServiceApplicationProxy = GetDefaultBdcServiceApplicationProxy(context);
		if (defaultBdcServiceApplicationProxy != null)
		{
			AdministrationMetadataCatalog defaultAdministrationMetadataCatalog = GetDefaultAdministrationMetadataCatalog(context);
			if (defaultAdministrationMetadataCatalog != null)
			{
				SetHostUrl(hostUrl, defaultBdcServiceApplicationProxy, defaultAdministrationMetadataCatalog);
			}
		}
	}

	internal static void SetHostUrl(string hostUrl, BdcServiceApplicationProxy proxy)
	{
		AdministrationMetadataCatalog administrationMetadataCatalog = null;
		if (proxy != null)
		{
			administrationMetadataCatalog = proxy.GetAdministrationMetadataCatalog();
			SetHostUrl(hostUrl, proxy, administrationMetadataCatalog);
		}
	}

	internal static void SetHostUrl(string hostUrl, BdcServiceApplicationProxy proxy, AdministrationMetadataCatalog catalog)
	{
		if (!(proxy != null) || catalog == null)
		{
			return;
		}
		hostUrl = hostUrl.Trim();
		ProfileProvisioner profileProvisioner = new ProfileProvisioner(proxy, catalog);
		if (!string.IsNullOrEmpty(hostUrl))
		{
			profileProvisioner.ValidateHost(hostUrl);
		}
		foreach (Property property in catalog.Properties)
		{
			if (property.Name.Equals("Profile_HostURL"))
			{
				catalog.Properties.Remove("Profile_HostURL");
				break;
			}
		}
		if (!string.IsNullOrEmpty(hostUrl))
		{
			catalog.Properties.Add("Profile_HostURL", hostUrl);
		}
	}

	public void SetDefaultAction(Uri profilePageUrl, SPWeb web)
	{
		UriBuilder uriBuilder = new UriBuilder(profilePageUrl);
		StringBuilder stringBuilder = new StringBuilder();
		byte b = 0;
		IList<Identifier> list = new List<Identifier>();
		checked
		{
			foreach (Identifier identifier in entity.Identifiers)
			{
				if (b > 0)
				{
					stringBuilder.Append("&");
				}
				stringBuilder.Append(identifier.Name);
				stringBuilder.Append("={");
				stringBuilder.Append(b);
				stringBuilder.Append("}");
				list.Add(identifier);
				b = (byte)unchecked((int)checked(unchecked((uint)b) + 1u));
			}
			uriBuilder.Query = stringBuilder.ToString();
			Microsoft.SharePoint.BusinessData.Administration.Action action = null;
			try
			{
				foreach (Microsoft.SharePoint.BusinessData.Administration.Action action2 in entity.Actions)
				{
					if (string.Compare(action2.Name, "View Profile", StringComparison.Ordinal) == 0)
					{
						action = action2;
						break;
					}
				}
				if (action != null && !IsForCurrentVersion(action))
				{
					action.Name = "View Profile (SharePoint 2007)";
					action.LocalizedDisplayName = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionActionNameO12);
					action.Update();
					action = null;
				}
				if (action != null)
				{
					action.Url = uriBuilder.ToString();
					foreach (ActionParameter actionParameter in action.ActionParameters)
					{
						actionParameter.Delete();
					}
				}
				else
				{
					action = entity.Actions.Create("View Profile", isCached: true, 1, isOpenedInNewWindow: false, uriBuilder.ToString(), "/" + SPUtility.GetLayoutsFolder(web) + "/" + web.Language.ToString(CultureInfo.InvariantCulture) + "/images/viewprof.gif");
					action.Properties.Add("IsTaskpaneAction", true);
					action.LocalizedDisplayName = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionActionName);
				}
			}
			catch (Microsoft.SharePoint.BusinessData.Administration.MetadataException ex)
			{
				string message = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrorOnActionCreation), new object[3] { entity.Name, SystemInstanceName, ex.Message });
				throw new ProfileProvisionException(message);
			}
			b = 0;
			foreach (Identifier item in list)
			{
				ActionParameterCollection actionParameters = action.ActionParameters;
				byte ordinalNumber = item.OrdinalNumber;
				byte num = b;
				b = (byte)unchecked((int)checked(unchecked((uint)num) + 1u));
				actionParameters.Create(ordinalNumber, isCached: true, num);
			}
			SetCurrentVersion(action);
			action.Update();
			entity.DefaultAction = action;
		}
	}

	private static bool IsForCurrentVersion(Microsoft.SharePoint.BusinessData.Administration.Action action)
	{
		foreach (Property property in action.Properties)
		{
			if (property.Name.Equals("Office Version"))
			{
				if ("16".Equals(property.Value))
				{
					return true;
				}
				return false;
			}
		}
		return false;
	}

	private static void SetCurrentVersion(Microsoft.SharePoint.BusinessData.Administration.Action action)
	{
		foreach (Property property in action.Properties)
		{
			if (property.Name.Equals("Office Version"))
			{
				property.Value = "16";
				return;
			}
		}
		action.Properties.Add("Office Version", "16");
	}

	internal static BdcServiceApplicationProxy GetBdcServiceApplicationProxy(string appIdQueryString)
	{
		BdcServiceApplicationProxy result = null;
		if (!string.IsNullOrEmpty(appIdQueryString))
		{
			appIdQueryString = appIdQueryString.Trim();
			SPFarm local = SPFarm.Local;
			if (local != null)
			{
				Guid guid;
				try
				{
					guid = new Guid(appIdQueryString);
				}
				catch (FormatException)
				{
					guid = Guid.Empty;
				}
				catch (OverflowException)
				{
					guid = Guid.Empty;
				}
				if (guid != Guid.Empty)
				{
					result = local.GetObject(guid) as BdcServiceApplicationProxy;
				}
				else
				{
					ULS.SendTraceTag(1681090160u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Monitorable, "BDC service application proxy Id " + appIdQueryString + " is invalid.");
				}
			}
		}
		return result;
	}

	internal static BdcServiceApplicationProxy GetDefaultBdcServiceApplicationProxy(SPServiceContext serviceContext)
	{
		BdcServiceApplicationProxy result = null;
		if (serviceContext != null)
		{
			result = serviceContext.GetDefaultProxy(typeof(BdcServiceApplicationProxy)) as BdcServiceApplicationProxy;
		}
		return result;
	}

	internal static AdministrationMetadataCatalog GetAdministrationMetadataCatalogByAppID(string appIdQueryString)
	{
		AdministrationMetadataCatalog result = null;
		BdcServiceApplicationProxy bdcServiceApplicationProxy = GetBdcServiceApplicationProxy(appIdQueryString);
		if (bdcServiceApplicationProxy != null)
		{
			result = bdcServiceApplicationProxy.GetAdministrationMetadataCatalog();
		}
		return result;
	}

	internal static AdministrationMetadataCatalog GetDefaultAdministrationMetadataCatalog(SPServiceContext serviceContext)
	{
		AdministrationMetadataCatalog result = null;
		if (serviceContext != null)
		{
			SPFarm local = SPFarm.Local;
			if (local != null)
			{
				BdcService value = local.Services.GetValue<BdcService>();
				if (value != null)
				{
					result = value.GetAdministrationMetadataCatalog(serviceContext);
				}
			}
			BdcService value2 = SPFarm.Local.Services.GetValue<BdcService>();
			if (value2 != null)
			{
				result = value2.GetAdministrationMetadataCatalog(serviceContext);
			}
		}
		return result;
	}

	internal bool HasWriteAccessToEntity()
	{
		IAccessControlList accessControlList = Entity.GetAccessControlList();
		return accessControlList.AccessCheck(BdcRights.Edit);
	}

	private static bool IsMultiSourceAssociation(Association association)
	{
		IEnumerator<EntityReference> enumerator = association.SourceEntityReferences.GetEnumerator();
		enumerator.MoveNext();
		return enumerator.MoveNext();
	}
}
