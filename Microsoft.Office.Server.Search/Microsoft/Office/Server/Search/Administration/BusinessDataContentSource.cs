using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Connector.BDC;
using Microsoft.Office.Server.Search.Connector.BDC.SPBDC;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a content source for Business Data Connectivity (BDC) service content. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class BusinessDataContentSource : ContentSource
{
	private static string[] bdcProtocols = new string[1] { "bdc3" };

	public override ContentSourceType Type => ContentSourceType.Business;

	internal BusinessDataContentSource(ContentSourceCollection parent, string name)
		: base(parent, name)
	{
		base.AllowedProtocols = bdcProtocols;
	}

	internal BusinessDataContentSource(ContentSourceCollection parent, Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
		: base(parent, settings.name)
	{
		RestoreState(settings);
		base.AllowedProtocols = bdcProtocols;
	}

	internal new void RestoreState(Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
	{
		base.RestoreState(settings);
	}

	internal static IEnumerable<SPServiceApplicationProxyGroup> GetBDCServiceApplicationProxyGroupNames()
	{
		SPFarm farm = SPFarm.Local;
		if (!(farm != null))
		{
			yield break;
		}
		SPServiceApplicationProxyGroupCollection proxyGroups = SPFarm.Local.ServiceApplicationProxyGroups;
		foreach (SPServiceApplicationProxyGroup item in proxyGroups)
		{
			yield return item;
		}
	}

	internal static List<ILobSystemInstance> GetLobSystemInstances(string bdcServiceApplicationProxyGroupName, Guid partitionId)
	{
		List<ILobSystemInstance> list = new List<ILobSystemInstance>();
		SPFarm local = SPFarm.Local;
		if (local != null)
		{
			SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = null;
			sPServiceApplicationProxyGroup = ((!string.Equals(bdcServiceApplicationProxyGroupName, "Default", StringComparison.OrdinalIgnoreCase)) ? local.ServiceApplicationProxyGroups.GetValue<SPServiceApplicationProxyGroup>(bdcServiceApplicationProxyGroupName) : local.ServiceApplicationProxyGroups.GetValue<SPServiceApplicationProxyGroup>(string.Empty));
			if (sPServiceApplicationProxyGroup != null)
			{
				SPServiceContext context = SPServiceContext.GetContext(sPServiceApplicationProxyGroup, SPSiteSubscriptionIdentifier.Default);
				BdcService value = local.Services.GetValue<BdcService>(string.Empty);
				if (context != null)
				{
					IMetadataCatalog databaseBackedMetadataCatalog = value.GetDatabaseBackedMetadataCatalog(context);
					foreach (KeyValuePair<string, ILobSystem> lobSystem in databaseBackedMetadataCatalog.GetLobSystems("*"))
					{
						foreach (KeyValuePair<string, ILobSystemInstance> lobSystemInstance in lobSystem.Value.GetLobSystemInstances())
						{
							list.Add(lobSystemInstance.Value);
						}
					}
				}
			}
			else
			{
				ULS.SendTraceTag(1702454327u, ULSCat.msoulscat_SEARCH_ConnectorFramework, ULSTraceLevel.High, "Proxygroup " + bdcServiceApplicationProxyGroupName + " not found");
			}
		}
		return list;
	}

	public static Uri ConstructStartAddress(string bdcApplicationProxyGroupName, Guid partitionId)
	{
		SPBdcUri sPBdcUri = new SPBdcUri(bdcApplicationProxyGroupName);
		sPBdcUri.PartitionId = partitionId;
		return sPBdcUri.ToUri(useLobSystemName: true);
	}

	public static Uri ConstructStartAddress(string bdcApplicationProxyGroupName, Guid partitionId, string lobSystemName, string lobSystemInstanceName)
	{
		return InternalConstructStartAddress(bdcApplicationProxyGroupName, partitionId, lobSystemName, lobSystemInstanceName);
	}

	private static Uri InternalConstructStartAddress(string bdcApplicationProxyGroupName, Guid partitionId, string lobSystemName, string lobSystemInstanceName)
	{
		List<ILobSystemInstance> lobSystemInstances = GetLobSystemInstances(bdcApplicationProxyGroupName, Guid.Empty);
		foreach (ILobSystemInstance item in lobSystemInstances)
		{
			if (string.Equals(lobSystemInstanceName, item.Name, StringComparison.OrdinalIgnoreCase) && string.Equals(lobSystemName, item.GetLobSystem().Name, StringComparison.OrdinalIgnoreCase))
			{
				if (Util.HasProperty("ShowInSearchUI", item))
				{
					SPBdcUri sPBdcUri = new SPBdcUri(bdcApplicationProxyGroupName);
					sPBdcUri.PartitionId = partitionId;
					sPBdcUri.LobSystemInstance = item;
					return sPBdcUri.ToUri(useLobSystemName: true);
				}
				ULS.SendTraceTag(1718497587u, ULSCat.msoulscat_SEARCH_ConnectorFramework, ULSTraceLevel.High, "LOBSystemInstance " + item.Name + "does not have the property ShowInSearchUI");
			}
			else
			{
				ULS.SendTraceTag(1718497588u, ULSCat.msoulscat_SEARCH_ConnectorFramework, ULSTraceLevel.High, "LOBSystemInstance " + item.Name + "does not does not exist in the LOBSystem " + lobSystemName);
			}
		}
		return null;
	}

	public static void ParseStartAddress(Uri startAddress, out string bdcAppName, out string lobSystemName, out string lobSystemInstanceName, out Guid partitionId)
	{
		SPBdcUri sPBdcUri = new SPBdcUri(startAddress);
		bdcAppName = sPBdcUri.ApplicationProxyGroupName;
		partitionId = sPBdcUri.PartitionId;
		if (sPBdcUri.LobSystem != null)
		{
			lobSystemName = sPBdcUri.LobSystem.Name;
			if (sPBdcUri.LobSystemInstance != null)
			{
				lobSystemInstanceName = sPBdcUri.LobSystemInstance.Name;
			}
			else
			{
				lobSystemInstanceName = string.Empty;
			}
		}
		else
		{
			lobSystemName = (lobSystemInstanceName = string.Empty);
		}
	}

	/// <summary>Updates a business data content source with the specified changes.</summary>
	public override void Update()
	{
		int hostDepth = 0;
		Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal[] array = base.StartAddresses.GetStartSeeds();
		if (array.Length == 1)
		{
			try
			{
				Uri uri = new Uri(array[0].uri);
				if (string.Equals(uri.Authority, "Local", StringComparison.OrdinalIgnoreCase))
				{
					hostDepth = 2;
				}
			}
			catch (ArgumentException)
			{
			}
		}
		base.Parent.Parent.SearchApplication.SearchApi.EditContentSource(base.Id, base.Name, base.Tag, hostDepth, int.MaxValue, followDirectories: true, base.StartAddresses.GetStartSeeds(), (base.FullCrawlSchedule == null) ? null : base.FullCrawlSchedule.GetTriggerBytes(), (base.IncrementalCrawlSchedule == null) ? null : base.IncrementalCrawlSchedule.GetTriggerBytes(), (int)base.CrawlPriority);
	}
}
