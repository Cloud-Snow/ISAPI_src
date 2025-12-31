using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

internal sealed class FarmMigrator
{
	private const string ParentServiceApplicationProxyGroupName = "ParentSSP";

	internal static void MigrateSharedResourceProviders(SPLog log, SPFarm fromFarm, SPFarm toFarm)
	{
		if (log == null)
		{
			throw new ArgumentNullException("log");
		}
		log.Info("Migrating SSP's");
		if (null == fromFarm)
		{
			throw new ArgumentNullException("fromFarm");
		}
		if (null == toFarm)
		{
			throw new ArgumentNullException("toFarm");
		}
		ServerFarm serverFarm = ServerFarm.Open(fromFarm);
		if (null == serverFarm)
		{
			throw new InvalidOperationException();
		}
		Guid guid = Guid.Empty;
		SharedResourceProvider defaultSharedResourceProvider = serverFarm.DefaultSharedResourceProvider;
		if (null != defaultSharedResourceProvider)
		{
			log.Info("Found default SSP '" + defaultSharedResourceProvider.Name + "'");
			guid = defaultSharedResourceProvider.Id;
		}
		IEnumerable<SharedResourceProvider> sharedResourceProviders = serverFarm.SharedResourceProviders;
		if (sharedResourceProviders != null)
		{
			foreach (SharedResourceProvider item in sharedResourceProviders)
			{
				if (!(null != item))
				{
					continue;
				}
				log.Info("Creating upgradable object for SSP '" + item.Name + "'");
				SharedDatabase serviceDatabase = item.ServiceDatabase;
				if (!(null != serviceDatabase))
				{
					continue;
				}
				log.Info("Found SSP database '" + serviceDatabase.Name + "'");
				bool flag = item.Id == guid;
				string text = item.Name + "_V14";
				log.Debug("Upgrading SSP application pool '" + text + "'");
				SPProcessIdentityCollection sPProcessIdentityCollection = new SPProcessIdentityCollection(item);
				SPProcessIdentity value = sPProcessIdentityCollection.GetValue<SPProcessIdentity>();
				SPIisWebServiceApplicationPool applicationPool = SPIisWebServiceApplicationPool.UpgradeFromProcessIdentity(value, text);
				log.Debug("Creating upgradable SSP object '" + item.Name + "'");
				SharedResourceProvider12 sharedResourceProvider = new SharedResourceProvider12(toFarm, item, flag, applicationPool);
				sharedResourceProvider.NeedsUpgrade = true;
				sharedResourceProvider.Update(ensure: true);
				log.Debug("Created upgradable SSP object '" + sharedResourceProvider.Name + "'");
				if (flag)
				{
					continue;
				}
				SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = toFarm.ServiceApplicationProxyGroups.GetValue<SPServiceApplicationProxyGroup>(sharedResourceProvider.Name);
				if (null == sPServiceApplicationProxyGroup)
				{
					log.Debug("Creating a new proxy group with name '" + sharedResourceProvider.Name + "'");
					sPServiceApplicationProxyGroup = new SPServiceApplicationProxyGroup(sharedResourceProvider.Name, toFarm);
					sPServiceApplicationProxyGroup.Update();
				}
				if (null != sPServiceApplicationProxyGroup)
				{
					log.Debug("Associating web applications with proxy group");
					foreach (SPWebApplication webApplication in item.WebApplications)
					{
						log.Info("Associating web application '" + webApplication.Name + "' with proxy group '" + sPServiceApplicationProxyGroup.Name + "'");
						webApplication.ServiceApplicationProxyGroup = sPServiceApplicationProxyGroup;
						webApplication.Update();
					}
				}
				else
				{
					log.Debug("SSP proxy group not found.");
				}
			}
		}
		else
		{
			log.Debug("SSP list not found.");
		}
		if (serverFarm.IsChildFarm && Guid.Empty != guid)
		{
			string text2 = "ParentSSP";
			SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup2 = toFarm.ServiceApplicationProxyGroups[text2];
			if (null == sPServiceApplicationProxyGroup2)
			{
				log.Info("Creating proxy group '" + text2 + "'");
				sPServiceApplicationProxyGroup2 = new SPServiceApplicationProxyGroup(text2, toFarm);
				sPServiceApplicationProxyGroup2.Update();
			}
			SPWebService value2 = fromFarm.Services.GetValue<SPWebService>();
			if (!(null == value2))
			{
				foreach (SPWebApplication webApplication2 in value2.WebApplications)
				{
					if (serverFarm.IsChildWebApplication(webApplication2))
					{
						log.Info("Associating web application '" + webApplication2.Name + "' with proxy group '" + sPServiceApplicationProxyGroup2.Name + "'");
						webApplication2.ServiceApplicationProxyGroup = sPServiceApplicationProxyGroup2;
						webApplication2.Update();
					}
				}
				return;
			}
			log.Warning("Unable to find the web service.  Web applications that were associated with the parent SSP will be associated with the default service application proxy group.");
		}
		else
		{
			log.Debug("The farm is not a child farm or the parent SSP is the default SSP.");
		}
	}
}
