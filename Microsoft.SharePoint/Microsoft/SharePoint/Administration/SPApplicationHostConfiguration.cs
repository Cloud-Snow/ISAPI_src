using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.Web.Administration;

namespace Microsoft.SharePoint.Administration;

[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal static class SPApplicationHostConfiguration
{
	internal const string IIS7_SHAREPOINT_14_MODULE = "SharePoint14Module";

	internal const string IIS7_SHAREPOINT_NATIVEREQUESTMODULE = "SPNativeRequestModule";

	internal const string OWSSVR_PATH = "isapi\\owssvr.dll";

	internal const string AUTHOR_PATH = "isapi\\_vti_aut\\author.dll";

	internal const string ADMIN_PATH = "isapi\\_vti_adm\\admin.dll";

	internal const string SHTML_PATH = "isapi\\shtml.dll";

	internal const string NATIVEREQUESTMODULE_PATH = "isapi\\spnativerequestmodule.dll";

	internal static void EnsureGlobalConfiguration(string setupRootPath)
	{
		if (!SPIisProvisioningAssistant.StaticDeploymentEnabled)
		{
			SPIisServerManager.CommitChanges(delegate(ServerManager manager)
			{
				Configuration applicationHostConfiguration = manager.GetApplicationHostConfiguration();
				ConfigurationElementCollection collection = applicationHostConfiguration.GetSection("system.webServer/globalModules").GetCollection();
				ConfigurationElementCollection collection2 = applicationHostConfiguration.GetSection("system.webServer/staticContent").GetCollection();
				EnsureElement(collection, "add", new Dictionary<string, string> { { "name", "SharePoint14Module" } }, new Dictionary<string, string> { 
				{
					"image",
					Path.Combine(setupRootPath, "isapi\\owssvr.dll")
				} });
				EnsureElement(collection, "add", new Dictionary<string, string> { { "name", "SPNativeRequestModule" } }, new Dictionary<string, string> { 
				{
					"image",
					Path.Combine(setupRootPath, "isapi\\spnativerequestmodule.dll")
				} });
				ConfigurationSection section = applicationHostConfiguration.GetSection("system.webServer/httpCompression");
				ConfigurationElementCollection collection3 = section.GetCollection("dynamicTypes");
				collection3.Clear();
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "*/*" } }, new Dictionary<string, string> { { "enabled", "false" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "text/css" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "text/css; charset=utf-8" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "text/jscript" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "text/javascript" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "application/javascript" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "application/x-javascript" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "text/jscript; charset=utf-8" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "text/javascript; charset=utf-8" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "application/javascript; charset=utf-8" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "application/x-javascript; charset=utf-8" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "application/json" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "application/json; charset=utf-8" } }, new Dictionary<string, string> { { "enabled", "true" } });
				EnsureElement(collection3, "add", new Dictionary<string, string> { { "mimeType", "application/soap+xml; charset=utf-8" } }, new Dictionary<string, string> { { "enabled", "true" } });
				ConfigurationElementCollection collection4 = section.GetCollection("staticTypes");
				EnsureElement(collection4, "add", new Dictionary<string, string> { { "mimeType", "image/x-icon" } }, new Dictionary<string, string> { { "enabled", "true" } });
				section = applicationHostConfiguration.GetSection("system.webServer/serverRuntime");
				section.SetAttributeValue("frequentHitThreshold", 1);
				TimeSpan timeSpan = new TimeSpan(1, 0, 0);
				section.SetAttributeValue("frequentHitTimePeriod", timeSpan);
				section = applicationHostConfiguration.GetSection("system.webServer/httpCompression");
				section.SetAttributeValue("noCompressionForProxies", false);
				section.SetAttributeValue("noCompressionForHttp10", false);
				EnsureElement(collection2, "mimeMap", new Dictionary<string, string> { { "fileExtension", ".axd" } }, new Dictionary<string, string> { { "mimeType", "application/javascript" } });
				return true;
			});
		}
		else
		{
			ULS.SendTraceTag(4548257u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Skipping global module configuration since IISBlast is enabled.");
		}
	}

	internal static void RemoveGlobalConfiguration()
	{
		if (!SPIisProvisioningAssistant.StaticDeploymentEnabled)
		{
			SPIisServerManager.CommitChanges(delegate(ServerManager manager)
			{
				Configuration applicationHostConfiguration = manager.GetApplicationHostConfiguration();
				ConfigurationSection section = applicationHostConfiguration.GetSection("system.webServer/globalModules");
				ConfigurationElementCollection collection = section.GetCollection();
				ConfigurationElement configurationElement = FindElement(collection, "add", new Dictionary<string, string> { { "name", "SharePoint14Module" } });
				bool result = false;
				if (configurationElement != null)
				{
					collection.Remove(configurationElement);
					ULS.SendTraceTag(1668166448u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "The SharePoint IIS global module was removed.");
					result = true;
				}
				else
				{
					ULS.SendTraceTag(1668166449u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "The SharePoint IIS global module was not found, so removal was not necessary.");
				}
				ConfigurationElement configurationElement2 = FindElement(collection, "add", new Dictionary<string, string> { { "name", "SPNativeRequestModule" } });
				if (configurationElement2 != null)
				{
					collection.Remove(configurationElement2);
					ULS.SendTraceTag(532612u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "The SharePoint SPNativeRequestModule global module was removed.");
					result = true;
				}
				else
				{
					ULS.SendTraceTag(532613u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "The SPNativeRequestModule global module was not found, so removal was not necessary.");
				}
				return result;
			});
		}
		else
		{
			ULS.SendTraceTag(4548258u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Skipping removal of global module configuration since IISBlast is enabled.");
		}
	}

	internal static void EnsureGlobalModuleAppPool(string appPoolName)
	{
		ChangeGlobalModuleAppPool(appPoolName, removeAppPool: false);
	}

	internal static void RemoveGlobalModuleAppPool(string appPoolName)
	{
		ChangeGlobalModuleAppPool(appPoolName, removeAppPool: true);
	}

	private static void ChangeGlobalModuleAppPool(string appPoolName, bool removeAppPool)
	{
		SPIisServerManager.CommitChanges(delegate(ServerManager manager)
		{
			Configuration applicationHostConfiguration = manager.GetApplicationHostConfiguration();
			ConfigurationSection section = applicationHostConfiguration.GetSection("system.webServer/globalModules");
			ConfigurationElementCollection collection = section.GetCollection();
			ConfigurationElement configurationElement = FindElement(collection, "add", new Dictionary<string, string> { { "name", "SharePoint14Module" } });
			if (configurationElement == null)
			{
				if (!removeAppPool)
				{
					ULS.SendTraceTag(1718825778u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "The SharePoint IIS global module was not found. The Web Application Service may need to be upgraded or reprovisioned.");
				}
				return false;
			}
			string text = configurationElement.GetAttributeValue("preCondition") as string;
			if (text == null)
			{
				text = string.Empty;
			}
			List<string> list = new List<string>(text.Split(new char[1] { ',' }, StringSplitOptions.RemoveEmptyEntries));
			int num = -1;
			for (int i = 0; i < list.Count; i++)
			{
				if (list[i].StartsWith("appPoolName=", StringComparison.OrdinalIgnoreCase))
				{
					num = i;
					break;
				}
			}
			if (num == -1)
			{
				list.Add("appPoolName=");
				num = list.IndexOf("appPoolName=");
			}
			string text2 = list[num].Substring(12, list[num].Length - 12);
			List<string> list2 = new List<string>(text2.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries));
			bool flag = false;
			foreach (string item in list2)
			{
				if (string.Equals(item, appPoolName, StringComparison.OrdinalIgnoreCase))
				{
					flag = true;
					if (removeAppPool)
					{
						list2.Remove(item);
					}
					break;
				}
			}
			if (!flag && !removeAppPool)
			{
				list2.Add(appPoolName);
			}
			list[num] = "appPoolName=" + string.Join(";", list2.ToArray());
			configurationElement.SetAttributeValue("preCondition", string.Join(",", list.ToArray()));
			return true;
		});
	}

	internal static ConfigurationElement FindElement(ConfigurationElementCollection collection, string elementTagName, Dictionary<string, string> matchAttributes)
	{
		ConfigurationElement result = null;
		foreach (ConfigurationElement item in collection)
		{
			if (!string.Equals(item.ElementTagName, elementTagName, StringComparison.OrdinalIgnoreCase))
			{
				continue;
			}
			bool flag = true;
			if (matchAttributes != null)
			{
				foreach (KeyValuePair<string, string> matchAttribute in matchAttributes)
				{
					if (!string.Equals(item.GetAttributeValue(matchAttribute.Key) as string, matchAttribute.Value, StringComparison.OrdinalIgnoreCase))
					{
						flag = false;
						break;
					}
				}
			}
			if (flag)
			{
				result = item;
				break;
			}
		}
		return result;
	}

	internal static ConfigurationElement EnsureElement(ConfigurationElementCollection collection, string elementTagName, Dictionary<string, string> matchAttributes, Dictionary<string, string> setAttributes)
	{
		ConfigurationElement configurationElement = FindElement(collection, elementTagName, matchAttributes);
		bool flag = false;
		if (configurationElement == null)
		{
			configurationElement = collection.CreateElement(elementTagName);
			if (matchAttributes != null)
			{
				foreach (KeyValuePair<string, string> matchAttribute in matchAttributes)
				{
					configurationElement.SetAttributeValue(matchAttribute.Key, matchAttribute.Value);
				}
			}
			flag = true;
		}
		if (setAttributes != null)
		{
			foreach (KeyValuePair<string, string> setAttribute in setAttributes)
			{
				configurationElement.SetAttributeValue(setAttribute.Key, setAttribute.Value);
			}
		}
		if (flag)
		{
			collection.Add(configurationElement);
		}
		return configurationElement;
	}

	internal static string GetSiteName(long instanceId)
	{
		using (ServerManager serverManager = new ServerManager())
		{
			foreach (Site site in serverManager.Sites)
			{
				if (instanceId == site.Id)
				{
					return site.Name;
				}
			}
		}
		return null;
	}
}
