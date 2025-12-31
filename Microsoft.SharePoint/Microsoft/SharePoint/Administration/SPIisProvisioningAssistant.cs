using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Principal;
using System.Text;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.Web.Administration;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Administration;

internal static class SPIisProvisioningAssistant
{
	internal const string VERSION_FOLDER_STRING = "16";

	internal static readonly string WEB_CONFIG_PATH = "16\\config";

	private static readonly string StaticDeploymentSentinelFilePath = GetStaticDeploymentSentinelFilePath();

	internal static readonly bool StaticDeploymentEnabled = File.Exists(StaticDeploymentSentinelFilePath);

	internal static readonly SPAdministrationMutex ProvisioningLock = new SPAdministrationMutex("Global\\Microsoft.SharePoint.SPIisProvisioningLock");

	public static void ProvisionApplicationPool(string name, SecurityIdentifier sid, string password, SPIisApplicationPoolSettings settings)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (null == sid)
		{
			throw new ArgumentNullException("sid");
		}
		if (settings == null)
		{
			throw new ArgumentNullException("settings");
		}
		NTAccount identity = (NTAccount)sid.Translate(typeof(NTAccount));
		if (null == identity)
		{
			throw new ArgumentOutOfRangeException("sid");
		}
		ULS.SendTraceTag(1651340340u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Provisioning application pool '{0}'.", name);
		using (ProvisioningLock.Acquire())
		{
			SPIisServerManager.CommitChanges(delegate(ServerManager serverManager)
			{
				ApplicationPool applicationPool = serverManager.ApplicationPools[name];
				if (applicationPool == null)
				{
					if (settings.UpdateOnly)
					{
						ULS.SendTraceTag(1668232501u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Application pool '{0}' does not exist; skipping update.", name);
						return false;
					}
					ULS.SendTraceTag(1651340341u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Creating new application pool '{0}'.", name);
					applicationPool = serverManager.ApplicationPools.Add(name);
				}
				ProcessModelIdentityType identityType = GetIdentityType(sid);
				SPProvisioningAssistant.AddGroupMember(identity.Value, SPProvisioningAssistant.SPGroupsEnum.IIS_WPG);
				SPProvisioningAssistant.AddGroupMember(identity.Value, SPProvisioningAssistant.SPGroupsEnum.WSS_WPG);
				if (ProcessModelIdentityType.SpecificUser == identityType)
				{
					SPProvisioningAssistant.AddGroupMember(identity.Value, SPProvisioningAssistant.SPGroupsEnum.PerformanceMonitorUsers);
				}
				if (!StaticDeploymentEnabled)
				{
					applicationPool.ManagedRuntimeVersion = settings.ManagedRuntimeVersion;
					applicationPool.AutoStart = settings.AutoStart;
					applicationPool.ManagedPipelineMode = ManagedPipelineMode.Integrated;
					applicationPool.ProcessModel.IdleTimeout = settings.IdleTimeout;
					applicationPool.ProcessModel.PingingEnabled = true;
					applicationPool.Recycling.LogEventOnRecycle = RecyclingLogEventOnRecycle.Time | RecyclingLogEventOnRecycle.Requests | RecyclingLogEventOnRecycle.Schedule | RecyclingLogEventOnRecycle.Memory | RecyclingLogEventOnRecycle.IsapiUnhealthy | RecyclingLogEventOnRecycle.OnDemand | RecyclingLogEventOnRecycle.ConfigChange | RecyclingLogEventOnRecycle.PrivateMemory;
					applicationPool.Recycling.PeriodicRestart.Time = settings.PeriodicRestartTime;
					applicationPool.Recycling.PeriodicRestart.Schedule.Clear();
					if (settings.PeriodicRestartSchedule.HasValue)
					{
						applicationPool.Recycling.PeriodicRestart.Schedule.Add(settings.PeriodicRestartSchedule.Value);
					}
				}
				else
				{
					ULS.SendTraceTag(5645654u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "IISBlast is enabled, skipping configuration of application pool {0} except for identity.", name);
				}
				applicationPool.ProcessModel.IdentityType = identityType;
				if (ProcessModelIdentityType.SpecificUser == identityType)
				{
					applicationPool.ProcessModel.UserName = identity.Value;
					applicationPool.ProcessModel.Password = password;
				}
				if (settings.GrantCreateProcessPrivileges && ProcessModelIdentityType.SpecificUser == identityType)
				{
					SPProvisioningAssistant.AddLaunchOnBehalfOfPrivileges(identity.Value);
				}
				try
				{
					ApplyAspNet35ThrottlingWorkaround();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1731737396u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Failed to set MaxConcurrentRequestsPerCPU registry key. Exception: {0}", ex.ToString());
				}
				return true;
			});
			ULS.SendTraceTag(1651340342u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Application pool '{0}' provisioning complete.", name);
		}
	}

	private static void ApplyAspNet35ThrottlingWorkaround()
	{
		RegistryKey registryKey = null;
		try
		{
			registryKey = Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\ASP.NET\\2.0.50727.0", writable: true);
			if (registryKey != null)
			{
				object value = registryKey.GetValue("MaxConcurrentRequestsPerCPU");
				if (value == null)
				{
					registryKey.SetValue("MaxConcurrentRequestsPerCPU", 5000, RegistryValueKind.DWord);
				}
			}
		}
		finally
		{
			registryKey?.Close();
		}
	}

	public static void UnprovisionApplicationPool(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		ULS.SendTraceTag(1651340343u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Unprovisioning application pool '{0}'.", name);
		if (StaticDeploymentEnabled)
		{
			ULS.SendTraceTag(5325579u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "IISBlast is enabled, skipping removal of application pool {0}.", name);
		}
		else
		{
			using (ProvisioningLock.Acquire())
			{
				SPIisServerManager.CommitChanges(delegate(ServerManager serverManager)
				{
					if (!IsApplicationPoolInUse(serverManager, name))
					{
						ApplicationPool applicationPool = serverManager.ApplicationPools[name];
						if (applicationPool != null)
						{
							ULS.SendTraceTag(1651340344u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Removing application pool '{0}.", name);
							serverManager.ApplicationPools.Remove(applicationPool);
							return true;
						}
					}
					return false;
				});
			}
		}
		ULS.SendTraceTag(1651340345u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Application pool '{0}' unprovisioning complete.", name);
	}

	public static void ProvisionSite(string name, string physicalPath, string applicationPoolName, SPIisSiteSettings settings)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (physicalPath == null)
		{
			throw new ArgumentNullException("physicalPath");
		}
		if (applicationPoolName == null)
		{
			throw new ArgumentNullException("applicationPoolName");
		}
		if (settings == null)
		{
			throw new ArgumentNullException("settings");
		}
		if (settings.Bindings == null || settings.Bindings.Count == 0)
		{
			throw new ArgumentOutOfRangeException("settings");
		}
		ULS.SendTraceTag(1651340592u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Provisioning site '{0}' at path '{1}'.", name, physicalPath);
		using (ProvisioningLock.Acquire())
		{
			SPIisBinding[] bindings = settings.Bindings.ToArray();
			if (!StaticDeploymentEnabled)
			{
				SPIisServerManager.CommitChanges(delegate(ServerManager serverManager)
				{
					Site site = serverManager.Sites[name];
					if (site == null)
					{
						if (settings.UpdateOnly)
						{
							ULS.SendTraceTag(1681078066u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Site '{0}' does not exist; skipping update.", name);
							return false;
						}
						site = serverManager.Sites.Add(name, bindings[0].BindingInformation, bindings[0].Protocol, physicalPath);
					}
					site.Bindings.Clear();
					SPIisBinding[] array2 = bindings;
					foreach (SPIisBinding sPIisBinding2 in array2)
					{
						if (sPIisBinding2.IsSecureBinding)
						{
							ULS.SendTraceTag(1651340594u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Adding secure binding '{0}' with SSL certificate '{1}:{2}' in store '{3}'.", sPIisBinding2.BindingInformation, sPIisBinding2.CertificateFindType, sPIisBinding2.CertificateFindValue, sPIisBinding2.CertificateStoreName);
							site.Bindings.Add(sPIisBinding2.BindingInformation, sPIisBinding2.GetCertificateHash(), sPIisBinding2.CertificateStoreName);
						}
						else
						{
							ULS.SendTraceTag(1651340595u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Adding binding '{0}' for protocol '{1}'.", sPIisBinding2.BindingInformation, sPIisBinding2.Protocol);
							site.Bindings.Add(sPIisBinding2.BindingInformation, sPIisBinding2.Protocol);
						}
					}
					Application application = site.Applications["/"];
					if (application == null)
					{
						application = site.Applications.Add("/", physicalPath);
					}
					application.ApplicationPoolName = applicationPoolName;
					application.EnabledProtocols = string.Empty;
					Configuration applicationHostConfiguration = serverManager.GetApplicationHostConfiguration();
					if (applicationHostConfiguration == null)
					{
						throw new InvalidOperationException("Application host configuration not found.");
					}
					string name2 = site.Name;
					if (settings.Handlers != null)
					{
						ConfigurationSection section = applicationHostConfiguration.GetSection("system.webServer/handlers", name2);
						ConfigurationElementCollection collection = section.GetCollection();
						collection.Clear();
						foreach (SPIisHandler handler in settings.Handlers)
						{
							ConfigurationElement configurationElement = collection.CreateElement();
							foreach (string attributeName in handler.GetAttributeNames())
							{
								configurationElement.SetAttributeValue(attributeName, handler.GetAttributeValue(attributeName));
							}
							collection.Add(configurationElement);
						}
					}
					if (settings.Modules != null)
					{
						ConfigurationSection section2 = applicationHostConfiguration.GetSection("system.webServer/modules", name2);
						ConfigurationElementCollection collection2 = section2.GetCollection();
						collection2.Clear();
						foreach (SPIisModule module in settings.Modules)
						{
							ConfigurationElement configurationElement2 = collection2.CreateElement();
							foreach (string attributeName2 in module.GetAttributeNames())
							{
								configurationElement2.SetAttributeValue(attributeName2, module.GetAttributeValue(attributeName2));
							}
							collection2.Add(configurationElement2);
						}
					}
					ConfigurationSection section3 = applicationHostConfiguration.GetSection("system.webServer/security/authentication/anonymousAuthentication", name2);
					section3.RevertToParent();
					section3.SetAttributeValue("enabled", false);
					section3.OverrideMode = OverrideMode.Allow;
					ConfigurationSection section4 = applicationHostConfiguration.GetSection("system.webServer/security/authentication/basicAuthentication", name2);
					section4.RevertToParent();
					section4.SetAttributeValue("enabled", false);
					section4.OverrideMode = OverrideMode.Allow;
					ConfigurationSection section5 = applicationHostConfiguration.GetSection("system.webServer/security/authentication/clientCertificateMappingAuthentication", name2);
					section5.RevertToParent();
					section5.SetAttributeValue("enabled", false);
					section5.OverrideMode = OverrideMode.Allow;
					ConfigurationSection section6 = applicationHostConfiguration.GetSection("system.webServer/security/authentication/digestAuthentication", name2);
					section6.RevertToParent();
					section6.SetAttributeValue("enabled", false);
					section6.OverrideMode = OverrideMode.Allow;
					ConfigurationSection section7 = applicationHostConfiguration.GetSection("system.webServer/security/authentication/iisClientCertificateMappingAuthentication", name2);
					section7.RevertToParent();
					section7.SetAttributeValue("enabled", false);
					section7.OverrideMode = OverrideMode.Allow;
					ConfigurationSection section8 = applicationHostConfiguration.GetSection("system.webServer/security/authentication/windowsAuthentication", name2);
					section8.RevertToParent();
					section8.SetAttributeValue("enabled", true);
					section8.OverrideMode = OverrideMode.Allow;
					return true;
				});
				ULS.SendTraceTag(1651340596u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Site '{0}' provisioning complete.", name);
			}
			else
			{
				ULS.SendTraceTag(4548253u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Skipping provisioning site '{0}' at path '{1}' since IISBlast is enabled (except for bindings).", name, physicalPath);
				SPIisServerManager.CommitChanges(delegate(ServerManager serverManager)
				{
					Site site = serverManager.Sites[name];
					if (site == null)
					{
						if (settings.UpdateOnly)
						{
							ULS.SendTraceTag(4548254u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Site '{0}' does not exist; skipping update.", name);
							return false;
						}
						throw new InvalidOperationException("Site not found.");
					}
					site.Bindings.Clear();
					SPIisBinding[] array2 = bindings;
					foreach (SPIisBinding sPIisBinding2 in array2)
					{
						if (sPIisBinding2.IsSecureBinding)
						{
							ULS.SendTraceTag(4548255u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Adding secure binding '{0}' with SSL certificate '{1}:{2}' in store '{3}'.", sPIisBinding2.BindingInformation, sPIisBinding2.CertificateFindType, sPIisBinding2.CertificateFindValue, sPIisBinding2.CertificateStoreName);
							site.Bindings.Add(sPIisBinding2.BindingInformation, sPIisBinding2.GetCertificateHash(), sPIisBinding2.CertificateStoreName);
						}
						else
						{
							ULS.SendTraceTag(4548256u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Adding binding '{0}' for protocol '{1}'.", sPIisBinding2.BindingInformation, sPIisBinding2.Protocol);
							site.Bindings.Add(sPIisBinding2.BindingInformation, sPIisBinding2.Protocol);
						}
					}
					return true;
				});
			}
			List<string> addresses = new List<string>();
			List<int> list = new List<int>();
			SPIisBinding[] array = bindings;
			foreach (SPIisBinding sPIisBinding in array)
			{
				if (sPIisBinding.IsIPBinding)
				{
					list.Add(sPIisBinding.Port);
				}
			}
			SPFirewallAssistant.CreateOpenTcpPortRule(name, addresses, list, edgeTraversal: false);
		}
	}

	public static void UnprovisionSite(string name, bool removeApplicationPools)
	{
		if (string.IsNullOrEmpty("name"))
		{
			throw new ArgumentNullException("name");
		}
		ULS.SendTraceTag(1651340597u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Unrovisioning site '{0}'.", name);
		using (ProvisioningLock.Acquire())
		{
			if (!StaticDeploymentEnabled)
			{
				SPIisServerManager.CommitChanges(delegate(ServerManager serverManager)
				{
					HashSet<string> hashSet = new HashSet<string>();
					Site site = serverManager.Sites[name];
					if (site != null)
					{
						if (removeApplicationPools)
						{
							foreach (Application application in site.Applications)
							{
								hashSet.Add(application.ApplicationPoolName);
							}
						}
						serverManager.Sites.Remove(site);
						if (removeApplicationPools)
						{
							foreach (string item in hashSet)
							{
								if (!IsApplicationPoolInUse(serverManager, item))
								{
									ApplicationPool applicationPool = serverManager.ApplicationPools[item];
									if (applicationPool != null)
									{
										ULS.SendTraceTag(1651340598u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Removing application pool '{0}'.", applicationPool.Name);
										serverManager.ApplicationPools.Remove(applicationPool);
									}
								}
							}
						}
						return true;
					}
					return false;
				});
			}
			else
			{
				ULS.SendTraceTag(4756755u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Skipping uprovisioning site '{0}' since IISBlast is enabled.", name);
			}
			SPFirewallAssistant.DeleteRule(name);
		}
		ULS.SendTraceTag(1651340599u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Site '{0}' unprovisioning complete.", name);
	}

	public static void ProvisionApplication(string siteName, string path, string physicalPath, string applicationPoolName, SPIisApplicationSettings settings)
	{
		if (string.IsNullOrEmpty(siteName))
		{
			throw new ArgumentNullException("siteName");
		}
		if (string.IsNullOrEmpty(path))
		{
			throw new ArgumentNullException("path");
		}
		if (string.IsNullOrEmpty(physicalPath))
		{
			throw new ArgumentNullException("physicalPath");
		}
		if (string.IsNullOrEmpty(applicationPoolName))
		{
			throw new ArgumentNullException("applicationPoolName");
		}
		if (settings == null)
		{
			throw new ArgumentNullException("settings");
		}
		ULS.SendTraceTag(1651340600u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Provisioning application '{1}' on site '{0}' with application pool '{2}'.", siteName, path, applicationPoolName);
		using (ProvisioningLock.Acquire())
		{
			SPIisServerManager.CommitChanges(delegate(ServerManager serverManager)
			{
				Site site = serverManager.Sites[siteName];
				if (site == null)
				{
					throw new InvalidOperationException("Site not found.");
				}
				Application application = site.Applications[path];
				if (application == null)
				{
					ULS.SendTraceTag(1651340601u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Adding new application '{1}' on site '{0}' at physical path '{2}'.", siteName, path, physicalPath);
					application = site.Applications.Add(path, physicalPath);
				}
				else
				{
					application.Path = path;
					VirtualDirectory virtualDirectory = application.VirtualDirectories["/"];
					if (virtualDirectory == null)
					{
						ULS.SendTraceTag(1651340848u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Adding new root virtual directory for application '{1}' on site '{0}' at physical path '{2}'.", siteName, path, physicalPath);
						virtualDirectory = application.VirtualDirectories.Add(path, physicalPath);
					}
					else
					{
						ULS.SendTraceTag(1651340849u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Setting physical path for application '{1}' on site '{0}' to '{2}'.", siteName, path, physicalPath);
						virtualDirectory.PhysicalPath = physicalPath;
					}
				}
				ULS.SendTraceTag(1651340850u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Setting application pool for application '{1}' on site '{0}' to '{2}'.", siteName, path, applicationPoolName);
				application.ApplicationPoolName = applicationPoolName;
				string text = JoinStrings(",", settings.EnabledProtocols);
				ULS.SendTraceTag(1651340851u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Setting enabled protocols for application '{1}' on site '{0}' to '{2}'.", siteName, path, text);
				application.EnabledProtocols = text;
				return true;
			});
			ULS.SendTraceTag(1651340852u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Application '{1}' provisioning complete on site '{0}'.", siteName, path);
		}
	}

	public static void UnprovisionApplication(string siteName, string path, bool removeApplicationPool)
	{
		if (string.IsNullOrEmpty(siteName))
		{
			throw new ArgumentNullException("siteName");
		}
		if (string.IsNullOrEmpty(path))
		{
			throw new ArgumentNullException("path");
		}
		ULS.SendTraceTag(1651340853u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Unprovisioning application '{1}' on site '{0}'.", siteName, path);
		using (ProvisioningLock.Acquire())
		{
			SPIisServerManager.CommitChanges(delegate(ServerManager serverManager)
			{
				Site site = serverManager.Sites[siteName];
				if (site == null)
				{
					throw new InvalidOperationException();
				}
				Application application = site.Applications[path];
				if (application != null)
				{
					ApplicationPool applicationPool = serverManager.ApplicationPools[application.ApplicationPoolName];
					ULS.SendTraceTag(1651340854u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Removing application '{1}' on site '{0}'.", siteName, path);
					site.Applications.Remove(application);
					if (removeApplicationPool && applicationPool != null && !IsApplicationPoolInUse(serverManager, applicationPool.Name))
					{
						if (!StaticDeploymentEnabled)
						{
							ULS.SendTraceTag(1651340855u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Removing application pool '{0}'.", applicationPool.Name);
							serverManager.ApplicationPools.Remove(applicationPool);
						}
						else
						{
							ULS.SendTraceTag(5828834u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "IISBlast is enabled.  Skipping removal of application pool '{0}'.", applicationPool.Name);
						}
					}
				}
				return true;
			});
		}
		ULS.SendTraceTag(1651340856u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Application '{1}' provisioning complete on site '{0}'.", siteName, path);
	}

	private static bool IsApplicationPoolInUse(ServerManager serverManager, string name)
	{
		if (serverManager == null)
		{
			throw new ArgumentNullException("serverManager");
		}
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		foreach (Site site in serverManager.Sites)
		{
			foreach (Application application in site.Applications)
			{
				if (application.ApplicationPoolName.Equals(name, StringComparison.OrdinalIgnoreCase))
				{
					ULS.SendTraceTag(1651341109u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Application pool '{0}' is in use by application '{2}' on site '{1}'.", name, site.Name, application.Path);
					return true;
				}
			}
		}
		return false;
	}

	private static string JoinStrings(string separator, IEnumerable<string> strings)
	{
		if (separator == null)
		{
			throw new ArgumentNullException("separator");
		}
		if (strings == null)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = false;
		foreach (string @string in strings)
		{
			if (flag)
			{
				stringBuilder.Append(separator);
			}
			else
			{
				flag = true;
			}
			stringBuilder.Append(@string);
		}
		return stringBuilder.ToString();
	}

	private static ProcessModelIdentityType GetIdentityType(SecurityIdentifier sid)
	{
		if (null == sid)
		{
			throw new ArgumentNullException("sid");
		}
		if (sid.IsWellKnown(WellKnownSidType.NetworkServiceSid))
		{
			return ProcessModelIdentityType.NetworkService;
		}
		if (sid.IsWellKnown(WellKnownSidType.LocalServiceSid))
		{
			return ProcessModelIdentityType.LocalService;
		}
		if (sid.IsWellKnown(WellKnownSidType.LocalSystemSid))
		{
			return ProcessModelIdentityType.LocalSystem;
		}
		return ProcessModelIdentityType.SpecificUser;
	}

	private static string GetStaticDeploymentSentinelFilePath()
	{
		return Path.Combine(SPAdministrationServiceUtilities.GetRootSetupPath(WEB_CONFIG_PATH), "IISBlastEnabled.txt");
	}
}
