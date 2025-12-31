using System;
using System.Collections.Generic;
using System.DirectoryServices;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.Web.Administration;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPIisApplicationPool : SPMetabaseObject
{
	public enum SPIisApplicationPoolState
	{
		Starting = 1,
		Started,
		Stopping,
		Stopped
	}

	internal static char[] s_IllegalApplicationPoolNameCharacters = new char[17]
	{
		'\\', '/', ':', '=', '"', '|', '<', '>', '*', '?',
		']', '[', '+', ';', ',', '@', '&'
	};

	public PipelineMode ManagedPipelineMode
	{
		get
		{
			return (PipelineMode)base.CurrentDirectoryEntry.Properties["managedPipelineMode"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["managedPipelineMode"].Value = (int)value;
		}
	}

	public bool PingingEnabled
	{
		get
		{
			return (bool)base.CurrentDirectoryEntry.Properties["PingingEnabled"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["PingingEnabled"].Value = value;
		}
	}

	public int PeriodicRestartMemory
	{
		get
		{
			return (int)base.CurrentDirectoryEntry.Properties["PeriodicRestartMemory"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["PeriodicRestartMemory"].Value = value;
		}
	}

	public int PeriodicRestartPrivateMemory
	{
		get
		{
			return (int)base.CurrentDirectoryEntry.Properties["PeriodicRestartPrivateMemory"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["PeriodicRestartPrivateMemory"].Value = value;
		}
	}

	public int RapidFailProtectionMaxCrashes
	{
		get
		{
			return (int)base.CurrentDirectoryEntry.Properties["rapidFailProtectionMaxCrashes"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["rapidFailProtectionMaxCrashes"].Value = value;
		}
	}

	protected override string SchemaClassName => SPConstants.IisApplicationPoolSchemaClassName;

	public IdentityType CurrentIdentityType
	{
		get
		{
			return (IdentityType)base.CurrentDirectoryEntry.Properties["AppPoolIdentityType"].Value;
		}
		set
		{
			if (value == IdentityType.LocalSystem)
			{
				throw new ArgumentException(SPResource.GetString("LocalSystemCannotBeApplicationPoolAccount"));
			}
			base.CurrentDirectoryEntry.Properties["AppPoolIdentityType"].Value = value;
		}
	}

	public SPIisApplicationPoolState State => (SPIisApplicationPoolState)base.CurrentDirectoryEntry.Properties["AppPoolState"].Value;

	public string Username
	{
		get
		{
			return (string)base.CurrentDirectoryEntry.Properties["WAMUserName"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["WAMUserName"].Value = value;
		}
	}

	public SecureString Password
	{
		get
		{
			return SPSecureString.FromString((string)base.CurrentDirectoryEntry.Properties["WAMUserPass"].Value);
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["WAMUserPass"].Value = SPSecureString.ToString(value);
		}
	}

	public TimeSpan IdleTimeout
	{
		set
		{
			base.CurrentDirectoryEntry.Properties["IdleTimeout"].Value = (int)value.TotalMinutes;
		}
	}

	public bool LogEventOnRecycle
	{
		get
		{
			return (int)base.CurrentDirectoryEntry.Properties["LogEventOnRecycle"].Value == 255;
		}
		set
		{
			if (value)
			{
				base.CurrentDirectoryEntry.Properties["LogEventOnRecycle"].Value = 255;
			}
			else
			{
				base.CurrentDirectoryEntry.Properties["LogEventOnRecycle"].Value = 0;
			}
		}
	}

	public uint PeriodicRestartTime
	{
		get
		{
			PropertyValueCollection propertyValueCollection = base.CurrentDirectoryEntry.Properties["PeriodicRestartTime"];
			return (uint)(int)propertyValueCollection.Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["PeriodicRestartTime"].Value = value;
		}
	}

	public string PeriodicRestartSchedule
	{
		get
		{
			return (string)base.CurrentDirectoryEntry.Properties["PeriodicRestartSchedule"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["PeriodicRestartSchedule"].Value = value;
		}
	}

	public string ManagedRuntimeVersion
	{
		get
		{
			string text = null;
			try
			{
				return (string)base.CurrentDirectoryEntry.Properties["ManagedRuntimeVersion"].Value;
			}
			catch (Exception)
			{
				return null;
			}
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["ManagedRuntimeVersion"].Value = value;
		}
	}

	public SPIisApplicationPool(string name)
		: base(new SPIisService().ApplicationPools, name)
	{
		SPUtilityInternal.ValidateString(name, s_IllegalApplicationPoolNameCharacters);
	}

	public static bool Recycle(string applicationPoolName)
	{
		using SPIisApplicationPool sPIisApplicationPool = new SPIisApplicationPool(applicationPoolName);
		return sPIisApplicationPool.Recycle();
	}

	public static bool Stop(string applicationPoolName)
	{
		using SPIisApplicationPool sPIisApplicationPool = new SPIisApplicationPool(applicationPoolName);
		return sPIisApplicationPool.Stop();
	}

	public static bool Start(string applicationPoolName)
	{
		using SPIisApplicationPool sPIisApplicationPool = new SPIisApplicationPool(applicationPoolName);
		return sPIisApplicationPool.Start();
	}

	public bool Recycle()
	{
		return InvokeMethod("Recycle");
	}

	public bool Stop()
	{
		return SynchronousStop(0);
	}

	internal bool SynchronousStop(int waitTimeOut)
	{
		bool flag = InvokeMethod("Stop");
		bool result = SynchronousWait(waitTimeOut, SPIisApplicationPoolState.Stopped);
		if (flag)
		{
			return result;
		}
		return false;
	}

	private bool SynchronousWait(int waitTimeOut, SPIisApplicationPoolState targetState)
	{
		if (waitTimeOut == 0)
		{
			return true;
		}
		DateTime dateTime = DateTime.Now.AddMilliseconds(waitTimeOut);
		while (DateTime.Now < dateTime)
		{
			if (targetState == State)
			{
				return true;
			}
			Thread.Sleep(1000);
		}
		return targetState == State;
	}

	public bool Start()
	{
		return SynchronousStart(0);
	}

	internal bool SynchronousStart(int waitTimeOut)
	{
		bool flag = InvokeMethod("Start");
		bool result = SynchronousWait(waitTimeOut, SPIisApplicationPoolState.Started);
		if (flag)
		{
			return result;
		}
		return false;
	}

	private static bool IsSharePointSite(string hardDrive, string ourLocation)
	{
		if (hardDrive.Contains(ourLocation))
		{
			return true;
		}
		FileInfo fileInfo = new FileInfo(hardDrive + "\\_vti_pvt\\service.cnf");
		if (!fileInfo.Exists)
		{
			return false;
		}
		string value = string.Format(CultureInfo.InvariantCulture, SPConstants.vtiMetadictFormat, new object[1] { "16" }) + ".";
		using (StreamReader streamReader = fileInfo.OpenText())
		{
			string text = "";
			while ((text = streamReader.ReadLine()) != null)
			{
				if (text.Contains(value))
				{
					return true;
				}
			}
		}
		return false;
	}

	internal static List<string> GetSharePointAppPools()
	{
		Dictionary<string, bool> dictionary = new Dictionary<string, bool>();
		string rootSetupPath = SPAdministrationServiceUtilities.GetRootSetupPath("");
		Dictionary<string, bool> dictionary2 = new Dictionary<string, bool>();
		using (ServerManager serverManager = new ServerManager())
		{
			foreach (Site site in serverManager.Sites)
			{
				string name = site.Name;
				foreach (Application application in site.Applications)
				{
					bool flag = false;
					foreach (VirtualDirectory virtualDirectory in application.VirtualDirectories)
					{
						string physicalPath = virtualDirectory.PhysicalPath;
						if (IsSharePointSite(physicalPath, rootSetupPath))
						{
							dictionary2[name] = true;
							flag = true;
							break;
						}
					}
					if (flag)
					{
						break;
					}
				}
			}
			foreach (Site site2 in serverManager.Sites)
			{
				if (!dictionary2.ContainsKey(site2.Name))
				{
					continue;
				}
				foreach (Application application2 in site2.Applications)
				{
					string applicationPoolName = application2.ApplicationPoolName;
					if (!dictionary.ContainsKey(applicationPoolName))
					{
						dictionary[applicationPoolName] = true;
					}
				}
			}
		}
		List<string> list = new List<string>();
		foreach (string key in dictionary.Keys)
		{
			list.Add(key);
		}
		return list;
	}

	internal static bool IsRunningSideBySideASP(string appPool)
	{
		Version version = null;
		try
		{
			using DirectoryEntry directoryEntry = new DirectoryEntry("IIS://localhost/w3svc");
			foreach (DirectoryEntry child in directoryEntry.Children)
			{
				if (!DirectoryEntry.Exists(child.Path + "/Root"))
				{
					child.Dispose();
					continue;
				}
				string str = null;
				using (DirectoryEntry directoryEntry3 = new DirectoryEntry(child.Path + "/Root"))
				{
					str = (string)directoryEntry3.Properties["AppPoolId"].Value;
				}
				if (!SPUtilityInternal.StsCompareStrings(str, appPool))
				{
					child.Dispose();
					continue;
				}
				object[] scriptMaps = (object[])child.Properties["ScriptMaps"].Value;
				child.Dispose();
				if (version == null)
				{
					version = SPIisWebSite.GetRegisteredRuntime(scriptMaps);
				}
				else if (version != SPIisWebSite.GetRegisteredRuntime(scriptMaps))
				{
					return true;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendMappedEventTag(0u, ULSEvent.eventWSS_CannotFindAspClrVersion, string.Format(CultureInfo.InvariantCulture, "Could not determine if application pool {0} uses an incompatible version of ASP. Ensure all sites associated with this application pool are using the same version. Additional information is below.\n\n{1}", new object[2] { appPool, ex.Message }));
		}
		return false;
	}

	internal static void EnableLoadUserProfile(string appPoolName)
	{
		SPIisServerManager.CommitChanges(delegate(ServerManager manager)
		{
			ApplicationPool applicationPool = manager.ApplicationPools[appPoolName];
			if (applicationPool != null)
			{
				if (!applicationPool.ProcessModel.LoadUserProfile)
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Setting the application pool {0} to load user profile.", appPoolName);
					applicationPool.ProcessModel.LoadUserProfile = true;
					return true;
				}
				ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "The application pool {0} is already configured to load user profile.", appPoolName);
			}
			else
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "The application pool {0} could not be found. Cannot ensure the setting to load the user profile.", appPoolName);
			}
			return false;
		});
	}
}
