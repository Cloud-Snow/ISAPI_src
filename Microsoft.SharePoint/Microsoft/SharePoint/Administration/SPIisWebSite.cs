using System;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.DirectoryServices;
using System.Globalization;
using System.Security.Permissions;
using System.Web.Hosting;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an Internet Information Services (IIS) Web site.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[Upgradable]
public sealed class SPIisWebSite : SPMetabaseObject
{
	/// <summary>Indicates the state of the server that runs Internet Information Services (IIS). </summary>
	public enum SPIisServerState
	{
		/// <summary>Specifies that the server is starting. Value = 1.</summary>
		Starting = 1,
		/// <summary>Specifies that the server is started. Value = 2.</summary>
		Started,
		/// <summary>Specifies that the server is stopping. Value = 3. </summary>
		Stopping,
		/// <summary>Specifies that the server is stopped. Value = 4.</summary>
		Stopped,
		/// <summary>Specifies that the server is pausing. Value = 5.</summary>
		Pausing,
		/// <summary>Specifies that the server is paused. Value = 6.</summary>
		Paused,
		/// <summary>Specifies that the server is continuing. Value = 7.</summary>
		Continuing
	}

	internal static char[] s_IllegalServerCommentCharacters = new char[15]
	{
		';', '?', ':', '@', '&', '=', '+', '$', ',', '\\',
		'|', '"', '<', '>', '/'
	};

	private string m_Name;

	private static readonly string MB_SiteRoot = "Root";

	internal static readonly string ASPNETRegistrationTool = "aspnet_regiis.exe";

	private SPUpgradeContext m_UpgradeContext;

	private static int? s_currentInstanceId = null;

	internal static readonly string ASPNET_ISAPI_DLL = "aspnet_isapi.dll";

	internal SPIisVirtualDirectory RootVirtualDirectory => new SPIisVirtualDirectory(this, MB_SiteRoot);

	protected override string SchemaClassName => SPConstants.IisWebSiteSchemaClassName;

	internal string AnonymousUserName => (string)base.CurrentDirectoryEntry.Properties["AnonymousUserName"].Value;

	/// <summary>Gets or sets the display name of the Internet Information Services (IIS) Web site. </summary>
	/// <returns>A string that contains the display name of the IIS Web site. </returns>
	public string ServerComment
	{
		get
		{
			if (m_Name == null)
			{
				m_Name = (string)base.CurrentDirectoryEntry.Properties["ServerComment"].Value;
			}
			return m_Name;
		}
		set
		{
			SPUtilityInternal.ValidateString(value, s_IllegalServerCommentCharacters);
			base.CurrentDirectoryEntry.Properties["ServerComment"].Value = value;
		}
	}

	/// <summary>Gets or sets a value that determines whether Internet Information Services (IIS) overwrites error messages in Windows SharePoint Services.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.HttpErrorsExistingResponseOptions" /> value that specifies whether IIS overwrites Windows SharePoint Services error messages.</returns>
	public HttpErrorsExistingResponseOptions HttpErrorsExistingResponse
	{
		get
		{
			return (HttpErrorsExistingResponseOptions)base.CurrentDirectoryEntry.Properties["httpErrorsExistingResponse"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["httpErrorsExistingResponse"].Value = value;
		}
	}

	/// <summary>Gets the instance ID of the Internet Information Services (IIS) Web site. </summary>
	/// <returns>A 32-bit integer that indicates the instance ID of the IIS Web site. </returns>
	public int InstanceId => int.Parse(base.RelativePath, NumberFormatInfo.InvariantInfo);

	/// <summary>Gets or sets a list of server bindings that are served by the Internet Information Services Web site. </summary>
	/// <returns>A string array that contains the list of server bindings. </returns>
	public string[] ServerBindings
	{
		get
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			PropertyValueCollection propertyValueCollection = currentDirectoryEntry.Properties["ServerBindings"];
			string[] array = new string[propertyValueCollection.Count];
			propertyValueCollection.CopyTo(array, 0);
			return array;
		}
		set
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			PropertyValueCollection propertyValueCollection = currentDirectoryEntry.Properties["ServerBindings"];
			propertyValueCollection.Clear();
			foreach (string value2 in value)
			{
				propertyValueCollection.Add(value2);
			}
		}
	}

	internal string[] SecureBindings
	{
		get
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			PropertyValueCollection propertyValueCollection = currentDirectoryEntry.Properties["SecureBindings"];
			string[] array = new string[propertyValueCollection.Count];
			propertyValueCollection.CopyTo(array, 0);
			return array;
		}
		set
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			PropertyValueCollection propertyValueCollection = currentDirectoryEntry.Properties["SecureBindings"];
			propertyValueCollection.Clear();
			foreach (string value2 in value)
			{
				propertyValueCollection.Add(value2);
			}
		}
	}

	/// <summary>Gets a value that describes the server state.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPIisWebSite.SPIisServerState" /> value that describes the server state. </returns>
	public SPIisServerState ServerState => (SPIisServerState)base.CurrentDirectoryEntry.Properties["ServerState"].Value;

	internal SPUpgradeContext UpgradeContext
	{
		get
		{
			if (m_UpgradeContext == null)
			{
				m_UpgradeContext = new SPUpgradeContext();
			}
			return m_UpgradeContext;
		}
	}

	internal static int CurrentInstanceId
	{
		get
		{
			if (!s_currentInstanceId.HasValue)
			{
				string applicationID = HostingEnvironment.ApplicationID;
				if (applicationID != null && applicationID.StartsWith("/LM/W3SVC/", StringComparison.Ordinal))
				{
					int num = applicationID.IndexOf('/', 10) - 10;
					if (num > 0)
					{
						applicationID = applicationID.Substring(10, num);
						s_currentInstanceId = int.Parse(applicationID, NumberFormatInfo.InvariantInfo);
					}
				}
				if (!s_currentInstanceId.HasValue)
				{
					object obj = SPThreadContext.Items["INSTANCE_ID"];
					if (obj != null)
					{
						s_currentInstanceId = (int)obj;
					}
					else
					{
						ULS.SendTraceTag(1634154292u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "The IIS instance id could not be determined.");
						s_currentInstanceId = -1;
					}
				}
			}
			return s_currentInstanceId.Value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPIisWebSite" /> class.</summary>
	/// <param name="instanceId">A 32-bit integer that specifies the instance ID of an Internet Information Services Web site. </param>
	public SPIisWebSite(int instanceId)
		: base(new SPIisService(), instanceId.ToString(NumberFormatInfo.InvariantInfo))
	{
		if (instanceId == 0)
		{
			throw new ArgumentException(SPResource.GetString("InvalidIisInstanceId", instanceId));
		}
	}

	internal SPIisVirtualDirectory OpenSubDirectory(string path)
	{
		return new SPIisVirtualDirectory(RootVirtualDirectory, path);
	}

	/// <summary>Creates an Internet Information Services Web site.</summary>
	public override void Provision()
	{
		base.Provision();
		using SPIisVirtualDirectory sPIisVirtualDirectory = new SPIisVirtualDirectory(this, MB_SiteRoot);
		sPIisVirtualDirectory.Provision();
		sPIisVirtualDirectory.StaticCompressionEnabled = true;
		sPIisVirtualDirectory.DynamicCompressionEnabled = true;
	}

	internal static bool Restart(int instanceId)
	{
		using SPIisWebSite sPIisWebSite = new SPIisWebSite(instanceId);
		return sPIisWebSite.Restart();
	}

	internal bool Restart()
	{
		InvokeMethod("stop");
		return InvokeMethod("start");
	}

	internal bool Stop()
	{
		return InvokeMethod("stop");
	}

	internal bool Start()
	{
		return InvokeMethod("start");
	}

	internal static bool Lookup(Uri uri, out int instanceId)
	{
		return Lookup(uri, requireHighMatchLevel: false, out instanceId);
	}

	internal static bool Lookup(Uri uri, bool requireHighMatchLevel, out int instanceId)
	{
		instanceId = -1;
		MatchLevel matchLevel = MatchLevel.None;
		bool flag = false;
		bool flag2 = false;
		bool flag3 = SPUtilityInternal.StsCompareStrings(uri.Scheme, Uri.UriSchemeHttps);
		using (DirectoryEntry directoryEntry = new DirectoryEntry(SPMetabaseObject.s_W3SVC))
		{
			foreach (DirectoryEntry child in directoryEntry.Children)
			{
				if (child.SchemaClassName != SPConstants.IisWebSiteSchemaClassName)
				{
					continue;
				}
				PropertyValueCollection propertyValueCollection = child.Properties[flag3 ? "SecureBindings" : "ServerBindings"];
				foreach (string item in propertyValueCollection)
				{
					string[] array = item.Split(':');
					if (int.Parse(array[1], NumberFormatInfo.InvariantInfo) != uri.Port)
					{
						continue;
					}
					MatchLevel matchLevel2 = MatchLevel.Port;
					int num = int.Parse(child.Name, NumberFormatInfo.InvariantInfo);
					if (!flag3 && SPUtilityInternal.StsCompareStrings(uri.Host, array[2]))
					{
						instanceId = num;
					}
					if (SPUtilityInternal.StsCompareStrings(uri.Host, array[0]))
					{
						matchLevel2 = MatchLevel.Ip;
					}
					if ((matchLevel2 == matchLevel && flag) || matchLevel2 > matchLevel)
					{
						using (SPIisWebSite sPIisWebSite = new SPIisWebSite(num))
						{
							flag = sPIisWebSite.ServerState != SPIisServerState.Started;
						}
						matchLevel = matchLevel2;
						instanceId = num;
						flag2 = true;
					}
				}
			}
		}
		if (flag2 && matchLevel == MatchLevel.Port && requireHighMatchLevel)
		{
			flag2 = false;
		}
		return flag2;
	}

	internal static bool LookupByServerComment(string serverComment, out int instanceId)
	{
		instanceId = -1;
		using (DirectoryEntry directoryEntry = new DirectoryEntry(SPMetabaseObject.s_W3SVC))
		{
			foreach (DirectoryEntry child in directoryEntry.Children)
			{
				using (child)
				{
					if (instanceId == -1 && !(child.SchemaClassName != SPConstants.IisWebSiteSchemaClassName))
					{
						string str = (string)child.Properties["ServerComment"].Value;
						if (SPUtilityInternal.StsCompareStrings(str, serverComment))
						{
							instanceId = int.Parse(child.Name, NumberFormatInfo.InvariantInfo);
						}
					}
				}
			}
		}
		return instanceId != -1;
	}

	internal static int GetUnusedInstanceId(int preferredInstanceId)
	{
		Random random = new Random();
		int num = 0;
		int num2 = preferredInstanceId;
		if (num2 < 1)
		{
			num2 = random.Next(1, int.MaxValue);
		}
		while (++num < 25)
		{
			if (!DirectoryEntry.Exists(SPMetabaseObject.s_W3SVC + "/" + num2))
			{
				return num2;
			}
			num2 = random.Next(1, int.MaxValue);
		}
		throw new InvalidOperationException(SPResource.GetString("CannotFindUnusedInstanceId"));
	}

	internal static Version GetRegisteredRuntime(object[] scriptMaps)
	{
		Version result = null;
		try
		{
			for (int i = 0; i < scriptMaps.Length; i++)
			{
				string text = (string)scriptMaps[i];
				string[] array = text.Split(',');
				if (array.Length < 2)
				{
					continue;
				}
				string text2 = array[0].Trim().ToLower(CultureInfo.InvariantCulture);
				if (text2.EndsWith(".aspx"))
				{
					string text3 = array[1].Trim();
					if (text3.ToLower(CultureInfo.InvariantCulture).EndsWith(ASPNET_ISAPI_DLL))
					{
						FileVersionInfo versionInfo = FileVersionInfo.GetVersionInfo(text3);
						string productVersion = versionInfo.ProductVersion;
						result = new Version(productVersion);
					}
					break;
				}
			}
		}
		catch
		{
			result = null;
		}
		return result;
	}

	internal Collection<Uri> GetUrisFromBindings()
	{
		Collection<Uri> collection = new Collection<Uri>();
		string[] serverBindings = ServerBindings;
		foreach (string binding in serverBindings)
		{
			collection.Add(GetUriFromBinding(binding, secure: false));
		}
		string[] secureBindings = SecureBindings;
		foreach (string binding2 in secureBindings)
		{
			collection.Add(GetUriFromBinding(binding2, secure: true));
		}
		return collection;
	}

	internal Uri GetUriFromBinding(string binding, bool secure)
	{
		string[] array = binding.Split(":".ToCharArray());
		int num = int.Parse(array[1], NumberFormatInfo.InvariantInfo);
		string text = ((!string.IsNullOrEmpty(array[2])) ? array[2] : (string.IsNullOrEmpty(array[0]) ? Environment.MachineName : array[0]));
		if (Uri.CheckHostName(text) == UriHostNameType.Unknown)
		{
			text = Environment.MachineName;
		}
		return new Uri(string.Format(CultureInfo.InvariantCulture, "{0}://{1}:{2}", new object[3]
		{
			secure ? Uri.UriSchemeHttps : Uri.UriSchemeHttp,
			text,
			num
		}));
	}
}
