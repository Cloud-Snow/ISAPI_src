using System;
using System.DirectoryServices;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPIisVirtualDirectory : SPMetabaseObject
{
	[Flags]
	public enum AuthorizationFlags
	{
		Anonymous = 1,
		Basic = 2,
		NTLM = 4,
		MD5 = 0x10,
		Passport = 0x40
	}

	internal const string AuthenticationProviders_Kerberos = "Negotiate";

	internal const string AuthenticationProviders_Integrated = "NTLM";

	public bool IsApplication
	{
		get
		{
			string value = (string)base.CurrentDirectoryEntry.Properties["AppRoot"].Value;
			return !string.IsNullOrEmpty(value);
		}
		set
		{
			if (value)
			{
				base.CurrentDirectoryEntry.Properties["AppFriendlyName"].Value = base.RelativePath;
				base.CurrentDirectoryEntry.Properties["AppIsolated"].Value = 2;
				string metabasePath = base.MetabasePath;
				metabasePath = "/LM/W3SVC" + metabasePath.Substring(SPMetabaseObject.s_W3SVC.Length);
				base.CurrentDirectoryEntry.Properties["AppRoot"].Value = metabasePath;
			}
			else
			{
				base.CurrentDirectoryEntry.Properties["AppFriendlyName"].Clear();
				base.CurrentDirectoryEntry.Properties["AppIsolated"].Clear();
				base.CurrentDirectoryEntry.Properties["AppRoot"].Clear();
				base.CurrentDirectoryEntry.Properties["AppPoolId"].Value = null;
			}
		}
	}

	internal string AuthenticationProviders
	{
		get
		{
			return (string)base.CurrentDirectoryEntry.Properties["NTAuthenticationProviders"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["NTAuthenticationProviders"].Value = value;
		}
	}

	internal bool UsesKerberos
	{
		get
		{
			string authenticationProviders = AuthenticationProviders;
			if (string.IsNullOrEmpty(authenticationProviders))
			{
				return true;
			}
			return authenticationProviders.IndexOf("Negotiate", StringComparison.InvariantCultureIgnoreCase) >= 0;
		}
	}

	public AccessFlags AccessFlags
	{
		get
		{
			return (AccessFlags)base.CurrentDirectoryEntry.Properties["AccessFlags"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["AccessFlags"].Value = value;
		}
	}

	public bool StaticCompressionEnabled
	{
		get
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			return (string)currentDirectoryEntry.Properties["DoStaticCompression"].Value == "true";
		}
		set
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			currentDirectoryEntry.Properties["DoStaticCompression"].Value = (value ? "true" : "false");
			Update();
		}
	}

	public bool DynamicCompressionEnabled
	{
		get
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			return (string)currentDirectoryEntry.Properties["DoDynamicCompression"].Value == "true";
		}
		set
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			currentDirectoryEntry.Properties["DoDynamicCompression"].Value = (value ? "true" : "false");
			Update();
		}
	}

	public new DirectoryInfo Path
	{
		get
		{
			string text = (string)base.CurrentDirectoryEntry.Properties["Path"].Value;
			if (text == null || text == string.Empty)
			{
				return null;
			}
			return new DirectoryInfo(text);
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["Path"].Value = value.ToString();
		}
	}

	public bool IsContentIndexed
	{
		get
		{
			return (bool)base.CurrentDirectoryEntry.Properties["ContentIndexed"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["ContentIndexed"].Value = value;
		}
	}

	public string ApplicationPoolId
	{
		get
		{
			return (string)base.CurrentDirectoryEntry.Properties["AppPoolId"].Value;
		}
		set
		{
			if (!IsApplication)
			{
				throw new InvalidOperationException(SPResource.GetString("MakeDirIisApp"));
			}
			base.CurrentDirectoryEntry.Properties["AppPoolId"].Value = value;
		}
	}

	public TimeSpan Expires
	{
		get
		{
			string text = (string)base.CurrentDirectoryEntry.Properties["HttpExpires"].Value;
			text = text.Substring(text.IndexOf(',') + 1);
			return new TimeSpan(0, 0, int.Parse(text));
		}
		set
		{
			string value2 = $"D,{value.TotalSeconds}";
			base.CurrentDirectoryEntry.Properties["HttpExpires"].Value = value2;
		}
	}

	public string[] CustomHeaders
	{
		get
		{
			PropertyValueCollection propertyValueCollection = base.CurrentDirectoryEntry.Properties["HttpCustomHeaders"];
			string[] array = new string[propertyValueCollection.Count];
			propertyValueCollection.CopyTo(array, 0);
			return array;
		}
		set
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			PropertyValueCollection propertyValueCollection = currentDirectoryEntry.Properties["HttpCustomHeaders"];
			propertyValueCollection.Clear();
			foreach (string value2 in value)
			{
				propertyValueCollection.Add(value2);
			}
		}
	}

	public string[] ScriptMaps
	{
		get
		{
			PropertyValueCollection propertyValueCollection = base.CurrentDirectoryEntry.Properties["ScriptMaps"];
			string[] array = new string[propertyValueCollection.Count];
			propertyValueCollection.CopyTo(array, 0);
			return array;
		}
		set
		{
			DirectoryEntry currentDirectoryEntry = base.CurrentDirectoryEntry;
			PropertyValueCollection propertyValueCollection = currentDirectoryEntry.Properties["ScriptMaps"];
			propertyValueCollection.Clear();
			foreach (string value2 in value)
			{
				propertyValueCollection.Add(value2);
			}
		}
	}

	public AuthorizationFlags AuthorizationProtocols
	{
		get
		{
			return (AuthorizationFlags)base.CurrentDirectoryEntry.Properties["AuthFlags"].Value;
		}
		set
		{
			base.CurrentDirectoryEntry.Properties["AuthFlags"].Value = value;
		}
	}

	protected override string SchemaClassName => SPConstants.IisVirtualDirectorySchemaClassName;

	internal DirectoryEntries Children => base.CurrentDirectoryEntry.Children;

	public SPIisVirtualDirectory(SPMetabaseObject parent, string path)
		: base(parent, path)
	{
		base.ParentIsDisposable = false;
	}
}
