using System;
using System.Configuration;
using System.DirectoryServices;
using System.Web.Configuration;

namespace Microsoft.Office.Server.Metabase;

internal sealed class VirtualDirectory : MetabaseObject
{
	private const string PathPropertyName = "Path";

	public bool IsApplication => 0 == string.Compare(base.Properties["AppRoot"].Value as string, GetApplicationPath(), StringComparison.OrdinalIgnoreCase);

	public VirtualDirectoryCollection VirtualDirectories => new VirtualDirectoryCollection(MetabasePath);

	public AccessFlags AccessFlags
	{
		get
		{
			return (AccessFlags)base.Properties["AccessFlags"].Value;
		}
		set
		{
			base.Properties["AccessFlags"].Value = value;
		}
	}

	public string ApplicationName
	{
		get
		{
			return base.Properties["AppFriendlyName"].Value as string;
		}
		set
		{
			base.Properties["AppFriendlyName"].Value = value;
		}
	}

	public string ApplicationPoolName
	{
		get
		{
			return base.Properties["AppPoolId"].Value as string;
		}
		set
		{
			base.Properties["AppPoolId"].Value = value;
		}
	}

	public bool IsApplicationPoolInherited => IsPropertyInherited("AppPoolId");

	public bool IsContentIndexed
	{
		get
		{
			return (bool)base.Properties["ContentIndexed"].Value;
		}
		set
		{
			base.Properties["ContentIndexed"].Value = value;
		}
	}

	public string Path
	{
		get
		{
			return base.Properties["Path"].Value as string;
		}
		set
		{
			base.Properties["Path"].Value = value;
		}
	}

	public string[] ScriptMaps
	{
		get
		{
			string[] array = null;
			PropertyValueCollection propertyValueCollection = base.Properties["ScriptMaps"];
			if (propertyValueCollection != null)
			{
				array = new string[propertyValueCollection.Count];
				propertyValueCollection.CopyTo(array, 0);
			}
			return array;
		}
		set
		{
			PropertyValueCollection propertyValueCollection = base.Properties["ScriptMaps"];
			if (propertyValueCollection == null)
			{
				throw new InvalidOperationException();
			}
			propertyValueCollection.Clear();
			if (value != null)
			{
				propertyValueCollection.AddRange(value);
			}
		}
	}

	public void CreateApplication(string displayName)
	{
		CreateApplication(displayName, null);
	}

	public void CreateApplication(string displayName, ApplicationPool applicationPool)
	{
		base.Properties["AppRoot"].Value = GetApplicationPath();
		base.Properties["AppIsolated"].Value = 2;
		ApplicationName = displayName;
		if (applicationPool != null)
		{
			ApplicationPoolName = applicationPool.Name;
		}
		else
		{
			ApplicationPoolName = null;
		}
	}

	public void RemoveApplication()
	{
		base.Properties["AppRoot"].Value = null;
		base.Properties["AppIsolated"].Value = null;
		ApplicationName = null;
		ApplicationPoolName = null;
	}

	private string GetApplicationPath()
	{
		return "/LM" + MetabasePath.GetRelativePath();
	}

	public Configuration OpenWebConfiguration()
	{
		return OpenWebConfiguration(null);
	}

	public Configuration OpenWebConfiguration(string locationSubPath)
	{
		if (!MetabasePath.IsLocalhost)
		{
			throw new NotSupportedException();
		}
		string relativePath = MetabasePath.GetRelativePath();
		string[] array = relativePath.Split(new char[1] { '/' }, 4, StringSplitOptions.RemoveEmptyEntries);
		if (3 > array.Length)
		{
			throw new InvalidOperationException();
		}
		string site = array[1];
		string text = "/";
		if (3 < array.Length)
		{
			text += array[3];
		}
		return WebConfigurationManager.OpenWebConfiguration(text, site, locationSubPath);
	}
}
