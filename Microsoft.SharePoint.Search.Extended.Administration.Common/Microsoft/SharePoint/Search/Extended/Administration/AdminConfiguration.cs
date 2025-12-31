using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AdminConfiguration
{
	private const string CONFIG_FILE_NAME = "Admin.config";

	public static string ConfigFileName { get; set; }

	public static bool RevertToSelf { get; set; }

	public Configuration Configuration { get; private set; }

	static AdminConfiguration()
	{
		ConfigFileName = "Admin.config";
		RevertToSelf = true;
	}

	public AdminConfiguration()
		: this(LoadConfiguration(ResolveConfigurationFile()))
	{
	}

	public AdminConfiguration(string configurationFile)
		: this(LoadConfiguration(configurationFile))
	{
		ConfigFileName = configurationFile;
	}

	public AdminConfiguration(Configuration configuration)
	{
		Configuration = configuration;
	}

	internal static Configuration LoadConfiguration(string configFile)
	{
		ExeConfigurationFileMap exeConfigurationFileMap = new ExeConfigurationFileMap();
		exeConfigurationFileMap.ExeConfigFilename = configFile;
		ExeConfigurationFileMap fileMap = exeConfigurationFileMap;
		return ConfigurationManager.OpenMappedExeConfiguration(fileMap, ConfigurationUserLevel.None);
	}

	private static string ResolveConfigurationFile()
	{
		IList<string> list = new List<string>();
		string environmentVariable = Environment.GetEnvironmentVariable("FASTSEARCH");
		if (environmentVariable != null)
		{
			list.Add(Path.Combine(environmentVariable, "etc"));
		}
		list.Add(Path.GetDirectoryName(typeof(AdminConfiguration).Assembly.Location));
		foreach (string item in list)
		{
			string configFile = GetConfigFile(item);
			if (configFile != null)
			{
				return configFile;
			}
		}
		return null;
	}

	private static string GetConfigFile(string dir)
	{
		string text = Path.Combine(dir, ConfigFileName);
		if (!File.Exists(text))
		{
			return null;
		}
		return text;
	}
}
