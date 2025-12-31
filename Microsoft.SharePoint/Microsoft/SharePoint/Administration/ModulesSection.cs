using System.Collections.Generic;
using Microsoft.Web.Administration;

namespace Microsoft.SharePoint.Administration;

internal class ModulesSection : ConfigurationSection
{
	public bool RunAllManagedModulesForAllRequests
	{
		get
		{
			return (bool)base["runAllManagedModulesForAllRequests"];
		}
		set
		{
			base["runAllManagedModulesForAllRequests"] = value;
		}
	}

	public static ModulesSection GetSection(Configuration configuration)
	{
		return configuration.GetSection("system.webServer/modules", typeof(ModulesSection)) as ModulesSection;
	}

	public void RemoveModule(string moduleName)
	{
		ConfigurationElementCollection collection = GetCollection();
		ConfigurationElement configurationElement = SPApplicationHostConfiguration.FindElement(collection, "add", new Dictionary<string, string> { { "name", moduleName } });
		if (configurationElement != null)
		{
			collection.Remove(configurationElement);
		}
	}
}
