using System.Globalization;
using System.Reflection;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WorkflowActions;

internal sealed class SR
{
	private static SR m_loader = null;

	private SPResourceManager m_resources;

	public SPResourceManager Resources
	{
		get
		{
			if (m_resources == null)
			{
				AssemblyName name = Assembly.GetExecutingAssembly().GetName();
				AssemblyName assemblyName = new AssemblyName();
				assemblyName.Name = "Microsoft.SharePoint.WorkflowActions.intl";
				assemblyName.Version = name.Version;
				assemblyName.SetPublicKey(name.GetPublicKey());
				assemblyName.CultureInfo = CultureInfo.InvariantCulture;
				Assembly assembly = Assembly.Load(assemblyName);
				m_resources = new SPResourceManager(assemblyName.Name, assembly);
			}
			return m_resources;
		}
	}

	private static CultureInfo Culture => null;

	internal SR()
	{
	}

	private static SR GetLoader()
	{
		if (m_loader == null)
		{
			m_loader = new SR();
		}
		return m_loader;
	}

	internal static string GetString(string name, params object[] args)
	{
		return GetString(Culture, name, args);
	}

	internal static string GetString(CultureInfo culture, string name, params object[] args)
	{
		SR loader = GetLoader();
		if (loader == null)
		{
			return null;
		}
		string text = loader.Resources.GetString(name, culture);
		if (args != null && args.Length > 0)
		{
			return string.Format(CultureInfo.CurrentCulture, text, args);
		}
		return text;
	}

	internal static string GetString(string name)
	{
		return GetString(Culture, name);
	}

	internal static string GetString(CultureInfo culture, string name)
	{
		return GetLoader()?.Resources.GetString(name, culture);
	}
}
