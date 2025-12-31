using System.Globalization;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.Search.RefinementUtilities;

internal class TermRefinementConfig
{
	private Microsoft.Office.Server.Search.RefinementUtilities.InheritanceMode inheritanceMode;

	private Microsoft.Office.Server.Search.RefinementUtilities.RefinementConfiguration refinementConfiguration;

	private Term configurationSource;

	internal Microsoft.Office.Server.Search.RefinementUtilities.InheritanceMode InheritanceMode
	{
		get
		{
			return inheritanceMode;
		}
		set
		{
			inheritanceMode = value;
		}
	}

	public Term ConfigurationSource
	{
		get
		{
			return configurationSource;
		}
		set
		{
			configurationSource = value;
		}
	}

	internal Microsoft.Office.Server.Search.RefinementUtilities.RefinerConfiguration[] RefinerConfigurations
	{
		get
		{
			if (refinementConfiguration == null)
			{
				return null;
			}
			return refinementConfiguration.refinerConfigurations;
		}
	}

	public Microsoft.Office.Server.Search.RefinementUtilities.RefinementConfiguration RefinementConfiguration
	{
		get
		{
			return refinementConfiguration;
		}
		set
		{
			refinementConfiguration = value;
		}
	}

	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "InheritanceMode: {0}, RefinerConfigs: {1}", new object[2] { inheritanceMode, refinementConfiguration });
	}
}
