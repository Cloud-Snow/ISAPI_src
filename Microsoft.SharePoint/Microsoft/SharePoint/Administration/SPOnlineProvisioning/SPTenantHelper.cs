using System;
using System.Collections.Generic;
using System.Globalization;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

public static class SPTenantHelper
{
	public static bool MatchesState(string currentState, string targetState)
	{
		return string.Compare(currentState, targetState, StringComparison.OrdinalIgnoreCase) == 0;
	}

	public static bool MatchesBackwardCompatibilityMode(int compatibilityLevel)
	{
		return compatibilityLevel == 14;
	}

	public static bool MatchesNativeCompatibilityMode(int compatibilityLevel)
	{
		return compatibilityLevel == 15;
	}

	public static bool ContainsLicense(ICollection<string> tenantLicenses, string license)
	{
		if (tenantLicenses != null)
		{
			foreach (string tenantLicense in tenantLicenses)
			{
				if (string.Equals(tenantLicense, license, StringComparison.OrdinalIgnoreCase))
				{
					return true;
				}
			}
		}
		return false;
	}

	public static string ParseFirstOUFromADOU(string adOU)
	{
		int num = adOU.IndexOf("OU=");
		if (num < 0)
		{
			return string.Empty;
		}
		string text = adOU.Substring(num + 3);
		if (string.IsNullOrEmpty(text) || text.Length <= 4)
		{
			return string.Empty;
		}
		int num2 = text.IndexOf(",OU=");
		if (num2 < 0)
		{
			return string.Empty;
		}
		return text.Substring(0, num2);
	}

	public static Version ParseVersionFromString(string tenantVersion)
	{
		ParameterValidater.ValidateString("tenantVersion", tenantVersion);
		string[] array = tenantVersion.Split('.');
		int major = 0;
		int minor = 0;
		int build = 0;
		int revision = 0;
		if (array.Length > 0 && !string.IsNullOrEmpty(array[0]))
		{
			major = Convert.ToInt32(array[0], CultureInfo.InvariantCulture);
		}
		if (array.Length > 1 && !string.IsNullOrEmpty(array[1]))
		{
			minor = Convert.ToInt32(array[1], CultureInfo.InvariantCulture);
		}
		if (array.Length > 2 && !string.IsNullOrEmpty(array[2]))
		{
			build = Convert.ToInt32(array[2], CultureInfo.InvariantCulture);
		}
		if (array.Length > 3 && !string.IsNullOrEmpty(array[3]))
		{
			revision = Convert.ToInt32(array[3], CultureInfo.InvariantCulture);
		}
		return new Version(major, minor, build, revision);
	}

	public static bool IsVersion14(string tenantVersion)
	{
		Version version = ParseVersionFromString(tenantVersion);
		if (version != null && version.Major == 14)
		{
			return true;
		}
		return false;
	}
}
