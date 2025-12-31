using System;

namespace Microsoft.SharePoint;

internal static class SPRequestSecurityTokenPropertiesConstants
{
	private static string[] s_PropertiesNames = new string[3] { "CanStoreTokenReference", "IsOAuthRequest", "FormsAuthenticationOptions" };

	internal static string[] PropertiesNames => s_PropertiesNames;

	public static string CanStoreTokenReference => PropertiesNames[0];

	public static string IsOAuthRequest => PropertiesNames[1];

	public static string FormsAuthenticationOptions => PropertiesNames[2];

	public static bool IsValidPropertyName(string propertyName)
	{
		if (propertyName == null)
		{
			throw new ArgumentNullException("propertyName");
		}
		if (string.IsNullOrWhiteSpace("propertyName"))
		{
			throw new ArgumentException(null, "propertyName");
		}
		return -1 != Array.IndexOf(PropertiesNames, propertyName);
	}
}
