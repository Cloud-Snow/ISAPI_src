using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint;

internal sealed class SPRequestSecurityTokenProperties
{
	private static class SPConverters
	{
		public static bool? ObjectToBool(object obj)
		{
			if (obj != null && bool.TryParse(obj.ToString(), out var result))
			{
				return result;
			}
			return null;
		}

		public static int? ObjectToInt(object obj)
		{
			if (obj != null && int.TryParse(obj.ToString(), out var result))
			{
				return result;
			}
			return null;
		}
	}

	private Dictionary<string, object> Properties { get; set; }

	public bool? CanStoreTokenReference
	{
		get
		{
			return GetValueOrDefault(SPRequestSecurityTokenPropertiesConstants.CanStoreTokenReference, SPConverters.ObjectToBool);
		}
		set
		{
			Properties[SPRequestSecurityTokenPropertiesConstants.CanStoreTokenReference] = value;
		}
	}

	public bool? IsOAuthRequest
	{
		get
		{
			return GetValueOrDefault(SPRequestSecurityTokenPropertiesConstants.IsOAuthRequest, SPConverters.ObjectToBool);
		}
		set
		{
			Properties[SPRequestSecurityTokenPropertiesConstants.IsOAuthRequest] = value;
		}
	}

	public int? FormsAuthenticationOptions
	{
		get
		{
			return GetValueOrDefault(SPRequestSecurityTokenPropertiesConstants.FormsAuthenticationOptions, SPConverters.ObjectToInt);
		}
		set
		{
			Properties[SPRequestSecurityTokenPropertiesConstants.FormsAuthenticationOptions] = value;
		}
	}

	public SPRequestSecurityTokenProperties()
	{
		Properties = new Dictionary<string, object>();
	}

	public SPRequestSecurityTokenProperties(Dictionary<string, object> properties)
	{
		Properties = properties;
	}

	public SPRequestSecurityTokenProperties(Dictionary<string, string> properties)
	{
		Properties = new Dictionary<string, object>();
		if (properties == null)
		{
			return;
		}
		foreach (KeyValuePair<string, string> property in properties)
		{
			Properties.Add(property.Key, property.Value);
		}
	}

	public SPRequestSecurityTokenProperties(string key, int value)
	{
		if (string.IsNullOrEmpty(key))
		{
			throw new ArgumentNullException("key");
		}
		Properties = new Dictionary<string, object>();
		Properties.Add(key, value);
	}

	public void CopyTo(Dictionary<string, object> target)
	{
		if (target == null)
		{
			throw new ArgumentNullException("target");
		}
		foreach (KeyValuePair<string, object> property in Properties)
		{
			target[property.Key] = property.Value;
		}
	}

	private T GetValueOrDefault<T>(string key, Func<object, T> converter = null)
	{
		if (key == null)
		{
			throw new ArgumentNullException("key");
		}
		if (string.IsNullOrWhiteSpace(key))
		{
			throw new ArgumentException(null, "key");
		}
		if (Properties.TryGetValue(key, out var value))
		{
			if (converter == null || value is T)
			{
				return (T)value;
			}
			return converter(value);
		}
		return default(T);
	}
}
