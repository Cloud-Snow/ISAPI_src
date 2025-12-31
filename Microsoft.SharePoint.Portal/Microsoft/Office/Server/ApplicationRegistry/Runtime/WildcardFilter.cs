using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents a filter that limits the instances returned to those where field like value, where value may contain the asterisk (*) wildcard character.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class WildcardFilter : ComparisonFilter
{
	private string systemWildcard;

	private string systemWildcardEscapeFormat;

	private string systemIndependentValue;

	/// <summary>Gets or sets the back-end system-independent value of this Wildcard filter.</summary>
	/// <returns>The system-independent value for this Wildcard filter.</returns>
	public string SystemIndependentValue
	{
		get
		{
			if (systemIndependentValue == null)
			{
				systemIndependentValue = (string)Value;
			}
			return systemIndependentValue;
		}
		set
		{
			systemIndependentValue = value;
			Value = FixupWildcardedString(value);
		}
	}

	/// <summary>Gets or sets the back-end system-dependent value of this Wildcard filter.</summary>
	/// <returns>The system-dependent value for this Wildcard filter.</returns>
	public override object Value
	{
		get
		{
			TypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			object obj = base[typeDescriptor.Id];
			string text = obj as string;
			if (text != null || obj == null)
			{
				return text;
			}
			throw new InvalidMetadataObjectException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_WildcardFilter_cs1), base.FilterDescriptor, "FilterType");
		}
		set
		{
			if (!(value is string))
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_WildcardFilter_NonStringValue), "value");
			}
			TypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			Type dotNetType = typeDescriptor.GetParameter().TypeReflector.GetDotNetType(typeDescriptor);
			if (dotNetType.Equals(typeof(string)))
			{
				base[typeDescriptor.Id] = value;
				return;
			}
			throw new InvalidMetadataObjectException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_WildcardFilter_cs2), base.FilterDescriptor, "FilterType");
		}
	}

	/// <summary>Creates a Wildcard filter.</summary>
	/// <param name="fd">A FilterDescriptor object.</param>
	/// <param name="mi">A MethodInstance object.</param>
	public WildcardFilter(FilterDescriptor fd, MethodInstance mi)
		: base(fd, mi)
	{
		if (base.FilterValueCount != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_WildcardFilter_cs0), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValueCount
			}), base.FilterDescriptor, "TypeDescriptors");
		}
		if (fd == null)
		{
			throw new ArgumentNullException("fd");
		}
		if (mi == null)
		{
			throw new ArgumentNullException("mi");
		}
		systemWildcard = fd.GetSystemWildcardCharacter();
		systemWildcardEscapeFormat = fd.GetSystemWildcardCharacterEscapeFormat();
	}

	/// <summary>Adds the escape characters that are used for this Wildcard filter to the specified string.</summary>
	/// <returns>A string with escape characters added.</returns>
	/// <param name="str">A string.</param>
	public static string Escape(string str)
	{
		if (str == null)
		{
			throw new ArgumentNullException("str");
		}
		checked
		{
			StringBuilder stringBuilder = new StringBuilder(str.Length + unchecked(str.Length / 32));
			foreach (char c in str)
			{
				if (c == '\\' || c == '*')
				{
					stringBuilder.Append('\\');
				}
				stringBuilder.Append(c);
			}
			return stringBuilder.ToString();
		}
	}

	private string FixupWildcardedString(string clientString)
	{
		StringBuilder stringBuilder = new StringBuilder(clientString.Length);
		checked
		{
			for (int i = 0; i < clientString.Length; i++)
			{
				if (clientString[i] == '\\')
				{
					if (i + 1 >= clientString.Length)
					{
						throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_WildcardFilter_InvalidTermination), new object[1] { base.Name }), "clientString");
					}
					if (clientString[i + 1] == '\\')
					{
						stringBuilder.Append('\\');
						i++;
						continue;
					}
					if (clientString[i + 1] != '*')
					{
						throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_WildcardFilter_InvalidSyntax), new object[1] { base.Name }), "clientString");
					}
					if (systemWildcard.Equals("*"))
					{
						stringBuilder.Append(string.Format(CultureInfo.CurrentCulture, systemWildcardEscapeFormat, new object[1] { systemWildcard }));
					}
					else
					{
						stringBuilder.Append('*');
					}
					i++;
				}
				else if (!systemWildcard.Equals("*") && i + systemWildcard.Length - 1 < clientString.Length && clientString.Substring(i, systemWildcard.Length).Equals(systemWildcard))
				{
					stringBuilder.Append(string.Format(CultureInfo.CurrentCulture, systemWildcardEscapeFormat, new object[1] { systemWildcard }));
					i += systemWildcard.Length - 1;
				}
				else if (clientString[i] == '*')
				{
					stringBuilder.Append(systemWildcard);
				}
				else
				{
					stringBuilder.Append(clientString[i]);
				}
			}
			return stringBuilder.ToString();
		}
	}
}
