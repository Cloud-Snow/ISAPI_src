using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class WildcardFilter : ComparisonFilter
{
	private string systemWildcard;

	private string systemWildcardEscapeFormat;

	private string systemIndependentValue;

	public string SystemIndependentValue
	{
		get
		{
			if (systemIndependentValue == null)
			{
				systemIndependentValue = ReverseFixupWildcardedString((string)Value);
			}
			return systemIndependentValue;
		}
		set
		{
			systemIndependentValue = value;
			string value2 = ((value == null) ? null : FixupWildcardedString(value));
			Value = value2;
		}
	}

	public override object Value
	{
		get
		{
			ITypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			object obj = base[typeDescriptor];
			string text = obj as string;
			if (text != null || obj == null)
			{
				return text;
			}
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WildcardFilter_cs1"), base.FilterDescriptor, "FilterType", ExceptionHelper.Instance);
		}
		set
		{
			if (value != null && !(value is string))
			{
				throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_WildcardFilter_NonStringValue"), "value");
			}
			ITypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			Type dotNetType = typeDescriptor.GetParameter().TypeReflector.GetDotNetType(typeDescriptor);
			if (dotNetType.Equals(typeof(string)))
			{
				base[typeDescriptor] = value;
				return;
			}
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WildcardFilter_cs2"), base.FilterDescriptor, "FilterType", ExceptionHelper.Instance);
		}
	}

	public WildcardFilter(IFilterDescriptor fd, IMethodInstance mi)
		: base(fd, mi)
	{
		if (base.FilterValuesTDCount != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WildcardFilter_cs0"), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValuesTDCount
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		if (fd == null)
		{
			throw new ArgumentNullException("fd");
		}
		if (mi == null)
		{
			throw new ArgumentNullException("mi");
		}
		IFilterDescriptorInternal filterDescriptorInternal = fd as IFilterDescriptorInternal;
		systemWildcard = filterDescriptorInternal.GetSystemWildcardCharacter();
		systemWildcardEscapeFormat = filterDescriptorInternal.GetSystemWildcardCharacterEscapeFormat();
	}

	public static string Escape(string str)
	{
		if (str == null)
		{
			throw new ArgumentNullException("str");
		}
		StringBuilder stringBuilder = new StringBuilder(str.Length + str.Length / 32);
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

	private string FixupWildcardedString(string clientString)
	{
		return Util.FixupWildcardedString(clientString, systemWildcard, systemWildcardEscapeFormat);
	}

	private string ReverseFixupWildcardedString(string clientString)
	{
		return Util.ReverseFixupWildcardedString(clientString, systemWildcard, systemWildcardEscapeFormat);
	}
}
