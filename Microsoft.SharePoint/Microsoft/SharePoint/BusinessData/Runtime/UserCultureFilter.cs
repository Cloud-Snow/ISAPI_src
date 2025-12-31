using System;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class UserCultureFilter : SystemFilter
{
	internal enum CultureFormat
	{
		RFC1766,
		TwoLetterISO,
		ThreeLetterISO,
		ThreeLetterWindows,
		LCID
	}

	private ITypeDescriptor userCultureTypeDescriptor;

	private CultureFormat format;

	public UserCultureFilter(IFilterDescriptor fd)
		: base(fd)
	{
		if (base.FilterValuesTDCount != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_UserCultureFilter_cs0"), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValuesTDCount
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		format = CultureFormat.RFC1766;
		INamedPropertyDictionary properties = fd.GetProperties();
		if (properties.TryGetValue("Format", out var value))
		{
			try
			{
				format = (CultureFormat)Enum.Parse(typeof(CultureFormat), value.ToString());
			}
			catch (ArgumentException)
			{
			}
		}
		userCultureTypeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
		Type dotNetType = userCultureTypeDescriptor.GetParameter().TypeReflector.GetDotNetType(userCultureTypeDescriptor);
		if (!dotNetType.Equals((format == CultureFormat.LCID) ? typeof(int) : typeof(string)))
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_UserCultureFilter_cs1"), base.FilterDescriptor, "FilterType", ExceptionHelper.Instance);
		}
	}

	internal override void SetValue()
	{
		object locale = GetLocale(format);
		base[userCultureTypeDescriptor] = locale;
	}

	internal static object GetLocale(CultureFormat format)
	{
		return format switch
		{
			CultureFormat.RFC1766 => CultureInfo.CurrentCulture.Name, 
			CultureFormat.TwoLetterISO => CultureInfo.CurrentCulture.TwoLetterISOLanguageName, 
			CultureFormat.ThreeLetterISO => CultureInfo.CurrentCulture.ThreeLetterISOLanguageName, 
			CultureFormat.ThreeLetterWindows => CultureInfo.CurrentCulture.ThreeLetterWindowsLanguageName, 
			CultureFormat.LCID => CultureInfo.CurrentCulture.LCID, 
			_ => throw new InvalidProgramException(), 
		};
	}
}
