using System;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class PasswordCredentialFilter : SystemFilter
{
	private ITypeDescriptor passwordCredentialTypeDescriptor;

	public PasswordCredentialFilter(IFilterDescriptor fd)
		: base(fd)
	{
		if (base.FilterValuesTDCount != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_PasswordCredentialFilter_cs0"), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValuesTDCount
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		passwordCredentialTypeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
		Type dotNetType = passwordCredentialTypeDescriptor.GetParameter().TypeReflector.GetDotNetType(passwordCredentialTypeDescriptor);
		if (!dotNetType.Equals(typeof(string)))
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_PasswordCredentialFilter_cs1"), base.FilterDescriptor, "FilterType", ExceptionHelper.Instance);
		}
	}

	public void SetValue(string passwordFromSso)
	{
		base[passwordCredentialTypeDescriptor] = passwordFromSso;
	}
}
