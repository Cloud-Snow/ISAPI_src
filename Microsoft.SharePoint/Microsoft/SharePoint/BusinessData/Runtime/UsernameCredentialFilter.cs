using System;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class UsernameCredentialFilter : SystemFilter
{
	private ITypeDescriptor usernameCredentialTypeDescriptor;

	public UsernameCredentialFilter(IFilterDescriptor fd)
		: base(fd)
	{
		if (base.FilterValuesTDCount != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_UsernameCredentialFilter_cs0"), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValuesTDCount
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		usernameCredentialTypeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
		Type dotNetType = usernameCredentialTypeDescriptor.GetParameter().TypeReflector.GetDotNetType(usernameCredentialTypeDescriptor);
		if (!dotNetType.Equals(typeof(string)))
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_UsernameCredentialFilter_cs1"), base.FilterDescriptor, "FilterType", ExceptionHelper.Instance);
		}
	}

	public void SetValue(string usernameFromSso)
	{
		base[usernameCredentialTypeDescriptor] = usernameFromSso;
	}
}
