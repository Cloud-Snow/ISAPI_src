using System;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class SsoTicketFilter : SystemFilter
{
	private ITypeDescriptor ssoTicketTypeDescriptor;

	public SsoTicketFilter(IFilterDescriptor fd)
		: base(fd)
	{
		if (base.FilterValuesTDCount != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_SsoTicketFilter_WrongNumberOfTypeDescriptors"), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValuesTDCount
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		ssoTicketTypeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
		Type dotNetType = ssoTicketTypeDescriptor.GetParameter().TypeReflector.GetDotNetType(ssoTicketTypeDescriptor);
		if (!dotNetType.Equals(typeof(string)))
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_SsoTicketFilter_WrongTypeDescriptorType")), base.FilterDescriptor, "FilterType", ExceptionHelper.Instance);
		}
	}

	public void SetValue(string ticketFromSso)
	{
		base[ssoTicketTypeDescriptor] = ticketFromSso;
	}
}
