using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class TimestampFilter : FilterBase
{
	public static TimestampFilter GetTimestampFilter(IMethodInstance methodInstance)
	{
		TimestampFilter timestampFilter = null;
		IMethodInternal methodInternal = methodInstance.GetMethod() as IMethodInternal;
		foreach (IFilterDescriptor allFilterDescriptor in methodInternal.GetAllFilterDescriptors())
		{
			if (allFilterDescriptor.FilterType.TypeHandle.Equals(typeof(TimestampFilter).TypeHandle))
			{
				if (timestampFilter != null)
				{
					throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TimeStampFilter_TooMany"), new object[3]
					{
						methodInstance.GetMethod().Name,
						methodInstance.GetMethod().GetDataClass().Name,
						methodInstance.GetMethod().GetDataClass().Namespace
					}), allFilterDescriptor, "FilterType", ExceptionHelper.Instance);
				}
				timestampFilter = new TimestampFilter(allFilterDescriptor);
			}
		}
		if (timestampFilter != null)
		{
			return timestampFilter;
		}
		throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TimeStampFilter_NotFound"), methodInstance.Name, methodInstance.GetMethod().GetDataClass().Name, methodInstance.GetMethod().GetDataClass().Namespace, methodInstance.MethodInstanceType.ToString()), typeof(IFilterDescriptor), "FilterType", ExceptionHelper.Instance);
	}

	protected TimestampFilter(IFilterDescriptor fd)
		: base(fd)
	{
	}

	internal void SetValue(DateTime timeStamp)
	{
		foreach (ITypeDescriptor typeDescriptor in base.FilterDescriptor.GetTypeDescriptors())
		{
			base[typeDescriptor] = timeStamp;
		}
	}
}
