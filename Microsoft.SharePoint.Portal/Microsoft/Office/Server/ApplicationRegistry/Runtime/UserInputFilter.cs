using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Provides a base class for all User Input filters in the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class UserInputFilter : FilterBase
{
	private Type filterValueType;

	/// <summary>Creates a UserInputFilter object.</summary>
	/// <param name="fd">A FilterDescriptor object.</param>
	/// <param name="mi">A MethodInstance object.</param>
	protected UserInputFilter(FilterDescriptor fd, MethodInstance mi)
		: base(fd)
	{
		foreach (TypeDescriptor typeDescriptor in fd.GetTypeDescriptors())
		{
			Parameter parameter = typeDescriptor.GetParameter();
			object instance = parameter.CreateDefaultInstance(mi);
			base[typeDescriptor.Id] = parameter.TypeReflector.Get(typeDescriptor, parameter.GetRootTypeDescriptor(), instance);
		}
	}

	/// <summary>When overridden in a derived class, returns the type of the filter value.</summary>
	/// <returns>The data type of the filter value.</returns>
	public virtual Type GetFilterValueType()
	{
		if (filterValueType == null)
		{
			TypeDescriptorCollection typeDescriptors = base.FilterDescriptor.GetTypeDescriptors();
			if (typeDescriptors.Count <= 0)
			{
				throw new InvalidMetadataObjectException(base.FilterDescriptor, "TypeDescriptors");
			}
			filterValueType = typeDescriptors[0].GetParameter().TypeReflector.GetDotNetType(typeDescriptors[0]);
			if (typeDescriptors.Count > 1)
			{
				foreach (TypeDescriptor item in typeDescriptors)
				{
					if (filterValueType != item.GetParameter().TypeReflector.GetDotNetType(item))
					{
						throw new InvalidMetadataObjectException(base.FilterDescriptor, "TypeDescriptors");
					}
				}
			}
		}
		return filterValueType;
	}
}
