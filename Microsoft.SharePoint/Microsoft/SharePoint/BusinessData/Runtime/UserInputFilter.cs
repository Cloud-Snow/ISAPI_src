using System;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class UserInputFilter : FilterBase, IUserInputFilter, IFilter, IUserInputFilterInternal
{
	private Type filterValueType;

	public abstract int ValueCount { get; }

	public abstract object this[int index] { get; set; }

	protected UserInputFilter(IFilterDescriptor fd, IMethodInstance mi)
		: base(fd)
	{
		if (fd == null)
		{
			throw new ArgumentNullException("fd");
		}
		if (mi == null)
		{
			throw new ArgumentNullException("mi");
		}
		((IUserInputFilterInternal)this).SetFilterValues(MethodRuntime.Instance.CreateDefaultParameterInstances(mi.GetMethod(), mi));
	}

	void IUserInputFilterInternal.SetFilterValues(object[] parameterValues)
	{
		foreach (ITypeDescriptor typeDescriptor in base.FilterDescriptor.GetTypeDescriptors())
		{
			IParameter parameter = typeDescriptor.GetParameter();
			object obj = parameterValues[parameter.OrdinalNumber];
			ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
			if (rootTypeDescriptor.Id == typeDescriptor.Id)
			{
				base[typeDescriptor] = RuleInterpretingTypeReflector.GetParameterRootValue(typeDescriptor, obj);
			}
			else
			{
				base[typeDescriptor] = parameter.TypeReflector.Get(typeDescriptor, rootTypeDescriptor, obj);
			}
		}
	}

	public virtual Type GetFilterValueTypeDescriptorsType()
	{
		if (filterValueType == null)
		{
			ITypeDescriptorCollection typeDescriptors = base.FilterDescriptor.GetTypeDescriptors();
			if (typeDescriptors.Count <= 0)
			{
				throw new InvalidMetadataObjectException(base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
			}
			filterValueType = typeDescriptors[0].GetParameter().TypeReflector.GetDotNetType(typeDescriptors[0]);
			if (typeDescriptors.Count > 1)
			{
				foreach (ITypeDescriptor item in typeDescriptors)
				{
					if (filterValueType != item.GetParameter().TypeReflector.GetDotNetType(item))
					{
						throw new InvalidMetadataObjectException(base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
					}
				}
			}
		}
		return filterValueType;
	}

	public virtual Type GetValueType()
	{
		return GetFilterValueTypeDescriptorsType();
	}
}
