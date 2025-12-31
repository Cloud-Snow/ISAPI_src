using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class OutputFilter : FilterBase, IOutputFilter, IFilter
{
	private ITypeDescriptor outputTypeDescriptor;

	private object outputRootAdapterObject;

	public ITypeDescriptor OutputTypeDescriptor => outputTypeDescriptor;

	public object Value
	{
		get
		{
			IParameter parameter = outputTypeDescriptor.GetParameter();
			ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
			if (rootTypeDescriptor.Id == outputTypeDescriptor.Id)
			{
				return RuleInterpretingTypeReflector.GetParameterRootValue(rootTypeDescriptor, outputRootAdapterObject);
			}
			return parameter.TypeReflector.Get(outputTypeDescriptor, rootTypeDescriptor, outputRootAdapterObject);
		}
	}

	public OutputFilter(IFilterDescriptor fd, IMethodInstance mi)
		: base(fd)
	{
		ITypeDescriptorCollection typeDescriptors = base.FilterDescriptor.GetTypeDescriptors();
		if (typeDescriptors.Count != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_OutputFilter_BadTDCount"), new object[3]
			{
				base.FilterDescriptor.Type,
				base.FilterDescriptor.Id,
				base.FilterValuesTDCount
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		outputTypeDescriptor = typeDescriptors[0];
		IParameter parameter = outputTypeDescriptor.GetParameter();
		if (parameter.Direction == DirectionType.In)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_OutputFilter_WrongParameterDirection"), new object[3]
			{
				base.FilterDescriptor.Type,
				base.FilterDescriptor.Id,
				parameter.Id
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		if (IsTypedescriptorInCollection(outputTypeDescriptor))
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_OutputFilter_TDInCollection"), new object[2]
			{
				base.FilterDescriptor.Type,
				base.FilterDescriptor.Id
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
	}

	internal static bool IsTypedescriptorInCollection(ITypeDescriptor typeDescriptor)
	{
		IParameter parameter = typeDescriptor.GetParameter();
		ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
		ITypeDescriptor typeDescriptor2 = typeDescriptor;
		while (typeDescriptor2.Id != rootTypeDescriptor.Id)
		{
			ITypeDescriptor parentTypeDescriptor = typeDescriptor2.GetParentTypeDescriptor();
			if (parentTypeDescriptor.IsCollection)
			{
				return true;
			}
			typeDescriptor2 = parentTypeDescriptor;
		}
		return false;
	}

	internal void SetOutputRootAdapterObject(object rootAdapterObject)
	{
		outputRootAdapterObject = rootAdapterObject;
	}
}
