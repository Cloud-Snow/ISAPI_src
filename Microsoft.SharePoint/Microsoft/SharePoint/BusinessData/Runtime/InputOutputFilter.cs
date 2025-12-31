using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class InputOutputFilter : FilterBase, IInputOutputFilter, IUserInputFilter, IOutputFilter, IFilter, IUserInputFilterInternal
{
	private List<ITypeDescriptor> inputTypeDescriptors;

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

	public int ValueCount => 1;

	public object this[int index]
	{
		get
		{
			if (index != 0)
			{
				throw new ArgumentOutOfRangeException("index");
			}
			return base[inputTypeDescriptors[0]];
		}
		set
		{
			if (index != 0)
			{
				throw new ArgumentOutOfRangeException("index");
			}
			foreach (ITypeDescriptor inputTypeDescriptor in inputTypeDescriptors)
			{
				base[inputTypeDescriptor] = value;
			}
		}
	}

	public InputOutputFilter(IFilterDescriptor fd, IMethodInstance mi)
		: base(fd)
	{
		inputTypeDescriptors = new List<ITypeDescriptor>();
		List<ITypeDescriptor> list = new List<ITypeDescriptor>();
		foreach (ITypeDescriptor typeDescriptor in fd.GetTypeDescriptors())
		{
			IParameter parameter = typeDescriptor.GetParameter();
			switch (parameter.Direction)
			{
			case DirectionType.InOut:
				inputTypeDescriptors.Add(typeDescriptor);
				list.Add(typeDescriptor);
				break;
			case DirectionType.Out:
			case DirectionType.Return:
				list.Add(typeDescriptor);
				break;
			default:
				inputTypeDescriptors.Add(typeDescriptor);
				break;
			}
		}
		if (list.Count != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_InputOutputFilter_BadOutputTDCount"), new object[3]
			{
				base.FilterDescriptor.Type,
				base.FilterDescriptor.Id,
				list.Count
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		outputTypeDescriptor = list[0];
		if (inputTypeDescriptors.Count == 0)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_InputOutputFilter_BadInputTDCount"), new object[2]
			{
				base.FilterDescriptor.Type,
				base.FilterDescriptor.Id
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		if (OutputFilter.IsTypedescriptorInCollection(outputTypeDescriptor))
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_OutputFilter_TDInCollection"), new object[2]
			{
				base.FilterDescriptor.Type,
				base.FilterDescriptor.Id
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		((IUserInputFilterInternal)this).SetFilterValues(MethodRuntime.Instance.CreateDefaultParameterInstances(mi.GetMethod(), mi));
	}

	void IUserInputFilterInternal.SetFilterValues(object[] parameterValues)
	{
		foreach (ITypeDescriptor inputTypeDescriptor in inputTypeDescriptors)
		{
			IParameter parameter = inputTypeDescriptor.GetParameter();
			object obj = parameterValues[parameter.OrdinalNumber];
			ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
			if (rootTypeDescriptor.Id == inputTypeDescriptor.Id)
			{
				base[inputTypeDescriptor] = RuleInterpretingTypeReflector.GetParameterRootValue(inputTypeDescriptor, obj);
			}
			else
			{
				base[inputTypeDescriptor] = parameter.TypeReflector.Get(inputTypeDescriptor, rootTypeDescriptor, obj);
			}
		}
	}

	public Type GetValueType()
	{
		return typeof(object);
	}

	internal void SetOutputRootAdapterObject(object rootAdapterObject)
	{
		outputRootAdapterObject = rootAdapterObject;
	}
}
