using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SortingFilter : UserInputFilter
{
	public override int ValueCount => 1;

	public override object this[int index]
	{
		get
		{
			if (index != 0)
			{
				throw new ArgumentOutOfRangeException("index");
			}
			return Value;
		}
		set
		{
			if (index != 0)
			{
				throw new ArgumentOutOfRangeException("index");
			}
			try
			{
				Value = Convert.ToString(value, CultureInfo.InvariantCulture);
			}
			catch (Exception)
			{
				IMethod method = base.FilterDescriptor.GetMethod();
				IDataClass dataClass = method.GetDataClass();
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FilterBase_BadType"), base.FilterDescriptor.Name, method.Name, dataClass.Name, dataClass.Namespace));
			}
		}
	}

	public object Value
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
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_SortingFilter_cs1"), base.FilterDescriptor, "FilterType", ExceptionHelper.Instance);
		}
		set
		{
			if (value != null && !(value is string))
			{
				throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_SortingFilter_NonStringValue"), "value");
			}
			ITypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			Type dotNetType = typeDescriptor.GetParameter().TypeReflector.GetDotNetType(typeDescriptor);
			if (dotNetType.Equals(typeof(string)))
			{
				ValidateSortableField(value);
				base[typeDescriptor] = value;
				return;
			}
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_SortingFilter_cs2"), base.FilterDescriptor, "FilterType", ExceptionHelper.Instance);
		}
	}

	public SortingFilter(IFilterDescriptor fd, IMethodInstance mi)
		: base(fd, mi)
	{
		if (base.FilterValuesTDCount != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_SortingFilter_cs0"), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValuesTDCount
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		if (fd == null)
		{
			throw new ArgumentNullException("fd");
		}
		if (!fd.GetTypeDescriptors()[0].IsSortInput)
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_SortingFilter_cs4"), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
		if (mi == null)
		{
			throw new ArgumentNullException("mi");
		}
		ValidateSortableField(Value);
	}

	public override Type GetValueType()
	{
		return typeof(string);
	}

	private void ValidateSortableField(object value)
	{
		if (value == null)
		{
			return;
		}
		ITypeDescriptorCollection returnFieldsTypeDescriptors = GetReturnFieldsTypeDescriptors();
		List<SortingUtils.SortType> listOfSortTypesFromXml = SortingUtils.GetListOfSortTypesFromXml(value.ToString());
		if (listOfSortTypesFromXml == null || listOfSortTypesFromXml.Count <= 0)
		{
			return;
		}
		foreach (SortingUtils.SortType item in listOfSortTypesFromXml)
		{
			if (!IsSortableParameterInEntity(returnFieldsTypeDescriptors, item.ColumnName))
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_SortingFilter_NonSortableField"), new object[2]
				{
					base.FilterDescriptor.GetMethod().Name,
					item.ColumnName
				}));
			}
		}
	}

	private ITypeDescriptorCollection GetReturnFieldsTypeDescriptors()
	{
		ITypeDescriptorCollection result = null;
		IMethod method = base.FilterDescriptor.GetMethod();
		IParameterCollection parameters = method.GetParameters();
		foreach (IParameter item in parameters)
		{
			if (item.Direction == DirectionType.Return)
			{
				result = GetChildDescriptors(item.GetRootTypeDescriptor());
				break;
			}
		}
		return result;
	}

	private static ITypeDescriptorCollection GetChildDescriptors(ITypeDescriptor rootTypeDescr)
	{
		ITypeDescriptorCollection result = null;
		if (rootTypeDescr != null)
		{
			ITypeDescriptor typeDescriptor = rootTypeDescr;
			if (rootTypeDescr.IsCollection)
			{
				ITypeDescriptorCollection childTypeDescriptors = rootTypeDescr.GetChildTypeDescriptors();
				typeDescriptor = childTypeDescriptors[0];
			}
			result = typeDescriptor.GetChildTypeDescriptors();
		}
		return result;
	}

	private bool IsSortableParameterInEntity(ITypeDescriptorCollection returnFieldsTypeDescriptors, string fieldName)
	{
		if (returnFieldsTypeDescriptors != null && returnFieldsTypeDescriptors.Count > 0)
		{
			foreach (ITypeDescriptor returnFieldsTypeDescriptor in returnFieldsTypeDescriptors)
			{
				if (!string.Equals(returnFieldsTypeDescriptor.Name, fieldName, StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				INamedPropertyDictionary properties = returnFieldsTypeDescriptor.GetProperties();
				if (properties.ContainsKey("Sortable"))
				{
					bool result = false;
					if (!bool.TryParse(properties["Sortable"].ToString(), out result))
					{
						return false;
					}
					return result;
				}
				return false;
			}
		}
		return false;
	}
}
