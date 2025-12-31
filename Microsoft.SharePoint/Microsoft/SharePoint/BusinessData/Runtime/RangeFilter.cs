using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class RangeFilter : UserInputFilter
{
	private static string minPropertyName = "Min";

	private static string maxPropertyName = "Max";

	public object Min
	{
		get
		{
			ITypeDescriptor minTypeDescriptor = GetMinTypeDescriptor();
			return base[minTypeDescriptor];
		}
		set
		{
			ITypeDescriptor minTypeDescriptor = GetMinTypeDescriptor();
			base[minTypeDescriptor] = value;
		}
	}

	public object Max
	{
		get
		{
			ITypeDescriptor maxTypeDescriptor = GetMaxTypeDescriptor();
			return base[maxTypeDescriptor];
		}
		set
		{
			ITypeDescriptor maxTypeDescriptor = GetMaxTypeDescriptor();
			base[maxTypeDescriptor] = value;
		}
	}

	public override int ValueCount => 2;

	public override object this[int index]
	{
		get
		{
			if (index != 0 && index != 1)
			{
				throw new ArgumentOutOfRangeException("index");
			}
			if (index != 0)
			{
				return Max;
			}
			return Min;
		}
		set
		{
			if (index != 0 && index != 1)
			{
				throw new ArgumentOutOfRangeException("index");
			}
			switch (index)
			{
			case 0:
				Min = value;
				break;
			case 1:
				Max = value;
				break;
			default:
				throw new InvalidProgramException();
			}
		}
	}

	public RangeFilter(IFilterDescriptor fd, IMethodInstance mi)
		: base(fd, mi)
	{
		if (base.FilterValuesTDCount != 2)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_RangeFilter_cs0"), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValuesTDCount
			}), base.FilterDescriptor, "TypeDescriptors", ExceptionHelper.Instance);
		}
	}

	public override Type GetValueType()
	{
		return typeof(object);
	}

	protected virtual ITypeDescriptor GetMinTypeDescriptor()
	{
		ITypeDescriptorCollection typeDescriptors = base.FilterDescriptor.GetTypeDescriptors();
		if (typeDescriptors.Count != 2)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_RangeFilter_cs1"), new object[1] { base.FilterDescriptor.Id }));
		}
		ITypeDescriptor typeDescriptor = null;
		if (typeDescriptors[0].GetProperties().ContainsKey(minPropertyName) && !typeDescriptors[0].GetProperties().ContainsKey(maxPropertyName))
		{
			return typeDescriptors[0];
		}
		if (typeDescriptors[1].GetProperties().ContainsKey(minPropertyName) && !typeDescriptors[1].GetProperties().ContainsKey(maxPropertyName))
		{
			return typeDescriptors[1];
		}
		throw new MissingMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_RangeFilter_cs2"));
	}

	protected virtual ITypeDescriptor GetMaxTypeDescriptor()
	{
		ITypeDescriptorCollection typeDescriptors = base.FilterDescriptor.GetTypeDescriptors();
		if (typeDescriptors.Count != 2)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_RangeFilter_cs1"), new object[1] { base.FilterDescriptor.Id }));
		}
		ITypeDescriptor typeDescriptor = null;
		if (typeDescriptors[0].GetProperties().ContainsKey(maxPropertyName) && !typeDescriptors[0].GetProperties().ContainsKey(minPropertyName))
		{
			return typeDescriptors[0];
		}
		if (typeDescriptors[1].GetProperties().ContainsKey(maxPropertyName) && !typeDescriptors[1].GetProperties().ContainsKey(minPropertyName))
		{
			return typeDescriptors[1];
		}
		throw new MissingMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_RangeFilter_cs2"));
	}
}
