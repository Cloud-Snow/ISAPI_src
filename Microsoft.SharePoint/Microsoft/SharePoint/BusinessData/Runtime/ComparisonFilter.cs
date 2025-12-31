using System;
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
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ComparisonFilter : UserInputFilter
{
	public enum Comparator
	{
		Equals,
		NotEquals,
		GreaterThan,
		LessThan,
		GreaterThanEquals,
		LessThanEquals
	}

	public const string ComparatorPropertyName = "Comparator";

	private Comparator comparator;

	public virtual Comparator Operator => comparator;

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
			Value = value;
		}
	}

	public virtual object Value
	{
		get
		{
			ITypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			return base[typeDescriptor];
		}
		set
		{
			Type filterValueTypeDescriptorsType = GetFilterValueTypeDescriptorsType();
			foreach (ITypeDescriptor typeDescriptor in base.FilterDescriptor.GetTypeDescriptors())
			{
				if ((value != null && filterValueTypeDescriptorsType.IsAssignableFrom(value.GetType())) || (value == null && (!filterValueTypeDescriptorsType.IsValueType || (filterValueTypeDescriptorsType.IsGenericType && filterValueTypeDescriptorsType.GetGenericTypeDefinition().Equals(typeof(Nullable<>))))))
				{
					base[typeDescriptor] = value;
					continue;
				}
				bool flag = false;
				flag = FieldValueHelpers.IsTypeCsomConversionValid(value, filterValueTypeDescriptorsType);
				if (flag)
				{
					base[typeDescriptor] = FieldValueHelpers.ChangeCsomDataType(value, filterValueTypeDescriptorsType);
				}
				if (flag)
				{
					continue;
				}
				throw new InvalidCastException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_EqualsFilter_cs0"), new object[2]
				{
					filterValueTypeDescriptorsType.FullName,
					value.GetType().FullName
				}));
			}
		}
	}

	public ComparisonFilter(IFilterDescriptor fd, IMethodInstance mi)
		: base(fd, mi)
	{
		if (fd == null)
		{
			throw new ArgumentNullException("fd");
		}
		INamedPropertyDictionary properties = fd.GetProperties();
		if (!properties.ContainsKey("Comparator") || properties["Comparator"] == null)
		{
			return;
		}
		if (properties["Comparator"] is string text)
		{
			if (text.Equals("=") || text.Equals("==") || text.StartsWith("equal", StringComparison.OrdinalIgnoreCase))
			{
				this.comparator = Comparator.Equals;
				return;
			}
			if (text.Equals("!=") || text.Equals("<>") || text.StartsWith("notequal", StringComparison.OrdinalIgnoreCase))
			{
				this.comparator = Comparator.NotEquals;
				return;
			}
			if (text.Equals(">=") || text.StartsWith("greaterthanequal", StringComparison.OrdinalIgnoreCase))
			{
				this.comparator = Comparator.GreaterThanEquals;
				return;
			}
			if (text.Equals(">") || text.StartsWith("greaterthan", StringComparison.OrdinalIgnoreCase))
			{
				this.comparator = Comparator.GreaterThan;
				return;
			}
			if (text.Equals("<=") || text.StartsWith("lessthanequal", StringComparison.OrdinalIgnoreCase) || text.StartsWith("lesserthanequal", StringComparison.OrdinalIgnoreCase))
			{
				this.comparator = Comparator.LessThanEquals;
				return;
			}
			if (!text.Equals("<") && !text.StartsWith("lessthan", StringComparison.OrdinalIgnoreCase) && !text.StartsWith("lesserthan", StringComparison.OrdinalIgnoreCase))
			{
				throw new InvalidMetadataPropertyException("Comparator", fd.Name, fd.GetType(), ExceptionHelper.Instance);
			}
			this.comparator = Comparator.LessThan;
		}
		else
		{
			Comparator? comparator = properties["Comparator"] as Comparator?;
			if (!comparator.HasValue)
			{
				throw new InvalidMetadataPropertyException("Comparator", fd.Name, fd.GetType(), ExceptionHelper.Instance);
			}
			this.comparator = comparator.Value;
		}
	}
}
