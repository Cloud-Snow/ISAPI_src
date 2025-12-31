using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class FilterBase : MarshalByRefObject, IFilter
{
	private class TypeDescriptorEqualityComparer : IEqualityComparer<ITypeDescriptor>
	{
		public bool Equals(ITypeDescriptor x, ITypeDescriptor y)
		{
			if (x != null || y != null)
			{
				if (y != null && x != null)
				{
					return x.Id == y.Id;
				}
				return false;
			}
			return true;
		}

		public int GetHashCode(ITypeDescriptor obj)
		{
			return obj?.Id.GetHashCode() ?? 0;
		}
	}

	[NonSerialized]
	private IFilterDescriptor filterDescriptor;

	private string name;

	[NonSerialized]
	private IDictionary<ITypeDescriptor, object> filterValuesByTypeDescriptor;

	public bool ContainsLocalizedDisplayName => filterDescriptor.ContainsLocalizedDisplayName();

	public string Name => name;

	public string LocalizedDisplayName => filterDescriptor.GetLocalizedDisplayName();

	public IFilterDescriptor FilterDescriptor => filterDescriptor;

	internal object this[ITypeDescriptor typeDescriptor]
	{
		get
		{
			if (filterValuesByTypeDescriptor.ContainsKey(typeDescriptor))
			{
				return filterValuesByTypeDescriptor[typeDescriptor];
			}
			ULS.SendTraceTag(2471686u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The TypeDescriptor Id does not belong to the Filter.");
			throw new ArgumentOutOfRangeException("typeDescriptorId", "typeDescriptorId", Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptorIdError"));
		}
		set
		{
			Type dotNetType = typeDescriptor.GetParameter().TypeReflector.GetDotNetType(typeDescriptor);
			if ((value != null && dotNetType.IsAssignableFrom(value.GetType())) || (value == null && !typeof(ValueType).IsAssignableFrom(dotNetType)) || (value == null && dotNetType.IsGenericType && dotNetType.GetGenericTypeDefinition().FullName.Equals("System.Nullable`1")))
			{
				filterValuesByTypeDescriptor[typeDescriptor] = value;
				return;
			}
			if (value == null)
			{
				throw new ArgumentOutOfRangeException("value", string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FilterBase_BadTypeNull"), new object[1] { dotNetType.FullName }));
			}
			throw new ArgumentOutOfRangeException("value", string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_FilterBase_BadType"), new object[3]
			{
				value,
				value.GetType().FullName,
				dotNetType.FullName
			}));
		}
	}

	internal int FilterValuesTDCount
	{
		get
		{
			if (filterValuesByTypeDescriptor.Count != 0)
			{
				return filterValuesByTypeDescriptor.Count;
			}
			return FilterDescriptor.GetTypeDescriptors().Count;
		}
	}

	protected FilterBase(IFilterDescriptor fd)
	{
		filterDescriptor = fd;
		name = fd.Name;
		filterValuesByTypeDescriptor = new Dictionary<ITypeDescriptor, object>(new TypeDescriptorEqualityComparer());
	}
}
