using System;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class InputFilter : UserInputFilter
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
			Value = value;
		}
	}

	public object Value
	{
		get
		{
			ITypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			return base[typeDescriptor];
		}
		set
		{
			foreach (ITypeDescriptor typeDescriptor in base.FilterDescriptor.GetTypeDescriptors())
			{
				base[typeDescriptor] = value;
			}
		}
	}

	public InputFilter(IFilterDescriptor fd, IMethodInstance mi)
		: base(fd, mi)
	{
	}
}
