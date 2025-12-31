using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents a Limit filter in the Business Data Catalog. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class LimitFilter : UserInputFilter
{
	/// <summary>Represents the maximum number of entity instances that are returned by this limit filter.</summary>
	public const string MaximumValuePropertyName = "MaximumValue";

	private uint maximumValue = 200u;

	/// <summary>Specifies a hard limit to what a user can set this limit filter value to be. </summary>
	/// <returns>The maximum number of entity instances that can be returned by this Limit filter.</returns>
	public uint MaximumValue => maximumValue;

	/// <summary>Gets or sets the value of this Limit filter.</summary>
	/// <returns>The value of this Limit filter.</returns>
	public uint Value
	{
		get
		{
			TypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			object obj = base[typeDescriptor.Id];
			if (obj != null)
			{
				try
				{
					return uint.Parse(obj.ToString(), NumberFormatInfo.InvariantInfo);
				}
				catch (FormatException inner)
				{
					throw new InvalidMetadataObjectException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_LimitFilter_cs1), inner, base.FilterDescriptor, "FilterType");
				}
			}
			return 0u;
		}
		set
		{
			TypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			Type dotNetType = typeDescriptor.GetParameter().TypeReflector.GetDotNetType(typeDescriptor);
			try
			{
				bool flag = false;
				if (dotNetType.Equals(typeof(short)))
				{
					base[typeDescriptor.Id] = Convert.ToInt16(value);
					flag = (short)base[typeDescriptor.Id] > maximumValue;
				}
				else if (dotNetType.Equals(typeof(int)))
				{
					base[typeDescriptor.Id] = Convert.ToInt32(value);
					flag = (int)base[typeDescriptor.Id] > maximumValue;
				}
				else if (dotNetType.Equals(typeof(long)))
				{
					base[typeDescriptor.Id] = Convert.ToInt64(value);
					flag = (long)base[typeDescriptor.Id] > maximumValue;
				}
				else if (dotNetType.Equals(typeof(ushort)))
				{
					base[typeDescriptor.Id] = Convert.ToUInt16(value);
					flag = (ushort)base[typeDescriptor.Id] > maximumValue;
				}
				else if (dotNetType.Equals(typeof(uint)))
				{
					base[typeDescriptor.Id] = Convert.ToUInt32(value);
					flag = (uint)base[typeDescriptor.Id] > maximumValue;
				}
				else if (dotNetType.Equals(typeof(ulong)))
				{
					base[typeDescriptor.Id] = Convert.ToUInt64(value);
					flag = (ulong)base[typeDescriptor.Id] > maximumValue;
				}
				else if (dotNetType.Equals(typeof(byte)))
				{
					base[typeDescriptor.Id] = Convert.ToByte(value);
					flag = (byte)base[typeDescriptor.Id] > maximumValue;
				}
				else if (dotNetType.Equals(typeof(char)))
				{
					base[typeDescriptor.Id] = Convert.ToChar(value);
					flag = (char)base[typeDescriptor.Id] > maximumValue;
				}
				else if (dotNetType.Equals(typeof(decimal)))
				{
					base[typeDescriptor.Id] = Convert.ToDecimal(value);
					flag = (decimal)base[typeDescriptor.Id] > (decimal)maximumValue;
				}
				else if (dotNetType.Equals(typeof(double)))
				{
					base[typeDescriptor.Id] = Convert.ToDouble(value);
					flag = (double)base[typeDescriptor.Id] > (double)maximumValue;
				}
				else if (dotNetType.Equals(typeof(sbyte)))
				{
					base[typeDescriptor.Id] = Convert.ToSByte(value);
					flag = (sbyte)base[typeDescriptor.Id] > maximumValue;
				}
				else
				{
					if (!dotNetType.Equals(typeof(float)))
					{
						throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_LimitFilter_cs2), new object[1] { dotNetType.FullName }));
					}
					base[typeDescriptor.Id] = Convert.ToSingle(value);
					flag = (float)base[typeDescriptor.Id] > (float)maximumValue;
				}
				if (flag)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_LimitFilter_Exceeded), new object[3]
					{
						base[typeDescriptor.Id],
						base.FilterDescriptor.Name,
						maximumValue
					}));
				}
			}
			catch (InvalidCastException innerException)
			{
				throw new InvalidCastException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_LimitFilter_cs3), new object[1] { value.GetType().FullName }), innerException);
			}
		}
	}

	/// <summary>Creates a Limit filter.</summary>
	/// <param name="fd">A FilterDescriptor object.</param>
	/// <param name="mi">A MethodInstance object.</param>
	public LimitFilter(FilterDescriptor fd, MethodInstance mi)
		: base(fd, mi)
	{
		if (base.FilterValueCount != 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_LimitFilter_cs0), new object[2]
			{
				base.FilterDescriptor.Id,
				base.FilterValueCount
			}), base.FilterDescriptor, "TypeDescriptors");
		}
		if (fd == null)
		{
			throw new ArgumentNullException("fd");
		}
		if (mi == null)
		{
			throw new ArgumentNullException("mi");
		}
		NamedPropertyDictionary properties = fd.GetProperties();
		if (properties.ContainsKey("MaximumValue"))
		{
			object obj = properties["MaximumValue"];
			try
			{
				maximumValue = Convert.ToUInt32(obj, CultureInfo.CurrentCulture);
			}
			catch (Exception inner)
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_LimitFilter_BadProperty), new object[2] { fd.Name, obj }), inner, "MaximumValue", fd.Name, typeof(FilterDescriptor));
			}
		}
	}
}
