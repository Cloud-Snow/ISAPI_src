using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents a filter that limits the instances returned to those that meet the comparison operator condition.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ComparisonFilter : UserInputFilter
{
	/// <summary>Represents the operator in a Comparison filter.</summary>
	public enum Comparator
	{
		/// <summary>Stands for Field = Value.</summary>
		Equals,
		/// <summary>Stands for Field &lt;&gt; Value.</summary>
		NotEquals,
		/// <summary>Stands for Field &gt; Value.</summary>
		GreaterThan,
		/// <summary>Stands for Field &lt; Value.</summary>
		LessThan,
		/// <summary>Stands for Field &gt;= Value.</summary>
		GreaterThanEquals,
		/// <summary>Stands for Field &lt;= Value.</summary>
		LessThanEquals
	}

	/// <summary>Represents the Comparator property name.</summary>
	public const string ComparatorPropertyName = "Comparator";

	private Comparator comparator;

	/// <summary>Gets the operator for this comparision filter.</summary>
	/// <returns>A Comparator object.</returns>
	public virtual Comparator Operator => comparator;

	/// <summary>Gets or sets the value of this comparison filter.</summary>
	/// <returns>The value of the comparison filter.</returns>
	public virtual object Value
	{
		get
		{
			TypeDescriptor typeDescriptor = base.FilterDescriptor.GetTypeDescriptors()[0];
			return base[typeDescriptor.Id];
		}
		set
		{
			if (value == null)
			{
				return;
			}
			Type type = GetFilterValueType();
			foreach (TypeDescriptor typeDescriptor in base.FilterDescriptor.GetTypeDescriptors())
			{
				if (type.Equals(value.GetType()) || (type.IsGenericType && type.GetGenericTypeDefinition().FullName.Equals("System.Nullable`1") && type.GetGenericArguments()[0].Equals(value.GetType())))
				{
					base[typeDescriptor.Id] = value;
					continue;
				}
				throw new InvalidCastException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_EqualsFilter_cs0), new object[2]
				{
					type.FullName,
					value.GetType().FullName
				}));
			}
		}
	}

	/// <param name="fd">A FilterDescriptor object.</param>
	/// <param name="mi">A MethodInstance object.</param>
	public ComparisonFilter(FilterDescriptor fd, MethodInstance mi)
		: base(fd, mi)
	{
		if (fd == null)
		{
			throw new ArgumentNullException("fd");
		}
		NamedPropertyDictionary properties = fd.GetProperties();
		if (!properties.ContainsKey("Comparator") || properties["Comparator"] == null)
		{
			return;
		}
		if (properties["Comparator"] is string text)
		{
			if (text.Equals("=") || text.Equals("==") || text.StartsWith("equal", StringComparison.OrdinalIgnoreCase))
			{
				comparator = Comparator.Equals;
				return;
			}
			if (text.Equals("!=") || text.Equals("<>") || text.StartsWith("notequal", StringComparison.OrdinalIgnoreCase))
			{
				comparator = Comparator.NotEquals;
				return;
			}
			if (text.Equals(">=") || text.StartsWith("greaterthanequal", StringComparison.OrdinalIgnoreCase))
			{
				comparator = Comparator.GreaterThanEquals;
				return;
			}
			if (text.Equals(">") || text.StartsWith("greaterthan", StringComparison.OrdinalIgnoreCase))
			{
				comparator = Comparator.GreaterThan;
				return;
			}
			if (text.Equals("<=") || text.StartsWith("lessthanequal", StringComparison.OrdinalIgnoreCase) || text.StartsWith("lesserthanequal", StringComparison.OrdinalIgnoreCase))
			{
				comparator = Comparator.LessThanEquals;
				return;
			}
			if (text.Equals("<") || text.StartsWith("lessthan", StringComparison.OrdinalIgnoreCase) || text.StartsWith("lesserthan", StringComparison.OrdinalIgnoreCase))
			{
				comparator = Comparator.LessThan;
				return;
			}
			throw new InvalidMetadataPropertyException("Comparator", fd.Name, fd.GetType());
		}
		throw new InvalidMetadataPropertyException("Comparator", fd.Name, fd.GetType());
	}
}
