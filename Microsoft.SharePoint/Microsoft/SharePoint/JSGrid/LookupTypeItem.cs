using System;
using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.JsonUtilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("Value = {Value}, LocalString = {LocalString}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class LookupTypeItem : IJsonSerializable, IEquatable<LookupTypeItem>
{
	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	public object Value { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string LocalString { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string ImageUrl { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string StyleId { get; set; }

	/// <param name="value"></param>
	/// <param name="localStr"></param>
	public LookupTypeItem(object value, string localStr)
	{
		Value = value;
		LocalString = localStr;
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return LocalString;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public bool Equals(LookupTypeItem other)
	{
		if (other != null)
		{
			return object.Equals(Value, other.Value);
		}
		return false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		return Value.GetHashCode();
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="s"></param>
	public string ToJson(Serializer s)
	{
		return JsonUtility.SerializeToJsonFromProperties(s, this);
	}
}
