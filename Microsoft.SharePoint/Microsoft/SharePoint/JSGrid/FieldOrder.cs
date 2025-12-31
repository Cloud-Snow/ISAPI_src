using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.JsonUtilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("ColumnName = {ColumnName}, IsDescending = {IsDescending}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FieldOrder : IJsonSerializable
{
	public string FieldKey { get; private set; }

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool IsDescending { get; private set; }

	/// <param name="columnName"></param>
	/// <param name="isDescending"></param>
	public FieldOrder(string fieldKey, bool isDescending)
	{
		FieldKey = fieldKey;
		IsDescending = isDescending;
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="s"></param>
	public string ToJson(Serializer s)
	{
		return JsonUtility.SerializeToJsonFromProperties(s, this);
	}
}
