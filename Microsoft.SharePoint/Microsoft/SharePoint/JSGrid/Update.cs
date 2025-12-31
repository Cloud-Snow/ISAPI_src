using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.JsonUtilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("Type = {Type}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class Update : IJsonSerializable
{
	public enum UpdateType
	{
		Insert,
		Level,
		Prop,
		Delete
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.Update.UpdateType" />.</returns>
	public abstract UpdateType Type { get; }

	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	public object RecordKey { get; set; }

	/// <param name="recordKey"></param>
	protected Update(object recordKey)
	{
		RecordKey = recordKey;
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="s"></param>
	public string ToJson(Serializer s)
	{
		return JsonUtility.SerializeToJsonFromProperties(s, this);
	}
}
