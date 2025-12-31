using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("FieldKey = {FieldKey}, RecordKey = {RecordKey}, Prop = {NewProp}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PropUpdate : Update
{
	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.Update.UpdateType" />.</returns>
	public override UpdateType Type => UpdateType.Prop;

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string FieldKey { get; set; }

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.Prop" />.</returns>
	public Prop NewProp { get; set; }

	/// <param name="recordKey"></param>
	/// <param name="fieldKey"></param>
	/// <param name="newProp"></param>
	public PropUpdate(object recordKey, string fieldKey, Prop newProp)
		: base(recordKey)
	{
		FieldKey = fieldKey;
		NewProp = newProp;
	}
}
