using System.Collections.Generic;
using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("RecordKey = {RecordKey}, AfterRecordKey = {AfterRecordKey}, Outline = {NewOutlineLevel}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class InsertRecordUpdate : Update
{
	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.Update.UpdateType" />.</returns>
	public override UpdateType Type => UpdateType.Insert;

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	public int NewOutlineLevel { get; set; }

	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	public object AfterRecordKey { get; set; }

	public IDictionary<string, object> DefaultValues { get; set; }

	/// <param name="recordKey"></param>
	/// <param name="afterRecordKey"></param>
	/// <param name="newOutlineLevel"></param>
	public InsertRecordUpdate(object recordKey, object afterRecordKey, int newOutlineLevel)
		: base(recordKey)
	{
		AfterRecordKey = afterRecordKey;
		NewOutlineLevel = newOutlineLevel;
	}
}
