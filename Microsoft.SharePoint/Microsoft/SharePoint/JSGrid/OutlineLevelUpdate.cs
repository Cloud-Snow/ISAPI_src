using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("RecordKey = {RecordKey}, Delta = {LevelDelta}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class OutlineLevelUpdate : Update
{
	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.Update.UpdateType" />.</returns>
	public override UpdateType Type => UpdateType.Level;

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	public int LevelDelta { get; set; }

	/// <param name="recordKey"></param>
	/// <param name="levelDelta"></param>
	public OutlineLevelUpdate(object recordKey, int levelDelta)
		: base(recordKey)
	{
		LevelDelta = levelDelta;
	}
}
