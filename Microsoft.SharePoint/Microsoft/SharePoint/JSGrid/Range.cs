using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("Start = {Start}, Length = {Length}")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Range
{
	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	public int Start { get; private set; }

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	public int Length { get; private set; }

	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	public IEnumerable<int> Values => Enumerable.Range(Start, Length);

	/// <param name="start"></param>
	/// <param name="length"></param>
	public Range(int start, int length)
	{
		Start = start;
		Length = length;
	}
}
