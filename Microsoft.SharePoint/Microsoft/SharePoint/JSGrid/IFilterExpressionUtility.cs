using System.Globalization;

namespace Microsoft.SharePoint.JSGrid;

public interface IFilterExpressionUtility
{
	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.GridField" />.</returns>
	GridField GridField { get; }

	CultureInfo LocaleCulture { get; }
}
