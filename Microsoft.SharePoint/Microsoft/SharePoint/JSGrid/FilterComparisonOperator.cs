using System.Collections.Generic;

namespace Microsoft.SharePoint.JSGrid;

public class FilterComparisonOperator
{
	public delegate bool SingleValueComparer(object dataValue1, object dataValue2, IFilterExpressionUtility utility);

	public delegate bool MultiValueComparer(IEnumerable<object> dataValue1, IEnumerable<object> dataValue2, IFilterExpressionUtility utility);

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string ID { get; private set; }

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.FilterComparisonOperator.SingleValueComparer" />.</returns>
	public SingleValueComparer SingleValueCompare { get; private set; }

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.FilterComparisonOperator.MultiValueComparer" />.</returns>
	public MultiValueComparer MultiValueCompare { get; private set; }

	/// <param name="id"></param>
	/// <param name="svc"></param>
	/// <param name="mvc"></param>
	public FilterComparisonOperator(string id, SingleValueComparer svc, MultiValueComparer mvc)
	{
		ID = id;
		SingleValueCompare = svc;
		MultiValueCompare = mvc;
	}
}
