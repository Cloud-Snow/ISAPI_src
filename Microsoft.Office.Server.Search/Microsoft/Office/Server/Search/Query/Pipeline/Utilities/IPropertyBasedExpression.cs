namespace Microsoft.Office.Server.Search.Query.Pipeline.Utilities;

internal interface IPropertyBasedExpression<TResultType> : Microsoft.Office.Server.Search.Query.Pipeline.Utilities.IExpression<TResultType>
{
	TResultType Execute(IReadOnlyPropertyCollection data);
}
