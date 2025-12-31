using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client.Rest;

internal class RestClientQueryableExpression : ClientQueryableExpression
{
	private EdmParserNode m_filter;

	private IList<EdmParserNode> m_orderBys;

	private int? m_take;

	private string m_skiptoken;

	private int? m_skip;

	public int? Take => m_take;

	public EdmParserNode Filter => m_filter;

	public IList<EdmParserNode> OrderBys => m_orderBys;

	public string SkipToken => m_skiptoken;

	public int? Skip => m_skip;

	internal Type OfTypeFilter { get; set; }

	public RestClientQueryableExpression(EdmParserNode filter, IList<EdmParserNode> orderBys, int? take, string skiptoken, int? skip)
	{
		m_filter = filter;
		m_orderBys = orderBys;
		m_take = take;
		m_skiptoken = skiptoken;
		m_skip = skip;
	}

	internal RestClientQueryableExpression()
	{
	}
}
