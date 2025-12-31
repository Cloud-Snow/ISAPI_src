using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;
using System.Xml;

namespace Microsoft.SharePoint.Client;

internal static class DataRetrieval
{
	private class QueryProcessInfo
	{
		public Dictionary<long, ClientQueryInternal> BySelect = new Dictionary<long, ClientQueryInternal>();

		public Dictionary<long, ClientQueryInternal> ByInclude = new Dictionary<long, ClientQueryInternal>();

		public Dictionary<ClientQueryInternal, ChunkStringBuilder> Expression = new Dictionary<ClientQueryInternal, ChunkStringBuilder>();

		public void FinalProcess()
		{
			foreach (ClientQueryInternal value in BySelect.Values)
			{
				if (!ByInclude.ContainsKey(value.Id))
				{
					value.SelectAllProperties();
				}
			}
			foreach (KeyValuePair<ClientQueryInternal, ChunkStringBuilder> item in Expression)
			{
				if (item.Key.ChildItemFilterSet)
				{
					throw new InvalidQueryExpressionException();
				}
				item.Key.ChildItemFilterExpression(item.Value);
			}
		}
	}

	private class QueryMethodAggregator
	{
		private Expression m_exp;

		public int Where;

		public int Include;

		public int Take;

		public int Select;

		public int Member;

		public int OrderBy;

		public int OrderByDescending;

		public bool IsEmpty
		{
			get
			{
				if (Where == 0 && Include == 0 && Take == 0 && Select == 0 && Member == 0 && OrderBy == 0)
				{
					return OrderByDescending == 0;
				}
				return false;
			}
		}

		public QueryMethodAggregator(Expression exp)
		{
			m_exp = exp;
		}

		public void Check()
		{
			if (Where > 1 || Include > 1 || Take > 1 || OrderBy > 1 || OrderByDescending > 1)
			{
				if (m_exp == null)
				{
					throw new InvalidQueryExpressionException();
				}
				throw new InvalidQueryExpressionException(Resources.GetString("NotSupportedQueryExpressionWithExpressionDetail", m_exp.ToString()));
			}
		}
	}

	internal static void Load<T>(T clientObject, params Expression<Func<T, object>>[] retrievals) where T : ClientObject
	{
		ClientObjectCollection clientObjectCollection = clientObject as ClientObjectCollection;
		if (retrievals == null || retrievals.Length == 0)
		{
			clientObject.Query.SelectAllProperties();
			if (clientObjectCollection != null)
			{
				clientObject.Query.ChildItemQuery.SelectAllProperties();
			}
			return;
		}
		QueryProcessInfo queryProcessInfo = new QueryProcessInfo();
		int num = 0;
		int num2 = 0;
		foreach (Expression<Func<T, object>> expression in retrievals)
		{
			QueryMethodAggregator queryMethodAggregator = new QueryMethodAggregator(expression);
			ProcessQueryExpression(clientObject.Query, clientObject, expression.Body, leaf: true, queryProcessInfo, queryMethodAggregator);
			queryMethodAggregator.Check();
			if (queryMethodAggregator.Where > 0 || queryMethodAggregator.Take > 0)
			{
				num++;
				if (num > 1)
				{
					throw new InvalidQueryExpressionException();
				}
			}
			num2 += queryMethodAggregator.Include;
			if (queryMethodAggregator.IsEmpty)
			{
				clientObject.Query.SelectAllProperties();
				if (clientObjectCollection != null)
				{
					clientObject.Query.ChildItemQuery.SelectAllProperties();
				}
			}
		}
		if (clientObjectCollection != null && num2 == 0)
		{
			clientObject.Query.ChildItemQuery.SelectAllProperties();
		}
		queryProcessInfo.FinalProcess();
	}

	internal static ClientQueryableResult<T> Retrieve<T>(ClientQueryable<T> clientQueryable) where T : ClientObject
	{
		Expression expression = clientQueryable.Expression;
		ClientQueryableResult<T> clientQueryableResult = new ClientQueryableResult<T>();
		ClientObject rootClientObjectForClientQueryableExpression = GetRootClientObjectForClientQueryableExpression(expression);
		if (rootClientObjectForClientQueryableExpression == null)
		{
			throw new InvalidQueryExpressionException();
		}
		ClientQueryInternal clientQueryInternal = new ClientQueryInternal(rootClientObjectForClientQueryableExpression, null, subQuery: false, null);
		rootClientObjectForClientQueryableExpression.Context.AddQueryIdAndResultObject(clientQueryInternal.Id, clientQueryableResult);
		rootClientObjectForClientQueryableExpression.Context.AddQuery(clientQueryInternal);
		QueryProcessInfo queryProcessInfo = new QueryProcessInfo();
		QueryMethodAggregator queryMethodAggregator = new QueryMethodAggregator(expression);
		ProcessQueryExpression(clientQueryInternal, rootClientObjectForClientQueryableExpression, expression, leaf: false, queryProcessInfo, queryMethodAggregator);
		queryMethodAggregator.Check();
		if (queryMethodAggregator.Include == 0)
		{
			clientQueryInternal.ChildItemQuery.SelectAllProperties();
		}
		queryProcessInfo.FinalProcess();
		return clientQueryableResult;
	}

	private static ClientObject GetRootClientObjectForClientQueryableExpression(Expression exp)
	{
		ClientObject clientObject = null;
		switch (exp.NodeType)
		{
		case ExpressionType.Call:
		{
			MethodCallExpression methodCallExpression = (MethodCallExpression)exp;
			if (methodCallExpression.Object != null)
			{
				clientObject = GetRootClientObjectForClientQueryableExpression(methodCallExpression.Object);
				break;
			}
			if (methodCallExpression.Arguments.Count > 0)
			{
				clientObject = GetRootClientObjectForClientQueryableExpression(methodCallExpression.Arguments[0]);
				break;
			}
			throw CreateInvalidQueryExpressionException(methodCallExpression);
		}
		case ExpressionType.Constant:
		{
			ConstantExpression constantExpression = (ConstantExpression)exp;
			clientObject = constantExpression.Value as ClientObject;
			if (clientObject == null)
			{
				throw CreateInvalidQueryExpressionException(exp);
			}
			break;
		}
		}
		return clientObject;
	}

	private static ClientQueryInternal ProcessQueryExpression(ClientQueryInternal rootQuery, ClientObject rootClientObject, Expression exp, bool leaf, QueryProcessInfo queryInfo, QueryMethodAggregator aggregator)
	{
		ClientQueryInternal clientQueryInternal = null;
		switch (exp.NodeType)
		{
		case ExpressionType.MemberAccess:
			return ProcessMemberAccessQueryExpression(rootQuery, rootClientObject, (MemberExpression)exp, leaf, queryInfo, aggregator);
		case ExpressionType.Call:
			return ProcessMethodCallQueryExpression(rootQuery, rootClientObject, (MethodCallExpression)exp, leaf, queryInfo, aggregator);
		case ExpressionType.Parameter:
			return rootQuery;
		case ExpressionType.Constant:
		{
			ConstantExpression constantExpression = (ConstantExpression)exp;
			if (constantExpression.Value == rootClientObject)
			{
				return rootQuery;
			}
			throw CreateInvalidQueryExpressionException(exp);
		}
		case ExpressionType.Convert:
		case ExpressionType.ConvertChecked:
		{
			UnaryExpression unaryExpression = (UnaryExpression)exp;
			return ProcessQueryExpression(rootQuery, rootClientObject, unaryExpression.Operand, leaf, queryInfo, aggregator);
		}
		default:
			throw CreateInvalidQueryExpressionException(exp);
		}
	}

	private static ClientQueryInternal ProcessMemberAccessQueryExpression(ClientQueryInternal rootQuery, ClientObject rootClientObject, MemberExpression exp, bool leaf, QueryProcessInfo queryInfo, QueryMethodAggregator aggregator)
	{
		ClientQueryInternal clientQueryInternal = null;
		if (exp.Member.MemberType == MemberTypes.Property && exp.Member.GetCustomAttributes(typeof(RemoteAttribute), inherit: false).Length > 0)
		{
			ClientQueryInternal clientQueryInternal2 = ProcessQueryExpression(rootQuery, rootClientObject, exp.Expression, leaf: false, queryInfo, aggregator);
			aggregator.Member++;
			if (clientQueryInternal2 == null)
			{
				throw new InvalidQueryExpressionException();
			}
			if (typeof(ClientObject).IsAssignableFrom(exp.Type))
			{
				clientQueryInternal = clientQueryInternal2.GetSubQuery(exp.Member.Name);
				if (clientQueryInternal == null)
				{
					clientQueryInternal = new ClientQueryInternal(null, exp.Member.Name, subQuery: true, clientQueryInternal2);
					clientQueryInternal2.SelectSubQuery(clientQueryInternal);
				}
				if (leaf)
				{
					clientQueryInternal2.SelectWithAll(exp.Member.Name);
				}
			}
			else
			{
				clientQueryInternal2.Select(exp.Member.Name);
				clientQueryInternal = null;
			}
			return clientQueryInternal;
		}
		throw CreateInvalidQueryExpressionException(exp);
	}

	private static ClientQueryInternal ProcessMethodCallQueryExpression(ClientQueryInternal rootQuery, ClientObject rootClientObject, MethodCallExpression exp, bool leaf, QueryProcessInfo queryInfo, QueryMethodAggregator aggregator)
	{
		if (exp.Method.IsGenericMethod && (exp.Method.DeclaringType == typeof(Enumerable) || exp.Method.DeclaringType == typeof(Queryable)))
		{
			return ProcessClientQueryableMethodCallQueryExpression(rootQuery, rootClientObject, exp, leaf, queryInfo, aggregator);
		}
		if (exp.Method.IsGenericMethod && exp.Method.DeclaringType == typeof(ClientObjectQueryableExtension) && (exp.Method.Name == "Include" || exp.Method.Name == "IncludeWithDefaultProperties"))
		{
			if (exp.Arguments.Count != 2)
			{
				throw CreateInvalidQueryExpressionException(exp);
			}
			IEnumerable<Expression> enumerable = null;
			if (!(exp.Arguments[1] is NewArrayExpression newArrayExpression))
			{
				Expression expression = ExpressionEvaluator.PartialEvaluate(exp.Arguments[1], ExpectConstantExpression_CanExpressionBeEvaluated);
				if (expression.NodeType == ExpressionType.Constant)
				{
					ConstantExpression constantExpression = (ConstantExpression)expression;
					enumerable = constantExpression.Value as IEnumerable<Expression>;
				}
				if (enumerable == null)
				{
					throw CreateInvalidQueryExpressionException(exp);
				}
			}
			else
			{
				enumerable = newArrayExpression.Expressions;
			}
			ClientQueryInternal clientQueryInternal = ProcessQueryExpression(rootQuery, rootClientObject, exp.Arguments[0], leaf: false, queryInfo, aggregator);
			aggregator.Include++;
			if (clientQueryInternal == null)
			{
				throw CreateInvalidQueryExpressionException(exp);
			}
			queryInfo.ByInclude[clientQueryInternal.ChildItemQuery.Id] = clientQueryInternal.ChildItemQuery;
			ClientQueryInternal childItemQuery = clientQueryInternal.ChildItemQuery;
			if (exp.Method.Name == "IncludeWithDefaultProperties")
			{
				childItemQuery.SelectAllProperties();
			}
			foreach (Expression item in enumerable)
			{
				Expression expression2 = ExpressionUtility.StripQuotes(item);
				LambdaExpression lambdaExpression = expression2 as LambdaExpression;
				if (lambdaExpression == null)
				{
					expression2 = ExpressionEvaluator.PartialEvaluate(expression2, ExpectConstantExpression_CanExpressionBeEvaluated);
					if (expression2 is ConstantExpression constantExpression2)
					{
						lambdaExpression = constantExpression2.Value as LambdaExpression;
					}
					if (lambdaExpression == null)
					{
						throw CreateInvalidQueryExpressionException(expression2);
					}
				}
				Expression body = lambdaExpression.Body;
				body = ExpressionUtility.StripConverts(body);
				QueryMethodAggregator queryMethodAggregator = new QueryMethodAggregator(item);
				ProcessQueryExpression(childItemQuery, null, body, leaf: true, queryInfo, queryMethodAggregator);
				queryMethodAggregator.Check();
			}
			return clientQueryInternal;
		}
		if (ExpressionUtility.IsGetFieldValueMethod(exp.Method))
		{
			ClientQueryInternal clientQueryInternal2 = ProcessQueryExpression(rootQuery, rootClientObject, exp.Object, leaf: false, queryInfo, aggregator);
			aggregator.Member++;
			if (clientQueryInternal2 == null)
			{
				throw CreateInvalidQueryExpressionException(exp);
			}
			Expression exp2 = exp.Arguments[0];
			exp2 = ExpressionEvaluator.PartialEvaluate(exp2, ExpectConstantExpression_CanExpressionBeEvaluated);
			if (exp2.NodeType != ExpressionType.Constant || exp2.Type != typeof(string))
			{
				throw CreateInvalidQueryExpressionException(exp);
			}
			ConstantExpression constantExpression3 = (ConstantExpression)exp2;
			clientQueryInternal2.Select((string)constantExpression3.Value);
			return null;
		}
		throw CreateInvalidQueryExpressionException(exp);
	}

	private static ClientQueryInternal ProcessClientQueryableMethodCallQueryExpression(ClientQueryInternal rootQuery, ClientObject rootClientObject, MethodCallExpression exp, bool leaf, QueryProcessInfo queryInfo, QueryMethodAggregator aggregator)
	{
		ClientQueryInternal result;
		switch (exp.Method.Name)
		{
		case "Where":
		case "OrderBy":
		case "OrderByDescending":
		case "ThenBy":
		case "ThenByDescending":
		{
			ClientQueryInternal clientQueryInternal2 = ProcessQueryExpression(rootQuery, rootClientObject, exp.Arguments[0], leaf, queryInfo, aggregator);
			switch (exp.Method.Name)
			{
			case "Where":
				aggregator.Where++;
				break;
			case "OrderBy":
				aggregator.OrderBy++;
				break;
			case "OrderByDescending":
				aggregator.OrderByDescending++;
				break;
			}
			Expression expression = ExpressionUtility.StripQuotes(exp.Arguments[1]);
			if (!(expression is LambdaExpression childItemFilterExpression))
			{
				throw CreateInvalidQueryExpressionException(exp);
			}
			ChunkStringBuilder chunkStringBuilder2 = new ChunkStringBuilder();
			XmlWriter xmlWriter2 = chunkStringBuilder2.CreateXmlWriter();
			switch (exp.Method.Name)
			{
			case "Where":
				xmlWriter2.WriteStartElement("Where");
				break;
			case "OrderBy":
				xmlWriter2.WriteStartElement("OrderBy");
				break;
			case "OrderByDescending":
				xmlWriter2.WriteStartElement("OrderByDescending");
				break;
			case "ThenBy":
				xmlWriter2.WriteStartElement("ThenBy");
				break;
			case "ThenByDescending":
				xmlWriter2.WriteStartElement("ThenByDescending");
				break;
			default:
				throw CreateInvalidQueryExpressionException(exp);
			}
			ClientQueryInternal.WriteFilterExpressionToXml(xmlWriter2, clientQueryInternal2.ChildItemQuery.ChildItemExpressionSerializationContext, childItemFilterExpression);
			xmlWriter2.WriteStartElement("Object");
			ChunkStringBuilder value2 = null;
			if (queryInfo.Expression.TryGetValue(clientQueryInternal2.ChildItemQuery, out value2))
			{
				value2.WriteContentAsRawXml(xmlWriter2);
			}
			else
			{
				xmlWriter2.WriteStartElement("QueryableObject");
				xmlWriter2.WriteEndElement();
			}
			xmlWriter2.WriteEndElement();
			xmlWriter2.WriteEndElement();
			xmlWriter2.Close();
			queryInfo.Expression[clientQueryInternal2.ChildItemQuery] = chunkStringBuilder2;
			result = clientQueryInternal2;
			break;
		}
		case "Select":
		{
			CheckSelectExpression(exp);
			ClientQueryInternal clientQueryInternal3 = ProcessQueryExpression(rootQuery, rootClientObject, exp.Arguments[0], leaf, queryInfo, aggregator);
			aggregator.Select++;
			result = clientQueryInternal3;
			queryInfo.BySelect[clientQueryInternal3.ChildItemQuery.Id] = clientQueryInternal3.ChildItemQuery;
			break;
		}
		case "Take":
		{
			ClientQueryInternal clientQueryInternal4 = ProcessQueryExpression(rootQuery, rootClientObject, exp.Arguments[0], leaf, queryInfo, aggregator);
			aggregator.Take++;
			Expression exp2 = exp.Arguments[1];
			exp2 = ExpressionEvaluator.PartialEvaluate(exp2, ExpectConstantExpression_CanExpressionBeEvaluated);
			if (exp2.NodeType != ExpressionType.Constant || exp2.Type != typeof(int))
			{
				throw CreateInvalidQueryExpressionException(exp);
			}
			ConstantExpression constantExpression = (ConstantExpression)exp2;
			int num = (int)constantExpression.Value;
			if (num < 0)
			{
				throw CreateInvalidQueryExpressionException(exp);
			}
			ChunkStringBuilder chunkStringBuilder3 = new ChunkStringBuilder();
			XmlWriter xmlWriter3 = chunkStringBuilder3.CreateXmlWriter();
			xmlWriter3.WriteStartElement("Take");
			xmlWriter3.WriteAttributeString("Count", num.ToString(CultureInfo.InvariantCulture));
			ChunkStringBuilder value3 = null;
			if (queryInfo.Expression.TryGetValue(clientQueryInternal4.ChildItemQuery, out value3))
			{
				value3.WriteContentAsRawXml(xmlWriter3);
			}
			else
			{
				xmlWriter3.WriteStartElement("QueryableObject");
				xmlWriter3.WriteEndElement();
			}
			xmlWriter3.WriteEndElement();
			xmlWriter3.Close();
			queryInfo.Expression[clientQueryInternal4.ChildItemQuery] = chunkStringBuilder3;
			result = clientQueryInternal4;
			break;
		}
		case "OfType":
		{
			ClientQueryInternal clientQueryInternal = ProcessQueryExpression(rootQuery, rootClientObject, exp.Arguments[0], leaf, queryInfo, aggregator);
			if (!exp.Method.IsGenericMethod || exp.Method.ContainsGenericParameters)
			{
				throw new InvalidQueryExpressionException(Resources.GetString("NotSupportedQueryExpressionWithExpressionValue", exp.ToString()));
			}
			Type[] genericArguments = exp.Method.GetGenericArguments();
			if (genericArguments == null || genericArguments.Length != 1)
			{
				throw new InvalidQueryExpressionException(Resources.GetString("NotSupportedQueryExpressionWithExpressionValue", exp.ToString()));
			}
			string typeName = null;
			string typeId = null;
			DataConvert.GetTypeNameOrTypeId(genericArguments[0], out typeName, out typeId);
			if (string.IsNullOrEmpty(typeName) && string.IsNullOrEmpty(typeId))
			{
				throw new InvalidQueryExpressionException(Resources.GetString("NotSupportedQueryExpressionWithExpressionValue", exp.ToString()));
			}
			ChunkStringBuilder chunkStringBuilder = new ChunkStringBuilder();
			XmlWriter xmlWriter = chunkStringBuilder.CreateXmlWriter();
			xmlWriter.WriteStartElement("OfType");
			if (!string.IsNullOrEmpty(typeName))
			{
				xmlWriter.WriteAttributeString("Type", typeName);
			}
			else
			{
				xmlWriter.WriteAttributeString("TypeId", typeId);
			}
			ChunkStringBuilder value = null;
			if (queryInfo.Expression.TryGetValue(clientQueryInternal.ChildItemQuery, out value))
			{
				value.WriteContentAsRawXml(xmlWriter);
			}
			else
			{
				xmlWriter.WriteStartElement("QueryableObject");
				xmlWriter.WriteEndElement();
			}
			xmlWriter.WriteEndElement();
			xmlWriter.Close();
			queryInfo.Expression[clientQueryInternal.ChildItemQuery] = chunkStringBuilder;
			result = clientQueryInternal;
			break;
		}
		default:
			throw CreateInvalidQueryExpressionException(exp);
		}
		return result;
	}

	private static void CheckSelectExpression(MethodCallExpression exp)
	{
		if (exp.Arguments.Count != 2)
		{
			throw CreateInvalidQueryExpressionException(exp);
		}
		Expression expression = ExpressionUtility.StripQuotes(exp.Arguments[1]);
		if (!(expression is LambdaExpression lambdaExpression) || lambdaExpression.Parameters.Count != 1)
		{
			throw CreateInvalidQueryExpressionException(exp);
		}
		Expression expression2 = ExpressionUtility.StripConverts(ExpressionUtility.StripQuotes(lambdaExpression.Body));
		if (!(expression2 is ParameterExpression parameterExpression) || parameterExpression.Name != lambdaExpression.Parameters[0].Name)
		{
			throw CreateInvalidQueryExpressionException(exp);
		}
	}

	private static bool ExpectConstantExpression_CanExpressionBeEvaluated(Expression exp)
	{
		if (exp == null)
		{
			return true;
		}
		if (exp.NodeType == ExpressionType.MemberAccess)
		{
			MemberExpression memberExpression = (MemberExpression)exp;
			if (!Attribute.IsDefined(memberExpression.Member, typeof(RemoteAttribute)) && !Attribute.IsDefined(memberExpression.Member, typeof(PseudoRemoteAttribute)))
			{
				return true;
			}
		}
		if (exp.NodeType == ExpressionType.Constant || exp.NodeType == ExpressionType.Convert || exp.NodeType == ExpressionType.ConvertChecked)
		{
			return true;
		}
		return false;
	}

	private static InvalidQueryExpressionException CreateInvalidQueryExpressionException(Expression exp)
	{
		if (exp == null)
		{
			return new InvalidQueryExpressionException();
		}
		return new InvalidQueryExpressionException(Resources.GetString("NotSupportedQueryExpressionWithExpressionValue", exp.ToString()));
	}
}
