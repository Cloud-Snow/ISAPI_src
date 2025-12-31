using System;
using System.Collections.Generic;
using System.Linq.Expressions;

namespace Microsoft.SharePoint.Client;

internal static class ExpressionEvaluator
{
	private class SubtreeEvaluator : ExpressionVisitor
	{
		private Dictionary<Expression, object> m_candidates;

		internal SubtreeEvaluator(Dictionary<Expression, object> candidates)
		{
			m_candidates = candidates;
		}

		public Expression Evaluate(Expression exp)
		{
			return Visit(exp);
		}

		public override Expression Visit(Expression expr)
		{
			if (expr == null)
			{
				return null;
			}
			if (m_candidates.ContainsKey(expr))
			{
				return EvaluateToConstant(expr);
			}
			return base.Visit(expr);
		}

		private static Expression EvaluateToConstant(Expression exp)
		{
			if (exp.NodeType == ExpressionType.Constant)
			{
				return exp;
			}
			Delegate obj = Expression.Lambda(exp).Compile();
			object value = obj.DynamicInvoke();
			return Expression.Constant(value, exp.Type);
		}
	}

	private class Nominator : ExpressionVisitor
	{
		private Func<Expression, bool> m_fnCanBeEvaluated;

		private bool m_canBeEvaluated;

		private Dictionary<Expression, object> m_candidates;

		internal Nominator(Func<Expression, bool> fnCanBeEvaluated)
		{
			m_fnCanBeEvaluated = fnCanBeEvaluated;
		}

		internal Dictionary<Expression, object> Nominate(Expression exp)
		{
			m_candidates = new Dictionary<Expression, object>();
			m_canBeEvaluated = true;
			Visit(exp);
			return m_candidates;
		}

		public override Expression Visit(Expression expr)
		{
			if (expr != null)
			{
				bool canBeEvaluated = m_canBeEvaluated;
				m_canBeEvaluated = true;
				base.Visit(expr);
				if (m_canBeEvaluated)
				{
					if (m_fnCanBeEvaluated(expr))
					{
						m_candidates[expr] = null;
					}
					else
					{
						m_canBeEvaluated = false;
					}
				}
				m_canBeEvaluated &= canBeEvaluated;
			}
			return expr;
		}
	}

	public static Expression PartialEvaluate(Expression exp, Func<Expression, bool> fnCanBeEvaluated)
	{
		Nominator nominator = new Nominator(fnCanBeEvaluated);
		Dictionary<Expression, object> candidates = nominator.Nominate(exp);
		SubtreeEvaluator subtreeEvaluator = new SubtreeEvaluator(candidates);
		return subtreeEvaluator.Evaluate(exp);
	}
}
