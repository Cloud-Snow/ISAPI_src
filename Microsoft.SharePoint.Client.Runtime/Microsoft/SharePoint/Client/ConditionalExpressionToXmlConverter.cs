using System;
using System.Collections.Generic;
using System.Linq.Expressions;
using System.Reflection;
using System.Xml;

namespace Microsoft.SharePoint.Client;

internal class ConditionalExpressionToXmlConverter
{
	private class NotSupportedExpressionChecker : ExpressionVisitor
	{
		private Dictionary<string, Type> m_allowedParameters;

		public NotSupportedExpressionChecker(Dictionary<string, Type> allowedParameters)
		{
			m_allowedParameters = allowedParameters;
		}

		public override Expression VisitMemberAccess(MemberExpression m)
		{
			if (!Attribute.IsDefined(m.Member, typeof(RemoteAttribute)) && !Attribute.IsDefined(m.Member, typeof(PseudoRemoteAttribute)) && m.Expression != null)
			{
				bool flag = false;
				if (m.Member.MemberType == MemberTypes.Property && typeof(ClientRuntimeContext).IsAssignableFrom(m.Expression.Type) && typeof(ClientObject).IsAssignableFrom(m.Type))
				{
					flag = true;
				}
				else if (IsClientResultValueExpression(m))
				{
					flag = true;
				}
				else if (IsServerObjectIsNullValue(m))
				{
					flag = true;
				}
				else if (m.Member.MemberType == MemberTypes.Field)
				{
					flag = true;
				}
				if (!flag)
				{
					throw new ClientRequestException(Resources.GetString("NotSupportedMemberInExpression", m.Member.Name));
				}
			}
			return base.VisitMemberAccess(m);
		}

		public override Expression VisitMethodCall(MethodCallExpression m)
		{
			if (!Attribute.IsDefined(m.Method, typeof(RemoteAttribute)) && !Attribute.IsDefined(m.Method, typeof(PseudoRemoteAttribute)))
			{
				throw new ClientRequestException(Resources.GetString("NotSupportedMemberInExpression", m.Method.Name));
			}
			return base.VisitMethodCall(m);
		}

		public override Expression VisitParameter(ParameterExpression p)
		{
			if (m_allowedParameters == null || !m_allowedParameters.ContainsKey(p.Name) || m_allowedParameters[p.Name] != p.Type)
			{
				throw new ClientRequestException(Resources.GetString("NotSupportedExpression", p.ToString()));
			}
			return base.VisitParameter(p);
		}
	}

	private static Dictionary<ExpressionType, string> s_opNames;

	private Expression m_condition;

	private XmlWriter m_writer;

	private SerializationContext m_serializationContext;

	private Dictionary<string, Type> m_allowedParameters;

	static ConditionalExpressionToXmlConverter()
	{
		s_opNames = new Dictionary<ExpressionType, string>();
		s_opNames[ExpressionType.GreaterThan] = "GT";
		s_opNames[ExpressionType.LessThan] = "LT";
		s_opNames[ExpressionType.Equal] = "EQ";
		s_opNames[ExpressionType.NotEqual] = "NE";
		s_opNames[ExpressionType.GreaterThanOrEqual] = "GE";
		s_opNames[ExpressionType.LessThanOrEqual] = "LE";
		s_opNames[ExpressionType.AndAlso] = "AND";
		s_opNames[ExpressionType.OrElse] = "OR";
		s_opNames[ExpressionType.Not] = "NOT";
	}

	public ConditionalExpressionToXmlConverter(Expression condition, XmlWriter writer, Dictionary<string, Type> allowedParameters, SerializationContext serializationContext)
	{
		m_condition = condition;
		m_writer = writer;
		m_allowedParameters = allowedParameters;
		m_serializationContext = serializationContext;
	}

	public void Convert()
	{
		Expression condition = m_condition;
		NotSupportedExpressionChecker notSupportedExpressionChecker = new NotSupportedExpressionChecker(m_allowedParameters);
		condition = notSupportedExpressionChecker.Visit(condition);
		condition = ExpressionEvaluator.PartialEvaluate(condition, CanBeEvaluated);
		Write(condition);
	}

	private static bool CanBeEvaluated(Expression exp)
	{
		if (exp == null)
		{
			return true;
		}
		bool result = true;
		if (exp.NodeType == ExpressionType.MemberAccess)
		{
			MemberExpression memberExpression = (MemberExpression)exp;
			if (Attribute.IsDefined(memberExpression.Member, typeof(RemoteAttribute)) || Attribute.IsDefined(memberExpression.Member, typeof(PseudoRemoteAttribute)))
			{
				result = false;
			}
			else if (IsClientResultValueExpression(memberExpression) || IsServerObjectIsNullValue(memberExpression))
			{
				result = false;
			}
		}
		else if (exp.NodeType == ExpressionType.Call)
		{
			MethodCallExpression methodCallExpression = (MethodCallExpression)exp;
			if (Attribute.IsDefined(methodCallExpression.Method, typeof(RemoteAttribute)) || Attribute.IsDefined(methodCallExpression.Method, typeof(PseudoRemoteAttribute)))
			{
				result = false;
			}
		}
		else if (exp.NodeType == ExpressionType.Parameter)
		{
			result = false;
		}
		return result;
	}

	private void Write(Expression exp)
	{
		switch (exp.NodeType)
		{
		case ExpressionType.AndAlso:
		case ExpressionType.GreaterThan:
		case ExpressionType.GreaterThanOrEqual:
		case ExpressionType.LessThan:
		case ExpressionType.LessThanOrEqual:
		case ExpressionType.OrElse:
		{
			BinaryExpression binaryExpression2 = (BinaryExpression)exp;
			m_writer.WriteStartElement(s_opNames[exp.NodeType]);
			Write(binaryExpression2.Left);
			Write(binaryExpression2.Right);
			m_writer.WriteEndElement();
			break;
		}
		case ExpressionType.Equal:
		case ExpressionType.NotEqual:
		{
			BinaryExpression binaryExpression = (BinaryExpression)exp;
			if (IsNullExpression(binaryExpression.Left) || IsNullExpression(binaryExpression.Right) || (IsSupportedEqualType(binaryExpression.Right.Type) && IsSupportedEqualType(binaryExpression.Left.Type)))
			{
				m_writer.WriteStartElement(s_opNames[exp.NodeType]);
				Write(binaryExpression.Left);
				Write(binaryExpression.Right);
				m_writer.WriteEndElement();
				break;
			}
			throw new ClientRequestException(Resources.GetString("NotSupportedExpression", m_condition.ToString()));
		}
		case ExpressionType.Not:
		{
			m_writer.WriteStartElement(s_opNames[exp.NodeType]);
			UnaryExpression unaryExpression2 = (UnaryExpression)exp;
			Write(unaryExpression2.Operand);
			m_writer.WriteEndElement();
			break;
		}
		case ExpressionType.TypeIs:
		{
			TypeBinaryExpression typeBinaryExpression = (TypeBinaryExpression)exp;
			string typeName2 = null;
			string typeId2 = null;
			DataConvert.GetTypeNameOrTypeId(typeBinaryExpression.TypeOperand, out typeName2, out typeId2);
			if (string.IsNullOrEmpty(typeName2) && string.IsNullOrEmpty(typeId2))
			{
				throw new ClientRequestException(Resources.GetString("NotSupportedExpression", m_condition.ToString()));
			}
			m_writer.WriteStartElement("ExpressionTypeIs");
			if (!string.IsNullOrEmpty(typeName2))
			{
				m_writer.WriteAttributeString("Type", typeName2);
			}
			if (!string.IsNullOrEmpty(typeId2))
			{
				m_writer.WriteAttributeString("TypeId", typeId2);
			}
			Write(typeBinaryExpression.Expression);
			m_writer.WriteEndElement();
			break;
		}
		case ExpressionType.Convert:
		case ExpressionType.ConvertChecked:
		{
			UnaryExpression unaryExpression = (UnaryExpression)exp;
			string typeName = null;
			string typeId = null;
			DataConvert.GetTypeNameOrTypeId(unaryExpression.Type, out typeName, out typeId);
			if (!string.IsNullOrEmpty(typeName))
			{
				m_writer.WriteStartElement("ExpressionConvert");
				m_writer.WriteAttributeString("Type", typeName);
				Write(unaryExpression.Operand);
				m_writer.WriteEndElement();
				break;
			}
			if (!string.IsNullOrEmpty(typeId))
			{
				if (m_serializationContext.Context.RequestSchemaVersion >= ClientSchemaVersions.Version15)
				{
					m_writer.WriteStartElement("ExpressionConvert");
					m_writer.WriteAttributeString("TypeId", typeId);
					Write(unaryExpression.Operand);
					m_writer.WriteEndElement();
				}
				else
				{
					Write(unaryExpression.Operand);
				}
				break;
			}
			throw new ClientRequestException(Resources.GetString("NotSupportedExpression", m_condition.ToString()));
		}
		case ExpressionType.MemberAccess:
		{
			MemberExpression memberExpression = (MemberExpression)exp;
			if (memberExpression.Member is PropertyInfo)
			{
				if (IsClientResultValueExpression(memberExpression))
				{
					Write(memberExpression.Expression);
				}
				else if (IsServerObjectIsNullValue(memberExpression))
				{
					Write(memberExpression.Expression);
				}
				else if (memberExpression.Expression == null)
				{
					m_writer.WriteStartElement("ExpressionStaticProperty");
					string serverTypeId2 = GetServerTypeId(memberExpression.Member.DeclaringType);
					if (string.IsNullOrEmpty(serverTypeId2))
					{
						throw new ClientRequestException(Resources.GetString("NotSupportedExpression", m_condition.ToString()));
					}
					m_writer.WriteAttributeString("TypeId", serverTypeId2);
					m_writer.WriteAttributeString("Name", GetMemberName(memberExpression.Member));
					m_writer.WriteEndElement();
				}
				else
				{
					m_writer.WriteStartElement("ExpressionProperty");
					m_writer.WriteAttributeString("Name", GetMemberName(memberExpression.Member));
					Write(memberExpression.Expression);
					m_writer.WriteEndElement();
				}
				break;
			}
			throw new ClientRequestException(Resources.GetString("NotSupportedExpression", m_condition.ToString()));
		}
		case ExpressionType.Call:
		{
			MethodCallExpression methodCallExpression = (MethodCallExpression)exp;
			bool flag = false;
			if (methodCallExpression.Object == null)
			{
				flag = true;
				m_writer.WriteStartElement("ExpressionStaticMethod");
				string serverTypeId = GetServerTypeId(methodCallExpression.Method.DeclaringType);
				if (string.IsNullOrEmpty(serverTypeId))
				{
					throw new ClientRequestException(Resources.GetString("NotSupportedExpression", m_condition.ToString()));
				}
				m_writer.WriteAttributeString("TypeId", serverTypeId);
				m_writer.WriteAttributeString("Name", GetMemberName(methodCallExpression.Method));
			}
			else
			{
				m_writer.WriteStartElement("ExpressionMethod");
				m_writer.WriteAttributeString("Name", GetMemberName(methodCallExpression.Method));
				Write(methodCallExpression.Object);
			}
			m_writer.WriteStartElement("Parameters");
			foreach (Expression argument in methodCallExpression.Arguments)
			{
				if (flag)
				{
					flag = false;
				}
				else
				{
					Write(argument);
				}
			}
			m_writer.WriteEndElement();
			m_writer.WriteEndElement();
			break;
		}
		case ExpressionType.Constant:
		{
			ConstantExpression constantExpression = (ConstantExpression)exp;
			object value = constantExpression.Value;
			if (value == null || value is ClientObject || value is ClientValueObject || value.GetType().IsPrimitive || value.GetType().IsEnum || value.GetType() == typeof(Guid) || value.GetType() == typeof(DateTime) || value.GetType() == typeof(string))
			{
				m_writer.WriteStartElement("ExpressionConstant");
				DataConvert.WriteValueToXmlElement(m_writer, value, m_serializationContext);
				m_writer.WriteEndElement();
				break;
			}
			throw new ClientRequestException(Resources.GetString("NotSupportedExpression", m_condition.ToString()));
		}
		case ExpressionType.Parameter:
		{
			ParameterExpression parameterExpression = (ParameterExpression)exp;
			m_writer.WriteStartElement("ExpressionParameter");
			m_writer.WriteAttributeString("Name", parameterExpression.Name);
			m_writer.WriteEndElement();
			break;
		}
		default:
			throw new ClientRequestException(Resources.GetString("NotSupportedExpression", m_condition.ToString()));
		}
	}

	private static bool IsSupportedEqualType(Type type)
	{
		if (!type.IsPrimitive && !type.IsEnum && !(type == typeof(Guid)) && !(type == typeof(DateTime)))
		{
			return type == typeof(string);
		}
		return true;
	}

	private static bool IsNullExpression(Expression exp)
	{
		if (exp.NodeType == ExpressionType.Constant)
		{
			ConstantExpression constantExpression = (ConstantExpression)exp;
			return constantExpression.Value == null;
		}
		if (exp.NodeType == ExpressionType.Convert || exp.NodeType == ExpressionType.ConvertChecked)
		{
			UnaryExpression unaryExpression = (UnaryExpression)exp;
			return IsNullExpression(unaryExpression.Operand);
		}
		return false;
	}

	private static string GetMemberName(MemberInfo m)
	{
		RemoteAttribute remoteAttribute = (RemoteAttribute)Attribute.GetCustomAttribute(m, typeof(RemoteAttribute));
		if (remoteAttribute != null && !string.IsNullOrEmpty(remoteAttribute.Name))
		{
			return remoteAttribute.Name;
		}
		PseudoRemoteAttribute pseudoRemoteAttribute = (PseudoRemoteAttribute)Attribute.GetCustomAttribute(m, typeof(PseudoRemoteAttribute));
		if (pseudoRemoteAttribute != null && !string.IsNullOrEmpty(pseudoRemoteAttribute.Name))
		{
			return pseudoRemoteAttribute.Name;
		}
		return m.Name;
	}

	private static string GetServerTypeId(Type type)
	{
		return ((ScriptTypeAttribute)Attribute.GetCustomAttribute(type, typeof(ScriptTypeAttribute)))?.ServerTypeId;
	}

	private static bool IsClientResultValueExpression(MemberExpression memExp)
	{
		if (memExp.Expression != null && memExp.Expression.Type.IsGenericType && (memExp.Expression.Type.GetGenericTypeDefinition() == typeof(ClientResult<bool>).GetGenericTypeDefinition() || memExp.Expression.Type.GetGenericTypeDefinition() == typeof(ClientArrayResult<bool>).GetGenericTypeDefinition()) && memExp.Member != null)
		{
			return memExp.Member.Name == "Value";
		}
		return false;
	}

	private static bool IsServerObjectIsNullValue(MemberExpression memExp)
	{
		if (memExp.Expression != null && memExp.Expression.Type == typeof(bool?) && memExp.Member != null && memExp.Member.Name == "Value" && memExp.Expression.NodeType == ExpressionType.MemberAccess)
		{
			MemberExpression memberExpression = (MemberExpression)memExp.Expression;
			if (memberExpression.Expression != null && typeof(ClientObject).IsAssignableFrom(memberExpression.Expression.Type) && memberExpression.Member != null && memberExpression.Member.Name == "ServerObjectIsNull")
			{
				return true;
			}
		}
		return false;
	}
}
