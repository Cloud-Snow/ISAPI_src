using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Formatters.Binary;
using System.Web.UI;

namespace Microsoft.Office.Server.Security;

internal class SafeSerialization
{
	public class AllowList
	{
		public readonly IEnumerable<Type> List;

		public AllowList(IEnumerable<Type> allowList)
		{
			List = allowList;
		}
	}

	public sealed class ValidatingBinder : SerializationBinder
	{
		private HashSet<Type> m_allowList;

		private TypeEncounteredDelegate m_typeEncounteredCallback;

		private bool m_allowAllEnums;

		public ValidatingBinder(AllowList allowList, bool allowAllEnums, TypeEncounteredDelegate typeEncounteredCallback)
		{
			m_allowList = ((allowList != null) ? new HashSet<Type>(allowList.List) : new HashSet<Type>());
			m_allowAllEnums = allowAllEnums;
			m_typeEncounteredCallback = typeEncounteredCallback;
		}

		public override void BindToName(Type serializedType, out string assemblyName, out string typeName)
		{
			throw new NotImplementedException();
		}

		public override Type BindToType(string assemblyName, string typeName)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "{0}, {1}", new object[2] { typeName, assemblyName });
			Type type = Type.GetType(text);
			string text2 = ((type != null) ? type.FullName : text);
			FilterDecision filterDecision = FilterDecision.Deny;
			if (type != null && (m_allowList.Contains(type) || (m_allowAllEnums && type.IsEnum)))
			{
				filterDecision = FilterDecision.Allow;
			}
			if (m_typeEncounteredCallback != null)
			{
				m_typeEncounteredCallback(text2, filterDecision);
			}
			if (filterDecision == FilterDecision.Deny)
			{
				throw new BlockedTypeException(text2);
			}
			return type;
		}
	}

	public enum FilterDecision
	{
		Allow,
		Deny
	}

	public delegate void TypeEncounteredDelegate(string fullName, FilterDecision decision);

	[Serializable]
	public sealed class BlockedTypeException : ApplicationException
	{
		public BlockedTypeException(string message)
			: base(message)
		{
		}

		private BlockedTypeException(SerializationInfo si, StreamingContext sc)
			: base(si, sc)
		{
		}
	}

	public static bool IsSafeBinaryFormatterStreamWithAllowList(Stream serializationStream, IEnumerable<Type> allowList, bool allowAllEnums = false, TypeEncounteredDelegate typeEncounteredCallback = null)
	{
		return IsSafeBinaryFormatterStreamCommon(new ValidatingBinder(new AllowList(allowList), allowAllEnums, typeEncounteredCallback), serializationStream);
	}

	private static bool IsSafeBinaryFormatterStreamCommon(ValidatingBinder binder, Stream serializationStream)
	{
		serializationStream.Seek(0L, SeekOrigin.Current);
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		try
		{
			binaryFormatter.Binder = binder;
			binaryFormatter.Deserialize(serializationStream);
		}
		catch (BlockedTypeException)
		{
			return false;
		}
		finally
		{
			serializationStream.Seek(0L, SeekOrigin.Begin);
		}
		return true;
	}

	public static bool IsSafeObjectStateFormatterStreamWithAllowList(Stream serializationStream, IEnumerable<Type> allowList, bool allowAllEnums = false, TypeEncounteredDelegate typeEncounteredCallback = null)
	{
		return IsSafeObjectStateFormatterStreamCommon(new ValidatingBinder(new AllowList(allowList), allowAllEnums, typeEncounteredCallback), serializationStream);
	}

	private static bool IsSafeObjectStateFormatterStreamCommon(ValidatingBinder binder, Stream serializationStream)
	{
		serializationStream.Seek(0L, SeekOrigin.Current);
		ObjectStateFormatter objectStateFormatter = new ObjectStateFormatter();
		try
		{
			IFormatter formatter = objectStateFormatter;
			if (formatter == null)
			{
				return false;
			}
			formatter.Binder = binder;
			objectStateFormatter.Deserialize(serializationStream);
		}
		catch (BlockedTypeException)
		{
			return false;
		}
		finally
		{
			serializationStream.Seek(0L, SeekOrigin.Begin);
		}
		return true;
	}
}
