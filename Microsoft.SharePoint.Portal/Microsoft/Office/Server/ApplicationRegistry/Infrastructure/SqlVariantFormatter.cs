using System;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using System.Security;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
internal static class SqlVariantFormatter
{
	private static SecurityPermission securityPermission = new SecurityPermission(SecurityPermissionFlag.SerializationFormatter);

	public static object FromSqlVariant(object sqlVariantParameterValue)
	{
		if (!(sqlVariantParameterValue is long) && !(sqlVariantParameterValue is int) && !(sqlVariantParameterValue is short) && !(sqlVariantParameterValue is byte) && !(sqlVariantParameterValue is bool) && !(sqlVariantParameterValue is double) && !(sqlVariantParameterValue is DateTime) && !(sqlVariantParameterValue is decimal) && !(sqlVariantParameterValue is float) && !(sqlVariantParameterValue is string) && !(sqlVariantParameterValue is Guid) && !(sqlVariantParameterValue is byte[]))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_SqlVariantFormatter_cs0), new object[1] { sqlVariantParameterValue.GetType().FullName }));
		}
		if (sqlVariantParameterValue is byte[])
		{
			MemoryStream serializationStream = new MemoryStream((byte[])sqlVariantParameterValue);
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			securityPermission.Assert();
			try
			{
				sqlVariantParameterValue = binaryFormatter.Deserialize(serializationStream);
			}
			finally
			{
				CodeAccessPermission.RevertAssert();
			}
		}
		return sqlVariantParameterValue;
	}

	public static object ToSqlVariant(object objectToBeSavedAsSqlVariant)
	{
		if (!(objectToBeSavedAsSqlVariant is long) && !(objectToBeSavedAsSqlVariant is int) && !(objectToBeSavedAsSqlVariant is short) && !(objectToBeSavedAsSqlVariant is byte) && !(objectToBeSavedAsSqlVariant is bool) && !(objectToBeSavedAsSqlVariant is double) && !(objectToBeSavedAsSqlVariant is DateTime) && !(objectToBeSavedAsSqlVariant is decimal) && !(objectToBeSavedAsSqlVariant is float) && !(objectToBeSavedAsSqlVariant is string) && !(objectToBeSavedAsSqlVariant is ushort) && !(objectToBeSavedAsSqlVariant is uint) && !(objectToBeSavedAsSqlVariant is ulong) && !(objectToBeSavedAsSqlVariant is Guid) && !objectToBeSavedAsSqlVariant.GetType().IsSerializable)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_SqlVariantFormatter_cs1), new object[1] { objectToBeSavedAsSqlVariant.GetType().FullName }));
		}
		if (objectToBeSavedAsSqlVariant is long || objectToBeSavedAsSqlVariant is int || objectToBeSavedAsSqlVariant is short || objectToBeSavedAsSqlVariant is byte || objectToBeSavedAsSqlVariant is bool || objectToBeSavedAsSqlVariant is double || objectToBeSavedAsSqlVariant is DateTime || objectToBeSavedAsSqlVariant is decimal || objectToBeSavedAsSqlVariant is float || objectToBeSavedAsSqlVariant is Guid || objectToBeSavedAsSqlVariant is string)
		{
			return objectToBeSavedAsSqlVariant;
		}
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		MemoryStream memoryStream = new MemoryStream();
		securityPermission.Assert();
		try
		{
			binaryFormatter.Serialize(memoryStream, objectToBeSavedAsSqlVariant);
		}
		finally
		{
			CodeAccessPermission.RevertAssert();
		}
		memoryStream.Close();
		return memoryStream.GetBuffer();
	}
}
