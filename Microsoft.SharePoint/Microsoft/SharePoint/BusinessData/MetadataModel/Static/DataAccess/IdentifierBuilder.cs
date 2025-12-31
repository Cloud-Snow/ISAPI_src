using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;

internal class IdentifierBuilder : MetadataObjectBuilder
{
	private static Type identifierType = typeof(Identifier);

	private static FieldInfo entityField = identifierType.GetField("entity", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo identifierTypeField = identifierType.GetField("identifierType", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo ordinalNumberField = identifierType.GetField("ordinalNumber", BindingFlags.Instance | BindingFlags.NonPublic);

	internal IdentifierBuilder()
	{
	}

	[ReflectionPermission(SecurityAction.Assert, Flags = ReflectionPermissionFlag.MemberAccess)]
	internal override void MaterializeInto(MetadataObject mo, MetadataObjectStruct mds)
	{
		IdentifierStruct identifierStruct = mds as IdentifierStruct;
		base.MaterializeInto(mo, identifierStruct);
		if (identifierStruct.EntityId < 1)
		{
			throw new InvalidMetadataObjectException(mo, "EntityId", ExceptionHelper.Instance);
		}
		entityField.SetValue(mo, Entity.GetById(identifierStruct.EntityId, mo.MetadataCatalog.MaterializerFactory));
		try
		{
			Type type = Type.GetType(identifierStruct.TypeName, throwOnError: true);
			identifierTypeField.SetValue(mo, type);
			if (!(type == typeof(short)) && !(type == typeof(int)) && !(type == typeof(long)) && !(type == typeof(ushort)) && !(type == typeof(uint)) && !(type == typeof(ulong)) && !(type == typeof(string)) && !(type == typeof(DateTime)) && !(type == typeof(TimeSpan)) && !(type == typeof(float)) && !(type == typeof(double)) && !(type == typeof(decimal)) && !(type == typeof(char)) && !(type == typeof(byte)) && !(type == typeof(sbyte)) && !(type == typeof(bool)) && !(type == typeof(Guid)))
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Identifier_PrimitivesOnly"), new object[1] { type.FullName }), mo, "IdentifierType", ExceptionHelper.Instance);
			}
		}
		catch (TypeLoadException inner)
		{
			throw new InvalidMetadataObjectException(null, inner, mo, "IdentifierType", ExceptionHelper.Instance);
		}
		catch (FileNotFoundException inner2)
		{
			throw new InvalidMetadataObjectException(null, inner2, mo, "IdentifierType", ExceptionHelper.Instance);
		}
		catch (FileLoadException inner3)
		{
			throw new InvalidMetadataObjectException(null, inner3, mo, "IdentifierType", ExceptionHelper.Instance);
		}
		catch (ArgumentException inner4)
		{
			throw new InvalidMetadataObjectException(null, inner4, mo, "IdentifierType", ExceptionHelper.Instance);
		}
		byte ordinalNumber = identifierStruct.OrdinalNumber;
		if (ordinalNumber >= 0)
		{
			ordinalNumberField.SetValue(mo, ordinalNumber);
			ULS.SendTraceTag(962998894u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Materialized Identifier fields");
			return;
		}
		throw new InvalidMetadataObjectException(mo, "OrdinalNumber", ExceptionHelper.Instance);
	}
}
