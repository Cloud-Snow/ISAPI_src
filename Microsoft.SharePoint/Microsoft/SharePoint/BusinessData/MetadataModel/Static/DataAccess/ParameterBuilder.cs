using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;

internal class ParameterBuilder : MetadataObjectBuilder
{
	private static Type parameterType = typeof(Parameter);

	private static FieldInfo methodField = parameterType.GetField("method", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo ordinalNumberField = parameterType.GetField("ordinalNumber", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo directionField = parameterType.GetField("direction", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo typeReflectorField = parameterType.GetField("typeReflector", BindingFlags.Instance | BindingFlags.NonPublic);

	internal ParameterBuilder()
	{
	}

	[ReflectionPermission(SecurityAction.Assert, Flags = ReflectionPermissionFlag.MemberAccess)]
	internal override void MaterializeInto(MetadataObject s, MetadataObjectStruct mds)
	{
		ParameterStruct parameterStruct = mds as ParameterStruct;
		base.MaterializeInto(s, parameterStruct);
		if (parameterStruct.MethodId < 1)
		{
			throw new InvalidMetadataObjectException(s, "MethodId", ExceptionHelper.Instance);
		}
		methodField.SetValue(s, Method.GetById(parameterStruct.MethodId, s.MetadataCatalog.MaterializerFactory));
		if (parameterStruct.OrdinalNumber >= 0)
		{
			ordinalNumberField.SetValue(s, parameterStruct.OrdinalNumber);
			directionField.SetValue(s, parameterStruct.Direction);
			Parameter parameter = s as Parameter;
			ITypeReflector typeReflector = DataClassRuntime.Instance.GetSystemUtility(parameter.GetMethod().GetDataClass().GetLobSystem()).DefaultTypeReflector;
			if (typeReflector == null)
			{
				typeReflector = DotNetTypeReflector.Instance;
			}
			typeReflectorField.SetValue(s, typeReflector);
			ULS.SendTraceTag(962998905u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Materialized Parameter fields");
			return;
		}
		throw new InvalidMetadataObjectException(s, "OrdinalNumber", ExceptionHelper.Instance);
	}
}
