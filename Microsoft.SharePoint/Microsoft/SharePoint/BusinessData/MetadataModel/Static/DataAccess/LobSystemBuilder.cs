using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.BusinessData.SystemSpecific.Db;
using Microsoft.SharePoint.BusinessData.SystemSpecific.DotNetAssembly;
using Microsoft.SharePoint.BusinessData.SystemSpecific.OData;
using Microsoft.SharePoint.BusinessData.SystemSpecific.Wcf;
using Microsoft.SharePoint.BusinessData.SystemSpecific.WebService;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;

internal class LobSystemBuilder : MetadataObjectBuilder
{
	private static Type lobSystemType = typeof(LobSystem);

	private static FieldInfo lobSystemTypeField = lobSystemType.GetField("lobSystemType", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo lobSystemUtilityTypeField = lobSystemType.GetField("lobSystemUtilityType", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo lobSystemConnectionManagerTypeField = lobSystemType.GetField("lobSystemConnectionManagerType", BindingFlags.Instance | BindingFlags.NonPublic);

	internal LobSystemBuilder()
	{
	}

	[ReflectionPermission(SecurityAction.Assert, Flags = ReflectionPermissionFlag.MemberAccess)]
	internal override void MaterializeInto(MetadataObject s, MetadataObjectStruct mds)
	{
		LobSystemStruct lobSystemStruct = mds as LobSystemStruct;
		base.MaterializeInto(s, lobSystemStruct);
		SystemType systemType = lobSystemStruct.SystemType;
		lobSystemTypeField.SetValue(s, systemType);
		try
		{
			switch (systemType)
			{
			case SystemType.Database:
				lobSystemUtilityTypeField.SetValue(s, typeof(DbSystemUtility));
				lobSystemConnectionManagerTypeField.SetValue(s, typeof(DbConnectionManager));
				break;
			case SystemType.DotNetAssembly:
				lobSystemUtilityTypeField.SetValue(s, typeof(DotNetAssemblySystemUtility));
				lobSystemConnectionManagerTypeField.SetValue(s, typeof(DotNetAssemblyConnectionManager));
				break;
			case SystemType.Wcf:
				lobSystemUtilityTypeField.SetValue(s, typeof(WcfSystemUtility));
				lobSystemConnectionManagerTypeField.SetValue(s, typeof(WcfConnectionManager));
				break;
			case SystemType.OData:
				lobSystemUtilityTypeField.SetValue(s, typeof(ODataSystemUtility));
				lobSystemConnectionManagerTypeField.SetValue(s, typeof(ODataConnectionManager));
				break;
			case SystemType.WebService:
				lobSystemUtilityTypeField.SetValue(s, typeof(WebServiceSystemUtility));
				lobSystemConnectionManagerTypeField.SetValue(s, typeof(WebServiceConnectionManager));
				break;
			case SystemType.Custom:
			{
				object value = null;
				if (!s.GetProperties().TryGetValue("SystemUtilityTypeName", out value))
				{
					throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_MissingCustomSystemUtilityTypeNameProperty"), new object[1] { s.Name }));
				}
				string text = value as string;
				if (string.IsNullOrEmpty(text))
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_InvalidCustomSystemUtilityTypeNameProperty"), new object[1] { s.Name }));
				}
				lobSystemUtilityTypeField.SetValue(s, Type.GetType(text, throwOnError: true));
				lobSystemConnectionManagerTypeField.SetValue(s, typeof(NullConnectionManager));
				break;
			}
			case (SystemType)3:
			case (SystemType)4:
			case (SystemType)5:
			case (SystemType)7:
				break;
			}
		}
		catch (TypeLoadException inner)
		{
			throw new InvalidMetadataObjectException(null, inner, s, "LobSystemUtilityTypeName", ExceptionHelper.Instance);
		}
		catch (FileNotFoundException inner2)
		{
			throw new InvalidMetadataObjectException(null, inner2, s, "LobSystemUtilityTypeName", ExceptionHelper.Instance);
		}
		catch (FileLoadException inner3)
		{
			throw new InvalidMetadataObjectException(null, inner3, s, "LobSystemUtilityTypeName", ExceptionHelper.Instance);
		}
		catch (ArgumentException inner4)
		{
			throw new InvalidMetadataObjectException(null, inner4, s, "LobSystemUtilityTypeName", ExceptionHelper.Instance);
		}
		ULS.SendTraceTag(962998896u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Materialized LobSystem fields");
	}
}
