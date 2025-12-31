using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Formatters.Binary;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.SiteProvisioning;

internal class SiteProvisioningSerializer
{
	private static List<Type> ProvisioningManagerTypes;

	private static Dictionary<Type, ConstructorInfo> ProvisioningManagerConstructors;

	private static Dictionary<string, string> SerializedManagerToContextTypeMap;

	static SiteProvisioningSerializer()
	{
		ProvisioningManagerTypes = new List<Type>();
		ProvisioningManagerConstructors = new Dictionary<Type, ConstructorInfo>();
		SerializedManagerToContextTypeMap = new Dictionary<string, string>
		{
			{ "Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager, Microsoft.Office.Server.UserProfiles, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", "Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext, Microsoft.Office.Server.UserProfiles, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" },
			{ "Microsoft.SharePoint.Publishing.VideoChannelProvisioningManager, Microsoft.SharePoint.Publishing, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", "Microsoft.SharePoint.Publishing.TopicMagazineProvisioningContext, Microsoft.SharePoint.Publishing, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" },
			{ "Microsoft.SharePoint.Publishing.KnowledgeMagazineProvisioningManager, Microsoft.SharePoint.Publishing, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", "Microsoft.SharePoint.Publishing.TopicMagazineProvisioningContext, Microsoft.SharePoint.Publishing, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" },
			{ "Microsoft.SharePoint.Publishing.PersonalMagazineProvisioningManager, Microsoft.SharePoint.Publishing, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", "Microsoft.SharePoint.Publishing.PersonalMagazineProvisioningContext, Microsoft.SharePoint.Publishing, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" },
			{ "Microsoft.Office.Server.Directory.SharePoint.Provider.UnifiedGroupProvisioningManager, Microsoft.Office.Server.Directory.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", "Microsoft.Office.Server.Directory.SharePoint.Provider.UnifiedGroupProvisioningContext, Microsoft.Office.Server.Directory.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" },
			{ "Microsoft.Office.Server.SiteProvisioning.SiteMasterProvisioningManager, Microsoft.Office.Server.UserProfiles, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", "Microsoft.Office.Server.SiteProvisioning.SiteMasterProvisioningContext, Microsoft.Office.Server.UserProfiles, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" }
		};
		TryInitProvisioningManagerTypes();
	}

	private static void TryInitProvisioningManagerTypes()
	{
		foreach (string key in SerializedManagerToContextTypeMap.Keys)
		{
			try
			{
				Type type = Type.GetType(key);
				if (type != null && HasGuidAttribute(type))
				{
					ProvisioningManagerTypes.Add(type);
					Type type2 = Type.GetType(SerializedManagerToContextTypeMap[key]);
					ConstructorInfo constructor = type.GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic, null, new Type[1] { type2 }, null);
					if (constructor != null)
					{
						ProvisioningManagerConstructors.Add(type, constructor);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(7463384u, ULSCat.msoulscat_SiteProvisioning, ex, "Exception while deserializing type '{0}'. This will prevent provisioning of all workitems of this type.", key);
			}
		}
	}

	internal static Microsoft.Office.Server.SiteProvisioning.BaseSiteProvisioningManager ReconstructProvisioningManager(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext provCtx, Guid managerTypeId)
	{
		Type provisioningManagerType = GetProvisioningManagerType(managerTypeId);
		if (provisioningManagerType == null)
		{
			ULS.SendTraceTag(7463385u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "Unable to find manager Type object. Either a bad ID was passed into the workitem, or the type couldn't be loaded. ID='{0}'", managerTypeId);
			throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.WorkItemReconstruction, null, "Unable to find manager Type object");
		}
		if (!ProvisioningManagerConstructors.TryGetValue(provisioningManagerType, out var value) || value == null)
		{
			ULS.SendTraceTag(7463386u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "Unable to find manager constructorInfo object. Most likely, the manager class does not have a valid constructor. Prov manager ({0}) '{1}'", provisioningManagerType.GUID, provisioningManagerType.Name);
			throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.WorkItemReconstruction, null, "Unable to find manager constructorInfo object");
		}
		try
		{
			return value.Invoke(new object[1] { provCtx }) as Microsoft.Office.Server.SiteProvisioning.BaseSiteProvisioningManager;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7463387u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "SiteProvisioningWorkItemSerializationManager: Unable to invoke constructor for prov manager ({0}) '{1}' exception: {2}", provisioningManagerType.GUID, provisioningManagerType.Name, ex.ToString());
			throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.WorkItemReconstruction, ex);
		}
	}

	internal static Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext TryDeserializeProvisioningContext(SPWorkItem workItem, SPSite rootSite, out Exception ex)
	{
		Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext result = null;
		ex = null;
		try
		{
			IFormatter formatter = new BinaryFormatter(null, new StreamingContext(StreamingContextStates.All, rootSite));
			using MemoryStream serializationStream = new MemoryStream(workItem.BinaryPayload);
			result = formatter.Deserialize(serializationStream) as Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(output: (ex = ex2).ToString(), tagID: 7463388u, categoryID: ULSCat.msoulscat_SiteProvisioning, level: ULSTraceLevel.High);
		}
		return result;
	}

	internal static byte[] SerializeObjectToBinaryFormat(object obj)
	{
		CommonUtility.ConfirmNotNull(obj, "obj");
		IFormatter formatter = new BinaryFormatter();
		using MemoryStream memoryStream = new MemoryStream();
		formatter.Serialize(memoryStream, obj);
		return memoryStream.ToArray();
	}

	private static bool HasGuidAttribute(Type managerType)
	{
		if (managerType.GetCustomAttribute<GuidAttribute>(inherit: false) == null)
		{
			ULS.SendTraceTag(7463389u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "Site Provisioning Manager type '{0}' has no GuidAttribute registered. Unable to process work items for this type.", managerType.Name);
			return false;
		}
		return true;
	}

	private static Type GetProvisioningManagerType(Guid typeGuid)
	{
		foreach (Type provisioningManagerType in ProvisioningManagerTypes)
		{
			if (provisioningManagerType.GUID.Equals(typeGuid))
			{
				return provisioningManagerType;
			}
		}
		return null;
	}
}
