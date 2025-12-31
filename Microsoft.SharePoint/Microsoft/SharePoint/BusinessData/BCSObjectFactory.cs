using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM;
using Microsoft.SharePoint.BusinessData.MetadataModel.Static;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData;

[ClientCallableObjectFactory(ServerTypeId = "4DA630B6-36C5-4F55-8E01-5CD40E96104D")]
internal class BCSObjectFactory : ClientCallableObjectFactory
{
	internal const string IdentityPrefix = "identity";

	internal const string EntityPrefix = "entity";

	internal const string LobSystemInstancePrefix = "lsi";

	internal const string EntityInstancePrefix = "entityinstance";

	internal const string TypeDescriptorPrefix = "typedescriptor";

	internal const string IdentifierPrefix = "identifier";

	internal const string NotificationCallbackPrefix = "notifcallback";

	internal const string SubscriptionPrefix = "subscription";

	internal const string FileBackedEntityPrefix = "entityfile";

	internal const string FileBackedLobSystemInstancePrefix = "lsifile";

	internal const string FileBackedTypeDescriptorPrefix = "typedescriptorfile";

	internal const string FileBackedIdentifierPrefix = "identifierfile";

	private static char[] s_separator = new char[1] { ':' };

	private static char[] s_subSeparator = new char[1] { ',' };

	private DatabaseBackedMetadataCatalog databaseBackedMetadataCatalog;

	private IMetadataCatalog fileBackedMetadataCatalog;

	internal DatabaseBackedMetadataCatalog MetadataCatalog
	{
		get
		{
			if (databaseBackedMetadataCatalog == null)
			{
				SPSite site = SPContext.Current.Site;
				databaseBackedMetadataCatalog = (DatabaseBackedMetadataCatalog)BdcClientUtil.GetMetadataCatalog(site);
				if (databaseBackedMetadataCatalog == null)
				{
					ULS.SendTraceTag(83462u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Failed to retrieve metadata catalog for site at url \"{0}\"", site.Url);
					throw new BdcException("ApplicationRegistry_BdcException_NullMetadataCatalog", ExceptionHelper.Instance);
				}
			}
			return databaseBackedMetadataCatalog;
		}
	}

	internal IMetadataCatalog FileBackedMetadataCatalog
	{
		get
		{
			if (fileBackedMetadataCatalog == null)
			{
				SPWeb web = SPContext.Current.Web;
				if (web != null)
				{
					fileBackedMetadataCatalog = BdcClientUtil.GetFileBackedMetadataCatalog(web);
				}
				if (fileBackedMetadataCatalog == null)
				{
					ULS.SendTraceTag(804627u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed to retrieve file metadata catalog for site at url \"{0}\"", web.Url);
					throw new BdcException("ApplicationRegistry_BdcException_NullMetadataCatalog", ExceptionHelper.Instance);
				}
			}
			return fileBackedMetadataCatalog;
		}
	}

	public override object GetObjectById(string id)
	{
		if (string.IsNullOrEmpty(id))
		{
			throw CreateInvalidObjectIdException(id);
		}
		IList<string> list = SplitEscapedString(s_separator[0], id);
		int count = list.Count;
		object obj = null;
		object obj2 = null;
		if (count % 2 != 0)
		{
			throw CreateInvalidObjectIdException(id);
		}
		for (int i = 0; i < count; i += 2)
		{
			string text = Unescape(s_separator[0], list[i + 1]);
			switch (list[i])
			{
			case "identity":
			{
				Identity identity2 = Identity.Deserialize(text);
				obj2 = identity2;
				break;
			}
			case "entity":
			{
				long num2 = long.Parse(text, CultureInfo.InvariantCulture);
				IEntity entity3 = MetadataCatalog.GetById((uint)num2, typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.Entity)) as IEntity;
				obj2 = entity3;
				break;
			}
			case "lsi":
			{
				long num = long.Parse(text, CultureInfo.InvariantCulture);
				ILobSystemInstance lobSystemInstance3 = MetadataCatalog.GetById((uint)num, typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.LobSystemInstance)) as ILobSystemInstance;
				obj2 = lobSystemInstance3;
				break;
			}
			case "entityinstance":
			{
				IList<string> list3 = SplitEscapedString(s_subSeparator[0], text);
				if (list3.Count != 3)
				{
					throw CreateInvalidObjectIdException(id);
				}
				string serializedIdentity = Unescape(s_subSeparator[0], list3[0]);
				string specificFinderName = Unescape(s_subSeparator[0], list3[1]);
				string key2 = Unescape(s_subSeparator[0], list3[2]);
				IEntity entity = obj as IEntity;
				Identity identity = Identity.Deserialize(serializedIdentity);
				ILobSystemInstance lobSystemInstance2 = entity.GetLobSystem().GetLobSystemInstances()[key2];
				if (lobSystemInstance2 == null)
				{
					ULS.SendTraceTag(83463u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "The given id '{0}' retrieved null LobSystemInstance", id);
					throw CreateInvalidObjectIdException(id);
				}
				IEntityInstance entityInstance = entity.FindSpecific(identity, specificFinderName, lobSystemInstance2);
				obj2 = entityInstance as AbstractEntityInstance;
				break;
			}
			case "typedescriptor":
			{
				long num4 = long.Parse(text, CultureInfo.InvariantCulture);
				ITypeDescriptor typeDescriptor = MetadataCatalog.GetById((uint)num4, typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.TypeDescriptor)) as ITypeDescriptor;
				obj2 = typeDescriptor;
				break;
			}
			case "identifier":
			{
				long num3 = long.Parse(text, CultureInfo.InvariantCulture);
				IIdentifier identifier = MetadataCatalog.GetById((uint)num3, typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.Identifier)) as IIdentifier;
				obj2 = identifier;
				break;
			}
			case "entityfile":
			{
				IList<string> list4 = SplitEscapedString(s_subSeparator[0], text);
				if (list4.Count != 2)
				{
					throw CreateInvalidObjectIdException(id);
				}
				string name2 = Unescape(s_subSeparator[0], list4[0]);
				string text2 = Unescape(s_subSeparator[0], list4[1]);
				IEntity entity2 = FileBackedMetadataCatalog.GetEntity(text2, name2);
				obj2 = entity2;
				break;
			}
			case "lsifile":
			{
				IList<string> list2 = SplitEscapedString(s_subSeparator[0], text);
				if (list2.Count != 2)
				{
					throw CreateInvalidObjectIdException(id);
				}
				string name = Unescape(s_subSeparator[0], list2[0]);
				string key = Unescape(s_subSeparator[0], list2[1]);
				ILobSystemInstance lobSystemInstance = FileBackedMetadataCatalog.GetLobSystem(name).GetLobSystemInstances()[key];
				obj2 = lobSystemInstance;
				break;
			}
			case "typedescriptorfile":
				obj2 = GetFileBackedTypeDescriptorObjectById(text);
				CheckDeserializedObject(obj2, id);
				break;
			case "identifierfile":
				obj2 = GetFileBackedIdentifierObjectById(text);
				CheckDeserializedObject(obj2, id);
				break;
			case "notifcallback":
				obj2 = GetNotificationCallbackObjectById(text);
				CheckDeserializedObject(obj2, id);
				break;
			case "subscription":
				obj2 = GetSubscriptionObjectById(text);
				CheckDeserializedObject(obj2, id);
				break;
			default:
				throw CreateInvalidObjectIdException(id);
			}
			obj = obj2;
		}
		if (obj2 == null)
		{
			ULS.SendTraceTag(83464u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "The given id '{0}' retrieved null object", id);
		}
		return CreateClientObject(obj2);
	}

	private static object CreateClientObject(object obj)
	{
		object result = null;
		if (obj != null)
		{
			Type type = obj.GetType();
			result = (typeof(IEntity).IsAssignableFrom(type) ? new Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM.Entity((IEntity)obj) : (typeof(ILobSystemInstance).IsAssignableFrom(type) ? new Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM.LobSystemInstance((ILobSystemInstance)obj) : (typeof(IIdentifier).IsAssignableFrom(type) ? new Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM.Identifier((IIdentifier)obj) : ((!typeof(ITypeDescriptor).IsAssignableFrom(type)) ? obj : new Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM.TypeDescriptor((ITypeDescriptor)obj)))));
		}
		return result;
	}

	private static ArgumentException CreateInvalidObjectIdException(string id)
	{
		ULS.SendTraceTag(83465u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "The object identity '{0}' is not valid.", id);
		return new ArgumentException(SPResource.GetString("InvalidObjectId", id));
	}

	private static void CheckDeserializedObject(object obj, string id)
	{
		if (obj == null)
		{
			CreateInvalidObjectIdException(id);
		}
	}

	private static string Escape(char charToEscape, string unescapedString)
	{
		return Microsoft.BusinessData.Infrastructure.Util.Escape(charToEscape, unescapedString);
	}

	private static string Unescape(char charToUnescape, string escapedString)
	{
		return Microsoft.BusinessData.Infrastructure.Util.Unescape(charToUnescape, escapedString);
	}

	private static IList<string> SplitEscapedString(char delimiter, string str)
	{
		return Microsoft.BusinessData.Infrastructure.Util.Split(delimiter, str);
	}

	private static string CombineId(char delimeter, params string[] parts)
	{
		StringBuilder stringBuilder = new StringBuilder();
		for (int i = 0; i < parts.Length; i++)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(delimeter);
			}
			stringBuilder.Append(parts[i]);
		}
		return stringBuilder.ToString();
	}

	internal static string GetIdentityCanonicalId(Identity id)
	{
		return CombineId(s_separator[0], "identity", Escape(s_separator[0], id.Serialize()));
	}

	internal static string GetEntityCanonicalId(IEntity entity)
	{
		string empty = string.Empty;
		if (entity.Catalog is FileBackedMetadataCatalog)
		{
			string unescapedString = CombineId(s_subSeparator[0], Escape(s_subSeparator[0], entity.Name), Escape(s_subSeparator[0], entity.Namespace));
			return CombineId(s_separator[0], "entityfile", Escape(s_separator[0], unescapedString));
		}
		return CombineId(s_separator[0], "entity", entity.Id.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetLobSystemInstanceCanonicalId(ILobSystemInstance lsi)
	{
		string empty = string.Empty;
		if (lsi.GetLobSystem().Catalog is FileBackedMetadataCatalog)
		{
			string unescapedString = CombineId(s_subSeparator[0], Escape(s_subSeparator[0], lsi.GetLobSystem().Name), Escape(s_subSeparator[0], lsi.Name));
			return CombineId(s_separator[0], "lsifile", Escape(s_separator[0], unescapedString));
		}
		return CombineId(s_separator[0], "lsi", lsi.Id.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetTypeDescriptorCanonicalId(ITypeDescriptor typeDescriptor)
	{
		string empty = string.Empty;
		if (typeDescriptor.GetParameter().GetMethod().GetDataClass()
			.Catalog is FileBackedMetadataCatalog)
		{
			string unescapedString = CombineId(s_subSeparator[0], Escape(s_subSeparator[0], typeDescriptor.GetParameter().GetMethod().GetDataClass()
				.Name), Escape(s_subSeparator[0], typeDescriptor.GetParameter().GetMethod().GetDataClass()
					.Namespace), Escape(s_subSeparator[0], typeDescriptor.GetParameter().GetMethod().Name), typeDescriptor.GetParameter().OrdinalNumber.ToString(CultureInfo.InvariantCulture));
					return CombineId(s_separator[0], "typedescriptorfile", Escape(s_separator[0], unescapedString));
				}
				return CombineId(s_separator[0], "typedescriptor", typeDescriptor.Id.ToString(CultureInfo.InvariantCulture));
			}

			internal static string GetEntityInstanceCanonicalId(IEntityInstance entityInstance)
			{
				string entityCanonicalId = GetEntityCanonicalId(entityInstance.Entity);
				string unescapedString = CombineId(s_subSeparator[0], Escape(s_subSeparator[0], entityInstance.GetIdentity().Serialize()), Escape(s_subSeparator[0], entityInstance.RelatedSpecificFinderName), Escape(s_subSeparator[0], entityInstance.LobSystemInstance.Name));
				return CombineId(s_separator[0], entityCanonicalId, "entityinstance", Escape(s_separator[0], unescapedString));
			}

			internal static string GetIdentifierCanonicalId(IIdentifier identifier)
			{
				string empty = string.Empty;
				if (identifier.GetEntity().Catalog is FileBackedMetadataCatalog)
				{
					string unescapedString = CombineId(s_subSeparator[0], Escape(s_subSeparator[0], identifier.GetEntity().Name), Escape(s_subSeparator[0], identifier.GetEntity().Namespace), identifier.OrdinalNumber.ToString(CultureInfo.InvariantCulture));
					return CombineId(s_separator[0], "identifierfile", Escape(s_separator[0], unescapedString));
				}
				return CombineId(s_separator[0], "identifier", identifier.Id.ToString(CultureInfo.InvariantCulture));
			}

			internal static string GetNotificationCallbackCanonicalId(NotificationCallback callback)
			{
				string empty = string.Empty;
				string unescapedString = CombineId(s_subSeparator[0], Escape(s_subSeparator[0], callback.NotificationEndpoint), Escape(s_subSeparator[0], callback.NotificationForwarderType), Escape(s_subSeparator[0], callback.NotificationContext ?? string.Empty));
				return CombineId(s_separator[0], "notifcallback", Escape(s_separator[0], unescapedString));
			}

			internal static string GetSubscriptionCanonicalId(Subscription subscription)
			{
				string empty = string.Empty;
				string serializedLobSubscriptionId = SubscriptionExtended.GetSerializedLobSubscriptionId(subscription.ID);
				string unescapedString = CombineId(s_subSeparator[0], Escape(s_subSeparator[0], serializedLobSubscriptionId), Escape(s_subSeparator[0], subscription.Hash));
				return CombineId(s_separator[0], "subscription", Escape(s_separator[0], unescapedString));
			}

			private ITypeDescriptor GetFileBackedTypeDescriptorObjectById(string unescapedIdValue)
			{
				IList<string> list = SplitEscapedString(s_subSeparator[0], unescapedIdValue);
				if (list.Count != 4)
				{
					return null;
				}
				string name = Unescape(s_subSeparator[0], list[0]);
				string text = Unescape(s_subSeparator[0], list[1]);
				string key = Unescape(s_subSeparator[0], list[2]);
				int index = int.Parse(list[3], CultureInfo.InvariantCulture);
				return FileBackedMetadataCatalog.GetEntity(text, name).GetMethods()[key].GetParameters()[index].GetRootTypeDescriptor();
			}

			private IIdentifier GetFileBackedIdentifierObjectById(string unescapedIdValue)
			{
				IList<string> list = SplitEscapedString(s_subSeparator[0], unescapedIdValue);
				if (list.Count != 3)
				{
					return null;
				}
				string name = Unescape(s_subSeparator[0], list[0]);
				string text = Unescape(s_subSeparator[0], list[1]);
				int index = int.Parse(list[2], CultureInfo.InvariantCulture);
				return FileBackedMetadataCatalog.GetEntity(text, name).GetIdentifiers()[index];
			}

			private NotificationCallback GetNotificationCallbackObjectById(string unescapedIdValue)
			{
				IList<string> list = SplitEscapedString(s_subSeparator[0], unescapedIdValue);
				if (list.Count < 2)
				{
					return null;
				}
				string notificationEndpoint = Unescape(s_subSeparator[0], list[0]);
				string notificationForwarderType = Unescape(s_subSeparator[0], list[1]);
				string notificationContext = string.Empty;
				if (list.Count > 2)
				{
					notificationContext = Unescape(s_subSeparator[0], list[2]);
				}
				NotificationCallback notificationCallback = new NotificationCallback(notificationEndpoint);
				notificationCallback.NotificationForwarderType = notificationForwarderType;
				notificationCallback.NotificationContext = notificationContext;
				return notificationCallback;
			}

			private Subscription GetSubscriptionObjectById(string unescapedIdValue)
			{
				IList<string> list = SplitEscapedString(s_subSeparator[0], unescapedIdValue);
				if (list.Count != 2)
				{
					return null;
				}
				string serializedLobSubscriptionId = Unescape(s_subSeparator[0], list[0]);
				string hash = Unescape(s_subSeparator[0], list[1]);
				Dictionary<string, object> id = SubscriptionExtended.DeserializeLobSubscriptionId(serializedLobSubscriptionId);
				return new Subscription(id, hash);
			}
		}
