using System;
using System.Collections.Specialized;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SystemSpecific.OData;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal static class NotificationParserFactory
{
	internal static NotificationParser GetNotificationParser(IEntity entity, ILobSystemInstance lobSystemInstance, NameValueCollection headers, byte[] message)
	{
		if (entity == null)
		{
			ULS.SendTraceTag(2410019u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "NotificationParserFactory.GetNotificationParser - entity is null.");
			throw new ArgumentNullException("entity");
		}
		if (lobSystemInstance == null)
		{
			ULS.SendTraceTag(2410048u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "NotificationParserFactory.GetNotificationParser - lobSystemInstance is null.");
			throw new ArgumentNullException("lobSystemInstance");
		}
		INamedPropertyDictionary properties = lobSystemInstance.GetProperties();
		object value = null;
		NotificationParser notificationParser = null;
		if (properties.TryGetValue("NotificationParserType", out value))
		{
			string value2 = (string)value;
			NotificationParserType notificationParserType = (NotificationParserType)Enum.Parse(typeof(NotificationParserType), value2);
			if (notificationParserType == NotificationParserType.Custom)
			{
				string notificationParserName = (string)properties["CustomNotificationParser"];
				notificationParser = GetNotificationParserByTypeName(notificationParserName);
			}
			else
			{
				notificationParser = GetBuiltInNotificationParser(notificationParserType);
			}
		}
		if (notificationParser == null)
		{
			notificationParser = new IdentityNotificationParser();
		}
		ULS.SendTraceTag(1381217u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Verbose, "Using NotificationParser=" + notificationParser.GetType().FullName);
		notificationParser.Initialize(headers, message, entity, lobSystemInstance);
		return notificationParser;
	}

	private static NotificationParser GetBuiltInNotificationParser(NotificationParserType parserType)
	{
		NotificationParser result = null;
		switch (parserType)
		{
		case NotificationParserType.IdentityNotificationParser:
			result = new IdentityNotificationParser();
			break;
		case NotificationParserType.ODataEntryContentNotificationParser:
			result = new ODataEntryContentNotificationParser();
			break;
		}
		return result;
	}

	private static NotificationParser GetNotificationParserByTypeName(string notificationParserName)
	{
		Type type = Type.GetType(notificationParserName, throwOnError: true);
		return (NotificationParser)Activator.CreateInstance(type);
	}
}
