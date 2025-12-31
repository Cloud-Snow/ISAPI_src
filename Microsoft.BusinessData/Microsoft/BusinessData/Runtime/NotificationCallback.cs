using System;

namespace Microsoft.BusinessData.Runtime;

public sealed class NotificationCallback
{
	private string notificationForwarderTypeField;

	public string NotificationEndpoint { get; private set; }

	public string NotificationContext { get; set; }

	public string NotificationForwarderType
	{
		get
		{
			return notificationForwarderTypeField;
		}
		set
		{
			if (string.IsNullOrWhiteSpace(value))
			{
				throw new ArgumentNullException("value");
			}
			notificationForwarderTypeField = value;
		}
	}

	public NotificationCallback(string notificationEndpoint)
	{
		if (string.IsNullOrEmpty(notificationEndpoint))
		{
			throw new ArgumentNullException("notificationEndpoint");
		}
		NotificationEndpoint = notificationEndpoint;
		NotificationForwarderType = BuiltInNotificationForwarderTypes.Default;
	}
}
