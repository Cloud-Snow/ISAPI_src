using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SubscriptionExtended
{
	internal string SubscriptionHash
	{
		get
		{
			string lobSubscriptionIdHash = GetLobSubscriptionIdHash();
			object[] identifierValues = new object[4]
			{
				lobSubscriptionIdHash,
				InternalSubscriptionId.ToString(),
				StoreSiteId.ToString(),
				StoreWebId.ToString()
			};
			Identity identity = new Identity(identifierValues);
			return identity.Serialize();
		}
	}

	internal IDictionary<string, object> LobSubscriptionId { get; private set; }

	internal Guid InternalSubscriptionId { get; private set; }

	internal Guid StoreSiteId { get; private set; }

	internal Guid StoreWebId { get; private set; }

	internal SubscriptionExtended(IDictionary<string, object> lobSubscriptionId, Guid internalSubscriptionId, Guid storeSiteId, Guid storeWebId)
	{
		LobSubscriptionId = lobSubscriptionId;
		InternalSubscriptionId = internalSubscriptionId;
		StoreSiteId = storeSiteId;
		StoreWebId = storeWebId;
	}

	internal Subscription GetSubscription()
	{
		return new Subscription(LobSubscriptionId, SubscriptionHash);
	}

	internal static string GetSerializedLobSubscriptionId(IDictionary<string, object> lobSubscriptionId)
	{
		List<object> list = new List<object>(lobSubscriptionId.Count * 2);
		IEnumerable<string> enumerable = lobSubscriptionId.Keys.OrderBy((string key) => key);
		foreach (string item in enumerable)
		{
			list.Add(item);
			list.Add(lobSubscriptionId[item]);
		}
		Identity identity = new Identity(list.ToArray());
		return identity.Serialize();
	}

	internal static Dictionary<string, object> DeserializeLobSubscriptionId(string serializedLobSubscriptionId)
	{
		Identity identity = Identity.Deserialize(serializedLobSubscriptionId);
		object[] identifierValues = identity.GetIdentifierValues();
		if (identifierValues.Length % 2 == 1)
		{
			ULS.SendTraceTag(2381200u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "Number of keys and values in serializedLobSubscriptionId are mismatching");
			throw new BdcNotificationException(BdcNotificationErrorCode.SubscriptionIdTampered);
		}
		Dictionary<string, object> dictionary = new Dictionary<string, object>(identifierValues.Length / 2);
		for (int i = 0; i < identifierValues.Length; i += 2)
		{
			string key = (string)identifierValues[i];
			dictionary[key] = identifierValues[i + 1];
		}
		return dictionary;
	}

	private string GetLobSubscriptionIdHash()
	{
		string serializedLobSubscriptionId = GetSerializedLobSubscriptionId(LobSubscriptionId);
		byte[] hashCode = FieldValueHelpers.GetHashAlgorithm().ComputeHash(Encoding.UTF8.GetBytes(serializedLobSubscriptionId));
		return new HashCode(hashCode).ToString();
	}

	internal static SubscriptionExtended GetBusinessSubscription(Subscription subscription)
	{
		Identity identity = Identity.Deserialize(subscription.Hash);
		object[] identifierValues = identity.GetIdentifierValues();
		if (identifierValues == null || identifierValues.Length != 4)
		{
			ULS.SendTraceTag(2381201u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "Subscription has been tampered. identifierValues is null or has incorrect number of entries.");
			throw new BdcNotificationException(BdcNotificationErrorCode.SubscriptionIdTampered);
		}
		IDictionary<string, object> iD = subscription.ID;
		string text = (string)identifierValues[0];
		Guid internalSubscriptionId = new Guid((string)identifierValues[1]);
		Guid storeSiteId = new Guid((string)identifierValues[2]);
		Guid storeWebId = new Guid((string)identifierValues[3]);
		SubscriptionExtended subscriptionExtended = new SubscriptionExtended(iD, internalSubscriptionId, storeSiteId, storeWebId);
		string lobSubscriptionIdHash = subscriptionExtended.GetLobSubscriptionIdHash();
		if (!lobSubscriptionIdHash.Equals(text))
		{
			ULS.SendTraceTag(2381202u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "Subscription has been tampered. Provided={0} ActualEncoded={1}", lobSubscriptionIdHash, text);
			throw new BdcNotificationException(BdcNotificationErrorCode.SubscriptionIdTampered);
		}
		return subscriptionExtended;
	}

	internal static SubscriptionExtended GetBusinessSubscription(ExternalSubscriptionStoreItem subscription)
	{
		string externalSubscriptionId = subscription.ExternalSubscriptionId;
		Dictionary<string, object> lobSubscriptionId = DeserializeLobSubscriptionId(externalSubscriptionId);
		Guid id = subscription.Id;
		if (subscription.Subscriptions == null)
		{
			ULS.SendTraceTag(2381203u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "SubscriptionStoreItem does not contain any subscriptions");
			throw new InvalidOperationException();
		}
		Guid iD = subscription.Subscriptions.ParentWeb.ID;
		Guid iD2 = subscription.Subscriptions.ParentWeb.Site.ID;
		return new SubscriptionExtended(lobSubscriptionId, id, iD2, iD);
	}
}
