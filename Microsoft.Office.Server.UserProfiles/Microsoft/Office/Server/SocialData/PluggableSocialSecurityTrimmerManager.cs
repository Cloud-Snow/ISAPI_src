using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Instantiates registered security trimmers for social data.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class PluggableSocialSecurityTrimmerManager
{
	private const int LockTimeout = 1000;

	private static ReaderWriterLock rwl = new ReaderWriterLock();

	/// <summary>Registers a pluggable security trimmer and saves it to the search service application.</summary>
	/// <param name="userProfileApplicationProxyId">A GUID representing the user profile application where the social data security trimmer will be used.</param>
	/// <param name="id">The security trimmer identifier (ID). This value is unique; if a security trimmer is registered with an ID that is already registered for another security trimmer, the registration for the first trimmer is overwritten with the registration for the second trimmer.</param>
	/// <param name="fullyQualifiedTypeName">The strong name of the custom security trimmer assembly.</param>
	/// <param name="properties">Optional. The name/value pairs that specify the configuration properties.</param>
	public static void RegisterPluggableSecurityTrimmer(Guid userProfileApplicationProxyId, int id, string fullyQualifiedTypeName, NameValueCollection properties)
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxyFromId = GetUserProfileApplicationProxyFromId(userProfileApplicationProxyId);
		RegisterPluggableSecurityTrimmer(userProfileApplicationProxyFromId, id, fullyQualifiedTypeName, properties);
	}

	internal static void RegisterPluggableSecurityTrimmer(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfAppProxy, int id, string fullyQualifiedTypeName, NameValueCollection properties)
	{
		if (id < 0)
		{
			throw new ArgumentException("id");
		}
		if (fullyQualifiedTypeName == null)
		{
			throw new ArgumentNullException("fullyQualifiedTypeName");
		}
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (userProfAppProxy == null)
		{
			throw new ArgumentNullException("userProfAppProxy");
		}
		string text = "";
		for (int i = 0; i < properties.Count; i = checked(i + 1))
		{
			string key = properties.GetKey(i);
			string text2 = properties.Get(i);
			if (key.Contains("~") || text2.Contains("~"))
			{
				throw new ArgumentException("properties");
			}
			string text3 = text;
			text = text3 + key + "~" + text2 + "~";
		}
		string[] value = new string[2] { fullyQualifiedTypeName, text };
		Dictionary<int, string[]> dictionary = null;
		rwl.AcquireReaderLock(1000);
		try
		{
			dictionary = userProfAppProxy.SocialSecurityTrimmers;
			LockCookie lockCookie = rwl.UpgradeToWriterLock(1000);
			try
			{
				dictionary[id] = value;
				userProfAppProxy.SocialSecurityTrimmers = dictionary;
				userProfAppProxy.Update();
			}
			finally
			{
				rwl.DowngradeFromWriterLock(ref lockCookie);
			}
		}
		finally
		{
			rwl.ReleaseReaderLock();
		}
	}

	/// <summary>Removes a pluggable security trimmer from the search service application.</summary>
	/// <param name="userProfileApplicationProxyId"></param>
	/// <param name="id">The security trimmer identifier (ID).</param>
	public static string[] UnregisterPluggableSecurityTrimmer(Guid userProfileApplicationProxyId, int id)
	{
		if (id < 0)
		{
			throw new ArgumentException("id");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxyFromId = GetUserProfileApplicationProxyFromId(userProfileApplicationProxyId);
		Dictionary<int, string[]> dictionary = null;
		rwl.AcquireReaderLock(1000);
		string[] result = null;
		try
		{
			dictionary = userProfileApplicationProxyFromId.SocialSecurityTrimmers;
			LockCookie lockCookie = rwl.UpgradeToWriterLock(1000);
			try
			{
				if (dictionary.ContainsKey(id))
				{
					result = dictionary[id];
					dictionary.Remove(id);
					userProfileApplicationProxyFromId.SocialSecurityTrimmers = dictionary;
					userProfileApplicationProxyFromId.Update();
				}
			}
			finally
			{
				rwl.DowngradeFromWriterLock(ref lockCookie);
			}
			return result;
		}
		finally
		{
			rwl.ReleaseReaderLock();
		}
	}

	/// <summary>Retrieves the registered security trimmer identifiers, and the properties associated with each security trimmer, for the specified user profile application.</summary>
	/// <param name="userProfileApplicationProxyId">A GUID representing the user profile application where the social data security trimmer is used.</param>
	public static Dictionary<int, KeyValuePair<string, NameValueCollection>> GetRegisteredInfo(Guid userProfileApplicationProxyId)
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxyFromId = GetUserProfileApplicationProxyFromId(userProfileApplicationProxyId);
		Dictionary<int, string[]> socialSecurityTrimmers = userProfileApplicationProxyFromId.SocialSecurityTrimmers;
		Dictionary<int, KeyValuePair<string, NameValueCollection>> dictionary = new Dictionary<int, KeyValuePair<string, NameValueCollection>>();
		checked
		{
			foreach (KeyValuePair<int, string[]> item in socialSecurityTrimmers)
			{
				NameValueCollection nameValueCollection = new NameValueCollection();
				string[] array = item.Value[1].Split(new string[1] { "~" }, StringSplitOptions.RemoveEmptyEntries);
				for (int i = 0; i < array.Length; i++)
				{
					string name = array[i++];
					string value = array[i];
					nameValueCollection.Add(name, value);
				}
				dictionary.Add(item.Key, new KeyValuePair<string, NameValueCollection>(item.Value[0], nameValueCollection));
			}
			return dictionary;
		}
	}

	private static Microsoft.Office.Server.Administration.UserProfileApplicationProxy GetUserProfileApplicationProxyFromId(Guid userProfileApplicationProxyId)
	{
		SPFarm local = SPFarm.Local;
		SPServiceApplicationProxy sPServiceApplicationProxy = local.GetObject(userProfileApplicationProxyId) as SPServiceApplicationProxy;
		if (sPServiceApplicationProxy == null)
		{
			throw new InvalidCastException();
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = sPServiceApplicationProxy as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (userProfileApplicationProxy == null)
		{
			throw new InvalidCastException();
		}
		return userProfileApplicationProxy;
	}

	internal static object[] GetPluggableSecurityTrimmers(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfAppProxy)
	{
		Dictionary<int, string[]> socialSecurityTrimmers = userProfAppProxy.SocialSecurityTrimmers;
		if (socialSecurityTrimmers.Count == 0)
		{
			return null;
		}
		List<int> list = new List<int>();
		foreach (int key in socialSecurityTrimmers.Keys)
		{
			list.Add(key);
		}
		list.Sort();
		object[] array = new object[list.Count];
		checked
		{
			for (int i = 0; i < list.Count; i++)
			{
				string[] array2 = socialSecurityTrimmers[list[i]];
				NameValueCollection nameValueCollection = new NameValueCollection();
				string[] array3 = array2[1].Split(new char[1] { '~' }, StringSplitOptions.RemoveEmptyEntries);
				for (int j = 0; j < array3.Length; j++)
				{
					string name = array3[j++];
					string value = array3[j];
					nameValueCollection.Add(name, value);
				}
				object obj = Activator.CreateInstance(Type.GetType(array2[0], throwOnError: true));
				if (obj is ISocialSecurityTrimmer socialSecurityTrimmer)
				{
					socialSecurityTrimmer.Initialize(nameValueCollection);
					array[i] = socialSecurityTrimmer;
				}
				else
				{
					array[i] = null;
				}
			}
			return array;
		}
	}

	public static void SetTrimmerSettings(SPServiceContext serviceContext, bool enableTrimming)
	{
		SetTrimmerSettings(serviceContext, enableTrimming, null, null);
	}

	public static void SetTrimmerSettings(SPServiceContext serviceContext, string[] urlFoldersRequiringTrim, string[] urlFoldersToAlwaysAllow)
	{
		SetTrimmerSettings(serviceContext, null, urlFoldersRequiringTrim, urlFoldersToAlwaysAllow);
	}

	private static void SetTrimmerSettings(SPServiceContext serviceContext, bool? trimmerEnabled, string[] urlFoldersRequiringTrim, string[] urlFoldersToAlwaysAllow)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		List<Uri> list = new List<Uri>();
		if (urlFoldersRequiringTrim != null)
		{
			foreach (string uriString in urlFoldersRequiringTrim)
			{
				list.Add(new Uri(uriString));
			}
		}
		List<Uri> list2 = new List<Uri>();
		if (urlFoldersToAlwaysAllow != null)
		{
			foreach (string uriString2 in urlFoldersToAlwaysAllow)
			{
				list2.Add(new Uri(uriString2));
			}
		}
		Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings pluggableSocialSecurityTrimmerSettings = proxy.GetPluggableSocialSecurityTrimmerSettings(partitionID);
		pluggableSocialSecurityTrimmerSettings.UpdateSettings(trimmerEnabled, list, list2);
	}

	public static string[] GetUrlFoldersRequiringTrim(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings pluggableSocialSecurityTrimmerSettings = proxy.GetPluggableSocialSecurityTrimmerSettings(partitionID);
		List<string> list = pluggableSocialSecurityTrimmerSettings.UrlsToTrim.ConvertAll((Uri url) => url.AbsoluteUri);
		return list.ToArray();
	}

	public static string[] GetUrlFoldersToAlwaysAllow(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings pluggableSocialSecurityTrimmerSettings = proxy.GetPluggableSocialSecurityTrimmerSettings(partitionID);
		List<string> list = pluggableSocialSecurityTrimmerSettings.UrlsToAllow.ConvertAll((Uri url) => url.AbsoluteUri);
		return list.ToArray();
	}

	public PluggableSocialSecurityTrimmerManager()
	{
	}
}
