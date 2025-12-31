using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;

namespace Microsoft.Office.Server.SocialData;

internal sealed class PluggableSocialSecurityTrimmer
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_PartitionID;

	private static Dictionary<Guid, Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmer> s_cached = new Dictionary<Guid, Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmer>();

	private PluggableSocialSecurityTrimmer(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_PartitionID = partitionID;
	}

	internal static Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmer GetTrimmer(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmer(userProfileApplicationProxy, partitionID);
	}

	internal List<Uri> Trim(List<Uri> target)
	{
		try
		{
			bool bWasThrottled = false;
			return Trim(target, out bWasThrottled);
		}
		catch
		{
			return new List<Uri>();
		}
	}

	internal List<Uri> Trim(List<Uri> target, out bool bWasThrottled)
	{
		bWasThrottled = false;
		Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings pluggableSocialSecurityTrimmerSettings = m_UserProfileApplicationProxy.GetPluggableSocialSecurityTrimmerSettings(m_PartitionID);
		if (pluggableSocialSecurityTrimmerSettings.TrimmerDisabled)
		{
			return target;
		}
		List<Uri> list = new List<Uri>();
		checked
		{
			for (int num = target.Count - 1; num >= 0; num--)
			{
				Uri uri = target[num];
				if (!pluggableSocialSecurityTrimmerSettings.UrlShouldBeTrimmed(uri))
				{
					list.Add(uri);
					target.RemoveAt(num);
				}
			}
			object[] array = null;
			try
			{
				array = PluggableSocialSecurityTrimmerManager.GetPluggableSecurityTrimmers(m_UserProfileApplicationProxy);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1731684662u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "Can't load the Pluggable Social Security Trimmers by the error '{0}'.", ex);
				return new List<Uri>();
			}
			if (array == null)
			{
				return target;
			}
			object[] array2 = array;
			foreach (object obj in array2)
			{
				if (!(obj is ISocialSecurityTrimmer socialSecurityTrimmer))
				{
					ULS.SendTraceTag(1731684663u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "Can't load one of the Pluggable Social Security Trimmers.");
					return new List<Uri>();
				}
				try
				{
					target = socialSecurityTrimmer.Trim(target);
				}
				catch (QueryThrottledException ex2)
				{
					bWasThrottled = true;
					ULS.SendTraceTag(2484099u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "Pluggable SecTrim Provider resource constraint: Can't trim specified URIs by the Social Security Trimmers named '{0}' Error '{1}'.", socialSecurityTrimmer.GetType().AssemblyQualifiedName, ex2);
					return new List<Uri>();
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(1731684664u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Monitorable, "Can't trim specified urls by the Pluggable Social Security Trimmers named '{0}' Error '{1}'.", socialSecurityTrimmer.GetType().AssemblyQualifiedName, ex3);
					return new List<Uri>();
				}
			}
			target.AddRange(list);
			return target;
		}
	}
}
