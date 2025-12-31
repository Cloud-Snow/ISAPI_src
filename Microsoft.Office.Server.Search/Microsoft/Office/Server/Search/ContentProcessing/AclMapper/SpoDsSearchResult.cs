using System;
using System.DirectoryServices;
using System.Security.Principal;
using System.Text;
using Microsoft.Ceres.Diagnostics;

namespace Microsoft.Office.Server.Search.ContentProcessing.AclMapper;

public class SpoDsSearchResult : ISpoDsSearchResult
{
	private readonly ResultPropertyCollection proprties;

	public string OnPremiseSecurityIdentifierPropertyName { get; set; }

	public string WindowsLiveNetIdPropertyName { get; set; }

	public string ObjectSidPropertyName { get; set; }

	public string OnPremiseSecurityIdentifier
	{
		get
		{
			if (!proprties.Contains(OnPremiseSecurityIdentifierPropertyName))
			{
				return null;
			}
			try
			{
				byte[] binaryForm = (byte[])proprties[OnPremiseSecurityIdentifierPropertyName][0];
				SecurityIdentifier securityIdentifier = new SecurityIdentifier(binaryForm, 0);
				return securityIdentifier.Value;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6853393u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "Exception while getting on premise security identifier from SpoDs result: {0}", ex);
				return null;
			}
		}
	}

	public string WindowsLiveNetId
	{
		get
		{
			if (!proprties.Contains(WindowsLiveNetIdPropertyName))
			{
				return null;
			}
			try
			{
				if (proprties[WindowsLiveNetIdPropertyName][0] is string result)
				{
					return result;
				}
				if (proprties[WindowsLiveNetIdPropertyName][0] is byte[] bytes)
				{
					return Encoding.ASCII.GetString(bytes);
				}
				ULS.SendTraceTag(6853394u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "The WindowsLive.Net id was neither a string, nor a byte array.");
				return null;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6853395u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "Exception while getting Windows Live id from SpoDs result: {0}", ex);
				return null;
			}
		}
	}

	public string ObjectSid
	{
		get
		{
			if (!proprties.Contains(ObjectSidPropertyName))
			{
				return null;
			}
			try
			{
				byte[] binaryForm = (byte[])proprties[ObjectSidPropertyName][0];
				SecurityIdentifier securityIdentifier = new SecurityIdentifier(binaryForm, 0);
				return securityIdentifier.Value;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6853396u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "Exception while getting Object SID from SpoDs result: {0}", ex);
				return null;
			}
		}
	}

	internal SpoDsSearchResult(ResultPropertyCollection proprties)
	{
		if (proprties == null)
		{
			throw new ArgumentNullException("proprties");
		}
		this.proprties = proprties;
		OnPremiseSecurityIdentifierPropertyName = "msOnline-OnPremiseSecurityIdentifier";
		WindowsLiveNetIdPropertyName = "spo-windowslivenetid";
		ObjectSidPropertyName = "objectSid";
	}
}
