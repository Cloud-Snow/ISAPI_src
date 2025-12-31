using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.ServiceModel.Web;
using System.Web;
using System.Web.Script.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class OWAGetPersona
{
	private HttpRequest m_request;

	private OutgoingWebResponseContext m_responseCtx;

	private string m_userAccount;

	private UserProfile m_userProfile;

	private string[] m_commonAttributions = new string[1] { "0" };

	internal OWAGetPersona(HttpRequest request, OutgoingWebResponseContext responseCtx)
	{
		m_request = request;
		m_responseCtx = responseCtx;
		ProcessRequest();
	}

	private void ProcessRequest()
	{
		GetTargetUserAccount();
		GetUserProfile();
	}

	private void GetTargetUserAccount()
	{
		Stream bufferlessInputStream = m_request.GetBufferlessInputStream();
		StreamReader reader = new StreamReader(bufferlessInputStream);
		JsonReader jsonReader = new JsonReader(reader, null);
		object value = null;
		Dictionary<string, object> dictionary = jsonReader.ReadDictionary();
		if (dictionary == null || !dictionary.TryGetValue("Body", out value))
		{
			ULS.SendTraceTag(6394339u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetTargetUserAccount: either http request is nulll or failed to find JSON object 'Body'");
		}
		if (!(value is Dictionary<string, object> dictionary2) || !dictionary2.TryGetValue("EmailAddress", out value))
		{
			ULS.SendTraceTag(6394368u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetTargetUserAccount: failed to find JSON object 'Body.EmailAddress' in the request");
		}
		if (!(value is Dictionary<string, object> dictionary3) || !dictionary3.TryGetValue("EmailAddress", out value))
		{
			ULS.SendTraceTag(6394369u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetTargetUserAccount: failed to find JSON object 'Body.EmailAddress.EmailAddress' in the request");
		}
		string text = value as string;
		if (string.IsNullOrEmpty(text) || SPContext.Current == null || SPContext.Current.Web == null)
		{
			ULS.SendTraceTag(6394370u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetTargetUserAccount: email JSON object 'Body.EmailAddress.EmailAddress' is empty or SPContext.Current/SPContext.Current.Web is null");
		}
		SPPrincipalInfo sPPrincipalInfo = SPUtility.ResolvePrincipal(SPContext.Current.Web, text, SPPrincipalType.All, SPPrincipalSource.All, null, inputIsEmailOnly: false);
		if (sPPrincipalInfo == null)
		{
			ULS.SendTraceTag(6394371u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetTargetUserAccount: failed to get user profile for email [{0}].", text);
		}
		m_userAccount = sPPrincipalInfo.LoginName;
	}

	private void GetUserProfile()
	{
		if (string.IsNullOrEmpty(m_userAccount))
		{
			ULS.SendTraceTag(6394372u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetUserProfile: user account is null or empty");
		}
		SPServiceContext current = SPServiceContext.Current;
		if (current != null)
		{
			try
			{
				UserProfileManager userProfileManager = new UserProfileManager(current);
				m_userProfile = userProfileManager.GetUserProfile(m_userAccount);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6394373u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetUserProfile: Error getting the user profile for user [{0}]. Exception: {1}", m_userAccount, ex.Message);
			}
		}
		if (m_userProfile == null)
		{
			ULS.SendTraceTag(6394374u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAWebService.GetUserProfile: failed to get user profile for user [{0}]", m_userAccount);
		}
	}

	private string GetUserProfilePropertyValue(string propName)
	{
		if (m_userProfile == null)
		{
			ULS.SendTraceTag(6394375u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetUserProfilePropertyValue: user profile is null");
			return string.Empty;
		}
		ProfileValueCollectionBase profileValueCollection = m_userProfile.GetProfileValueCollection(propName);
		if (profileValueCollection == null)
		{
			ULS.SendTraceTag(6394376u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetUserProfilePropertyValue: profile value collection is null for propName [{0}]", propName);
			return string.Empty;
		}
		return profileValueCollection.Value as string;
	}

	private void CreateGetPersonaResponse_Email(Dictionary<string, object> parent, string propValue)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Name", propValue);
		dictionary.Add("EmailAddress", propValue);
		dictionary.Add("RoutingType", "SMTP");
		dictionary.Add("MailboxType", "Mailbox");
		parent.Add("EmailAddress", dictionary);
		object[] value = new object[1] { dictionary };
		parent.Add("EmailAddresses", value);
		Dictionary<string, object> dictionary2 = new Dictionary<string, object>();
		dictionary2.Add("Value", dictionary);
		dictionary2.Add("Attributions", m_commonAttributions);
		value = new object[1] { dictionary2 };
		parent.Add("Emails1Array", value);
	}

	private void CreateGetPersonaResponse_ImAddress(Dictionary<string, object> parent, string propValue)
	{
		string value = string.Format(CultureInfo.InvariantCulture, "sip:{0}", new object[1] { propValue });
		parent.Add("ImAddress", value);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Value", value);
		dictionary.Add("Attributions", m_commonAttributions);
		object[] value2 = new object[1] { dictionary };
		parent.Add("ImAddressesArray", value2);
	}

	private void CreateGetPersonaResponse_AttributionsArray(Dictionary<string, object> parent)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Id", "0");
		dictionary.Add("SourceId", new Dictionary<string, string> { { "Id", "AAUQAHj4m9SlmsNIlZ8ri5togg4=" } });
		dictionary.Add("DisplayName", "GAL");
		dictionary.Add("IsHidden", false);
		dictionary.Add("FolderId", null);
		dictionary.Add("FolderName", null);
		object[] value = new object[1] { dictionary };
		parent.Add("AttributionsArray", value);
	}

	private void CreateGetPersonaResponse_DisplayNamesArray(Dictionary<string, object> parent, string propValue)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Value", propValue);
		dictionary.Add("Attributions", m_commonAttributions);
		object[] value = new object[1] { dictionary };
		parent.Add("DisplayNamesArray", value);
	}

	private void CreateGetPersonaResponse_BusinessPhoneNumbersArray(Dictionary<string, object> parent, string propValue)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Number", propValue);
		dictionary.Add("Type", "Business");
		dictionary.Add("NormalizedNumber", propValue);
		Dictionary<string, object> dictionary2 = new Dictionary<string, object>();
		dictionary2.Add("Value", dictionary);
		dictionary2.Add("Attributions", m_commonAttributions);
		object[] value = new object[1] { dictionary2 };
		parent.Add("BusinessPhoneNumbersArray", value);
	}

	private void CreateGetPersonaResponse_OfficeLocationsArray(Dictionary<string, object> parent, string propValue)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Value", propValue);
		dictionary.Add("Attributions", m_commonAttributions);
		object[] value = new object[1] { dictionary };
		parent.Add("OfficeLocationsArray", value);
	}

	private void CreateGetPersonaResponse_Title(Dictionary<string, object> parent, string propValue)
	{
		parent.Add("Title", propValue);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Value", propValue);
		dictionary.Add("Attributions", m_commonAttributions);
		object[] value = new object[1] { dictionary };
		parent.Add("TitlesArray", value);
	}

	private void CreateGetPersonaResponse_Department(Dictionary<string, object> parent, string propValue)
	{
		parent.Add("Department", propValue);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Value", propValue);
		dictionary.Add("Attributions", m_commonAttributions);
		object[] value = new object[1] { dictionary };
		parent.Add("DepartmentsArray", value);
	}

	private void CreateGetPersonaResponse_Persona(Dictionary<string, object> parent, string propValue)
	{
		parent.Add("PersonaTypeString", "Person");
		parent.Add("DisplayName", propValue);
		parent.Add("DisplayNameFirstLast", propValue);
		parent.Add("DisplayNameLastFirst", propValue);
	}

	private MemoryStream CreateResponseStream(string responseStr)
	{
		if (string.IsNullOrEmpty(responseStr))
		{
			ULS.SendTraceTag(6394377u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OWAGetPersona.CreateResponseStream: empty response while servering GetPersona call with SharePoint local data, fall back to calling OWA.");
			return null;
		}
		MemoryStream memoryStream = new MemoryStream();
		StreamWriter streamWriter = new StreamWriter(memoryStream);
		streamWriter.Write(responseStr);
		streamWriter.Flush();
		memoryStream.Position = 0L;
		m_responseCtx.StatusCode = HttpStatusCode.OK;
		m_responseCtx.ContentType = "application/json; charset=utf-8";
		ULS.SendTraceTag(6394378u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OWAGetPersona.CreateResponseStream: successfully servering GetPersona call with SharePoint local data without calling OWA.");
		return memoryStream;
	}

	internal MemoryStream GetResponse()
	{
		using SPMonitoredScope scope = new SPMonitoredScope("OWAGetPersona:GetResponse", 30000u, new SPExecutionTimeCounter());
		ULS.SendTraceTag(6394379u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Entering OWAGetPersona:GetResponse");
		string responseStr = string.Empty;
		try
		{
			if (m_userProfile == null)
			{
				ULS.SendTraceTag(6394380u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona:GetResponse: user profile is null");
				return null;
			}
			string displayName = m_userProfile.DisplayName;
			string empty = string.Empty;
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			CreateGetPersonaResponse_Persona(dictionary, displayName);
			empty = GetUserProfilePropertyValue("WorkEmail");
			if (!string.IsNullOrEmpty(empty))
			{
				CreateGetPersonaResponse_Email(dictionary, empty);
			}
			empty = GetUserProfilePropertyValue("SPS-SipAddress");
			if (!string.IsNullOrEmpty(empty))
			{
				CreateGetPersonaResponse_ImAddress(dictionary, empty);
			}
			CreateGetPersonaResponse_AttributionsArray(dictionary);
			empty = displayName;
			if (!string.IsNullOrEmpty(empty))
			{
				CreateGetPersonaResponse_DisplayNamesArray(dictionary, empty);
			}
			empty = GetUserProfilePropertyValue("WorkPhone");
			if (!string.IsNullOrEmpty(empty))
			{
				CreateGetPersonaResponse_BusinessPhoneNumbersArray(dictionary, empty);
			}
			empty = GetUserProfilePropertyValue("Office");
			if (!string.IsNullOrEmpty(empty))
			{
				CreateGetPersonaResponse_OfficeLocationsArray(dictionary, empty);
			}
			empty = GetUserProfilePropertyValue("Title");
			if (!string.IsNullOrEmpty(empty))
			{
				CreateGetPersonaResponse_Title(dictionary, empty);
			}
			empty = GetUserProfilePropertyValue("Department");
			if (!string.IsNullOrEmpty(empty))
			{
				CreateGetPersonaResponse_Department(dictionary, empty);
			}
			Dictionary<string, object> dictionary2 = new Dictionary<string, object>();
			dictionary2.Add("ResponseCode", "NoError");
			dictionary2.Add("ResponseClass", "Success");
			dictionary2.Add("Persona", dictionary);
			Dictionary<string, object> dictionary3 = new Dictionary<string, object>();
			dictionary3.Add("Body", dictionary2);
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			responseStr = javaScriptSerializer.Serialize(dictionary3);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6394381u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWAGetPersona.GetResponse: Error constructing JSON repsponse. Exception: {0}", ex.Message);
		}
		MemoryStream result = CreateResponseStream(responseStr);
		ULS.SendTraceTag(6394382u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Leaving OWAGetPersona.GetResponse, execution time = {0}", OWAWebService.GetExecutionTime(scope));
		return result;
	}
}
