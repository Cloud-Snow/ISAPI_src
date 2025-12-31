using System;
using System.Collections.Generic;
using System.Data.Services.Client;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Office.Server.Directory;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Groups;

internal static class FederatedDirectoryUtilities
{
	internal class ErrorHandling
	{
		[DataContract]
		private class ODataError
		{
			[DataMember(Name = "odata.error")]
			public Error Error { get; set; }
		}

		[DataContract]
		private class Error
		{
			[DataMember(Name = "code")]
			public string Code { get; set; }

			[DataMember(Name = "message")]
			public Message Message { get; set; }
		}

		[DataContract]
		private class Message
		{
			[DataMember(Name = "lang")]
			public string Language { get; set; }

			[DataMember(Name = "value")]
			public string Value { get; set; }
		}

		internal static bool ShouldExceptionCauseEvent(Exception ex)
		{
			bool result = false;
			try
			{
				if (ex == null)
				{
					ULS.SendTraceTag(7161417u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "ShouldExceptionCauseEvent: Supplied exception was null.");
				}
				else
				{
					string errorMessage = null;
					if (TryGetErrorMessageFromException(ex, out errorMessage))
					{
						string errorCode = null;
						if (TryParseErrorCodeFromExceptionMessage(errorMessage, out errorCode))
						{
							result = IsErrorCodeExceptional(errorCode);
							ULS.SendTraceTag(7161418u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "ShouldExceptionCauseEvent: Should emit: '{0}' Error code: '{1}'.", result.ToString(CultureInfo.InvariantCulture), errorCode);
						}
						else
						{
							ULS.SendTraceTag(7161419u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "ShouldExceptionCauseEvent: Failed to get error code from error message.");
						}
					}
					else
					{
						ULS.SendTraceTag(7161420u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "ShouldExceptionCauseEvent: Failed to get error message from exception.");
					}
				}
			}
			catch (Exception ex2)
			{
				result = false;
				ULS.SendTraceTag(7161421u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "ShouldExceptionCauseEvent: Failure processing exception. Exception: '{0}' Input exception: '{1}'.", ex2.ToString(), (ex == null) ? "Supplied exception was null" : ex.ToString());
			}
			return result;
		}

		private static bool IsErrorCodeExceptional(string errorCode)
		{
			bool result = false;
			if (string.IsNullOrEmpty(errorCode))
			{
				ULS.SendTraceTag(7161422u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsErrorCodeExceptional: Error code was null or empty.");
			}
			else if (string.Equals(errorCode, "Service_InternalServerError", StringComparison.OrdinalIgnoreCase))
			{
				result = true;
			}
			return result;
		}

		private static bool TryGetErrorMessageFromException(Exception ex, out string errorMessage)
		{
			bool result = false;
			errorMessage = null;
			try
			{
				if (ex == null)
				{
					ULS.SendTraceTag(7161423u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "TryGetErrorMessageFromException: Supplied exception was null.");
				}
				else if (!(ex is DataServiceQueryException ex2))
				{
					ULS.SendTraceTag(7161424u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "TryGetErrorMessageFromException: Supplied exception is not a DataServiceQueryException.");
				}
				else if (ex2.Response == null)
				{
					ULS.SendTraceTag(7161425u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "TryGetErrorMessageFromException: DataServiceQueryException has null response.");
				}
				else if (ex2.Response.Error == null)
				{
					ULS.SendTraceTag(7161426u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "TryGetErrorMessageFromException: DataServiceQueryException response has null error.");
				}
				else if (string.IsNullOrEmpty(ex2.Response.Error.Message))
				{
					ULS.SendTraceTag(7161427u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "TryGetErrorMessageFromException: DataServiceQueryException response error has null or empty message.");
				}
				else
				{
					ULS.SendTraceTag(7161428u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "TryGetErrorMessageFromException: DataServiceQueryException response error has a message. Message: '{0}'", ex2.Response.Error.Message);
					errorMessage = ex2.Response.Error.Message;
					result = true;
				}
			}
			catch (Exception ex3)
			{
				result = false;
				errorMessage = null;
				ULS.SendTraceTag(7161429u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "TryGetErrorMessageFromException: Failed to get message from exception due to exception. Input Exception: '{0}' Parsing exception: '{1}'", ex.ToString(), ex3.ToString());
			}
			return result;
		}

		private static bool TryParseErrorCodeFromExceptionMessage(string errorFromException, out string errorCode)
		{
			bool result = false;
			errorCode = null;
			try
			{
				if (string.IsNullOrEmpty(errorFromException))
				{
					ULS.SendTraceTag(7161430u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "TryParseErrorCodeFromExceptionMessage: Supplied error message was null or empty. Message: '{0}'", errorFromException ?? "Null");
				}
				else if (TryParseErrorCodeAsJson(errorFromException, out errorCode))
				{
					ULS.SendTraceTag(7161431u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "TryParseErrorCodeFromExceptionMessage: Got an error code parsing the message as JSON. Exception message: '{0}' Error code: '{1}'.", errorFromException, errorCode);
					result = true;
				}
				else if (TryParseErrorCodeAsXml(errorFromException, out errorCode))
				{
					ULS.SendTraceTag(7161432u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "TryParseErrorCodeFromExceptionMessage: Got an error code parsing the message as XML. Exception message: '{0}' Error code: '{1}'.", errorFromException, errorCode);
					result = true;
				}
				else
				{
					ULS.SendTraceTag(7161433u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "TryParseErrorCodeFromExceptionMessage: Unable to parse error code from federated directory exception message. Exception message: '{0}'.", errorFromException);
				}
			}
			catch (Exception ex)
			{
				result = false;
				errorCode = null;
				ULS.SendTraceTag(7161434u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "TryParseErrorCodeFromExceptionMessage: Failed to parse error code from federated directory exception message with exception. Exception message: '{0}' Exception: '{1}'.", errorFromException, ex.ToString());
			}
			return result;
		}

		private static bool TryParseErrorCodeAsXml(string errorFromException, out string errorCode)
		{
			bool result = false;
			errorCode = null;
			try
			{
				if (string.IsNullOrEmpty(errorFromException))
				{
					ULS.SendTraceTag(7161435u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "TryParseErrorCodeAsXml: Supplied error message was null or empty. Message: '{0}'", errorFromException ?? "Null");
				}
				else
				{
					using StringReader input = new StringReader(errorFromException);
					using XmlReader xmlReader = XmlReader.Create(input);
					if (xmlReader == null)
					{
						throw new InvalidOperationException("XmlReader was null.");
					}
					XDocument xDocument = XDocument.Load(xmlReader);
					if (xDocument == null)
					{
						throw new InvalidOperationException("XDocument.Load result was null.");
					}
					XName xName = XName.Get("code", "http://schemas.microsoft.com/ado/2007/08/dataservices/metadata");
					if (xName == null)
					{
						throw new InvalidOperationException("XName was null.");
					}
					ULS.SendTraceTag(7161436u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "TryParseErrorCodeAsXml: Finding element using XName. XName: '{0}'.", xName.ToString());
					XElement xElement = xDocument.Descendants(xName).FirstOrDefault();
					if (xElement == null)
					{
						ULS.SendTraceTag(7161437u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "TryParseErrorCodeAsXml: XElement for XName was null. XName: '{0}'.", xName.ToString());
					}
					else if (string.IsNullOrEmpty(xElement.Value))
					{
						ULS.SendTraceTag(7161438u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "TryParseErrorCodeAsXml: DataServiceQueryException XML error code element was null or empty. Value: '{0}'.", xElement.Value ?? "Null");
					}
					else
					{
						ULS.SendTraceTag(7161439u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "TryParseErrorCodeAsXml: Parsed DataServiceQueryException XML error code element. Value: '{0}'.", xElement.Value);
						errorCode = xElement.Value;
						result = true;
					}
				}
			}
			catch (Exception ex)
			{
				result = false;
				errorCode = null;
				ULS.SendTraceTag(7161440u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "TryParseErrorCodeAsXml: Failed to parse error string as XML. Error string: '{0}' Exception: '{1}'.", errorFromException, ex.ToString());
			}
			return result;
		}

		private static bool TryParseErrorCodeAsJson(string errorFromException, out string errorCode)
		{
			bool result = false;
			errorCode = null;
			try
			{
				if (string.IsNullOrEmpty(errorFromException))
				{
					ULS.SendTraceTag(7161441u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "TryParseErrorCodeAsJson: Supplied error message was null or empty. Message: '{0}'", errorFromException ?? "Null");
				}
				else
				{
					byte[] bytes = Encoding.Unicode.GetBytes(errorFromException);
					MemoryStream stream = new MemoryStream(bytes);
					DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(ODataError));
					ODataError oDataError = (ODataError)dataContractJsonSerializer.ReadObject(stream);
					if (oDataError == null)
					{
						ULS.SendTraceTag(7161442u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "TryParseErrorCodeAsJson: Could not deserialize error from JSON. Error string: '{0}'.", errorFromException);
					}
					else if (oDataError.Error == null)
					{
						ULS.SendTraceTag(7161443u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "TryParseErrorCodeAsJson: Error was null. Error string: '{0}'.", errorFromException);
					}
					else if (string.IsNullOrEmpty(oDataError.Error.Code))
					{
						ULS.SendTraceTag(7161472u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "TryParseErrorCodeAsJson: Error code was null or empty. Error string: '{0}' Error code: '{1}'.", errorFromException, oDataError.Error.Code ?? "Null");
					}
					else
					{
						ULS.SendTraceTag(7161473u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "TryParseErrorCodeAsJson: Parsed error code from JSON. Error string: '{0}' Error code: '{1}'.", errorFromException, oDataError.Error.Code);
						errorCode = oDataError.Error.Code;
						result = true;
					}
				}
			}
			catch (Exception ex)
			{
				result = false;
				errorCode = null;
				ULS.SendTraceTag(7161474u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "TryParseErrorCodeAsJson: Failed to parse error string as JSON. Error string: '{0}' Exception: '{1}'.", errorFromException, ex.ToString());
			}
			return result;
		}
	}

	public static SPClaim CreateGroupClaimFromId(Guid groupId)
	{
		return new SPClaim(FederatedDirectoryClaimProvider.UnifiedGroupClaimType, groupId.ToString(), FederatedDirectoryClaimProvider.UnifiedGroupClaimValueType, SPOriginalIssuers.Format(SPOriginalIssuerType.ClaimProvider, FederatedDirectoryClaimProvider.InternalName));
	}

	public static GroupRequestSchema GetGroupRequestSchema()
	{
		GroupRequestSchema groupRequestSchema = new GroupRequestSchema();
		groupRequestSchema.Properties.Add(DirectoryObject.BuiltInSchema.Properties.DisplayName);
		groupRequestSchema.Properties.Add(DirectoryObject.BuiltInSchema.Properties.Alias);
		groupRequestSchema.Properties.Add(DirectoryObject.BuiltInSchema.Properties.Mail);
		groupRequestSchema.Properties.Add("Description");
		return groupRequestSchema;
	}

	internal static string[] GetGroupAdminEmails(Guid groupId, SPWeb web)
	{
		List<string> list = new List<string>();
		IEnumerable<User> enumerable = null;
		try
		{
			DirectorySession directorySession = new DirectorySession();
			GroupRequestSchema groupRequestSchema = new GroupRequestSchema();
			groupRequestSchema.Links.Add(new LinkRequestSchema
			{
				Name = Group.BuiltInSchema.Links.Owners
			});
			Group obj = directorySession.GetGroup(groupId, groupRequestSchema);
			UserRequestSchema userRequestSchema = new UserRequestSchema();
			userRequestSchema.Properties.Add(DirectoryObject.BuiltInSchema.Properties.PrincipalName);
			List<Guid> list2 = new List<Guid>();
			foreach (Link owner in obj.Owners)
			{
				list2.Add(owner.TargetObjectId);
			}
			enumerable = directorySession.GetUsers(list2, userRequestSchema);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8185808u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, $"GetGroupAdminEmails: Unable to retrieve admin user ids: {ex.ToString()}");
			return new string[0];
		}
		bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
		try
		{
			web.AllowUnsafeUpdates = true;
			foreach (User item in enumerable)
			{
				string text = "[NameUnknown]";
				try
				{
					text = item.PrincipalName;
					SPUser sPUser = web.EnsureUser(text);
					if (sPUser != null)
					{
						if (!string.IsNullOrWhiteSpace(sPUser.Email))
						{
							list.Add(sPUser.Email);
						}
						else
						{
							ULS.SendTraceTag(8185809u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "GetGroupAdminEmails: No email address found for user: " + text);
						}
					}
					else
					{
						ULS.SendTraceTag(8185810u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "GetGroupAdminEmails: Could not retrieve user from web: " + text);
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(8185811u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, $"GetGroupAdminEmails: Could not retrieve user from web: {text}. Exception: {ex2.ToString()}");
				}
			}
		}
		finally
		{
			web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
		return list.ToArray();
	}

	public static UserRequestSchema GetUserRequestSchema()
	{
		UserRequestSchema userRequestSchema = new UserRequestSchema();
		userRequestSchema.Links.Add(new LinkRequestSchema
		{
			Name = "Membership",
			Count = 1000,
			IncludeTotalCount = true
		});
		userRequestSchema.Links.Add(new LinkRequestSchema
		{
			Name = "Ownership",
			Count = 1000,
			IncludeTotalCount = true
		});
		return userRequestSchema;
	}

	public static string AppendCorrelationId(string baseMessage)
	{
		string text = baseMessage ?? string.Empty;
		try
		{
			Guid guid = ULS.CorrelationGetVisibleID();
			if (string.IsNullOrEmpty(baseMessage))
			{
				ULS.SendTraceTag(6169885u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "AppendCorrelationId: Supplied string was null or empty.", baseMessage ?? "Null");
			}
			text = string.Format(CultureInfo.InvariantCulture, "{0} Correlation ID: '{1}'", new object[2]
			{
				baseMessage ?? string.Empty,
				guid.ToString()
			});
			ULS.SendTraceTag(6169886u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "AppendCorrelationId: Input: '{0}' Output: '{1}'.", baseMessage ?? "Null", text);
		}
		catch (Exception ex)
		{
			text = baseMessage ?? string.Empty;
			ULS.SendTraceTag(6169887u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "AppendCorrelationId: Failure appending correlation ID. Exception: '{0}' Input: '{1}' Output: '{2}'.", ex.ToString(), baseMessage ?? "Null", text);
		}
		return text;
	}
}
