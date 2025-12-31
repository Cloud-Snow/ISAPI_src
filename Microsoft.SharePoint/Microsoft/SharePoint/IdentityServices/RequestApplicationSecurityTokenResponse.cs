using System;
using System.Collections.ObjectModel;
using System.IO;
using System.IdentityModel.Selectors;
using System.IdentityModel.Tokens;
using System.Runtime.Serialization;
using System.Text;
using Microsoft.IdentityModel.S2S.Tokens;
using Microsoft.IdentityModel.Tokens;

namespace Microsoft.SharePoint.IdentityServices;

[DataContract(Name = "rstr", Namespace = "http://schemas.microsoft.com/sharepoint/2011/05/securitytokenservice")]
internal sealed class RequestApplicationSecurityTokenResponse
{
	internal sealed class NonValidatingJsonWebSecurityTokenHandler : JsonWebSecurityTokenHandler
	{
		private sealed class NonValidatingIssuerTokenResolver : Microsoft.IdentityModel.Tokens.IssuerTokenResolver
		{
			private sealed class NotImplementedSecurityToken : SecurityToken
			{
				internal static readonly NotImplementedSecurityToken Singleton = new NotImplementedSecurityToken();

				public override string Id
				{
					get
					{
						throw new NotImplementedException();
					}
				}

				public override ReadOnlyCollection<SecurityKey> SecurityKeys
				{
					get
					{
						throw new NotImplementedException();
					}
				}

				public override DateTime ValidFrom
				{
					get
					{
						throw new NotImplementedException();
					}
				}

				public override DateTime ValidTo
				{
					get
					{
						throw new NotImplementedException();
					}
				}

				private NotImplementedSecurityToken()
				{
				}
			}

			internal static readonly NonValidatingIssuerTokenResolver Default = new NonValidatingIssuerTokenResolver();

			private NonValidatingIssuerTokenResolver()
			{
			}

			protected override bool TryResolveTokenCore(SecurityKeyIdentifier keyIdentifier, out SecurityToken token)
			{
				token = NotImplementedSecurityToken.Singleton;
				return true;
			}
		}

		internal NonValidatingJsonWebSecurityTokenHandler()
			: base(new JsonWebSecurityTokenRequirement
			{
				AllowActorToken = true
			})
		{
			base.Configuration = new Microsoft.IdentityModel.Tokens.SecurityTokenHandlerConfiguration();
			base.Configuration.IssuerTokenResolver = NonValidatingIssuerTokenResolver.Default;
			base.Configuration.AudienceRestriction = new Microsoft.IdentityModel.Tokens.AudienceRestriction(AudienceUriMode.Never);
		}

		protected override SecurityToken VerifySignature(string signingInput, string signature, string algorithm, SecurityToken signingToken)
		{
			return null;
		}
	}

	[DataMember(Name = "rawToken")]
	private string _rawToken;

	[DataMember(Name = "validFrom")]
	private DateTime _validFrom;

	[DataMember(Name = "validTo")]
	private DateTime _validTo;

	[DataMember(Name = "proofKey")]
	private string _requestedProofKey;

	private JsonWebSecurityToken _cachedToken;

	public string RawToken => _rawToken;

	public string RequestedProofKey
	{
		get
		{
			return _requestedProofKey;
		}
		internal set
		{
			_requestedProofKey = value;
		}
	}

	public JsonWebSecurityToken Token
	{
		get
		{
			if (_rawToken == null)
			{
				return null;
			}
			if (_cachedToken == null)
			{
				JsonWebSecurityTokenHandler jsonWebSecurityTokenHandler = new NonValidatingJsonWebSecurityTokenHandler();
				_cachedToken = (JsonWebSecurityToken)jsonWebSecurityTokenHandler.ReadToken(_rawToken);
			}
			return _cachedToken;
		}
	}

	public DateTime ValidFrom => _validFrom;

	public DateTime ValidTo => _validTo;

	public RequestApplicationSecurityTokenResponse(string securityTokenString, DateTime validFrom, DateTime validTo)
	{
		_rawToken = securityTokenString;
		_validFrom = validFrom;
		_validTo = validTo;
	}

	public override string ToString()
	{
		DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(RequestApplicationSecurityTokenResponse));
		using MemoryStream memoryStream = new MemoryStream();
		dataContractSerializer.WriteObject(memoryStream, this);
		return Encoding.UTF8.GetString(memoryStream.ToArray());
	}
}
