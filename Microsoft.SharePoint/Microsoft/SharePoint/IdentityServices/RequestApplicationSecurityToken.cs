using System.IO;
using System.Runtime.Serialization;
using System.Text;
using Microsoft.IdentityModel.S2S.Tokens;
using Microsoft.IdentityModel.Tokens;

namespace Microsoft.SharePoint.IdentityServices;

[DataContract(Name = "rst", Namespace = "http://schemas.microsoft.com/sharepoint/2011/05/securitytokenservice")]
internal sealed class RequestApplicationSecurityToken
{
	[DataMember(Name = "requestType")]
	private string _requestType;

	[DataMember(Name = "appliesTo")]
	private string _appliesTo;

	[DataMember(Name = "nameId")]
	private string _nameId;

	[DataMember(Name = "onBehalfOf")]
	private string _onBehalfOf;

	[DataMember(Name = "appContext")]
	private string _appContext;

	private JsonWebSecurityToken _cachedOnBehalfOfToken;

	public string RequestType
	{
		get
		{
			return _requestType;
		}
		set
		{
			_requestType = value;
		}
	}

	public string AppliesTo
	{
		get
		{
			return _appliesTo;
		}
		set
		{
			_appliesTo = value;
		}
	}

	public string NameId
	{
		get
		{
			return _nameId;
		}
		set
		{
			_nameId = value;
		}
	}

	public JsonWebSecurityToken OnBehalfOf
	{
		get
		{
			if (_onBehalfOf == null)
			{
				return null;
			}
			if (_cachedOnBehalfOfToken == null)
			{
				JsonWebSecurityTokenRequirement jsonWebSecurityTokenRequirement = new JsonWebSecurityTokenRequirement();
				jsonWebSecurityTokenRequirement.AllowActorToken = true;
				JsonWebSecurityTokenHandler jsonWebSecurityTokenHandler = new JsonWebSecurityTokenHandler(jsonWebSecurityTokenRequirement);
				jsonWebSecurityTokenHandler.Configuration = new SecurityTokenHandlerConfiguration();
				_cachedOnBehalfOfToken = (JsonWebSecurityToken)jsonWebSecurityTokenHandler.ReadToken(_onBehalfOf);
			}
			return _cachedOnBehalfOfToken;
		}
		set
		{
			if (value == null)
			{
				_onBehalfOf = null;
				return;
			}
			JsonWebSecurityTokenRequirement jsonWebSecurityTokenRequirement = new JsonWebSecurityTokenRequirement();
			jsonWebSecurityTokenRequirement.AllowActorToken = true;
			JsonWebSecurityTokenHandler jsonWebSecurityTokenHandler = new JsonWebSecurityTokenHandler(jsonWebSecurityTokenRequirement);
			jsonWebSecurityTokenHandler.Configuration = new SecurityTokenHandlerConfiguration();
			_onBehalfOf = jsonWebSecurityTokenHandler.WriteTokenAsString(value);
			_cachedOnBehalfOfToken = null;
		}
	}

	public string ApplicationContext
	{
		get
		{
			return _appContext;
		}
		set
		{
			_appContext = value;
		}
	}

	public override string ToString()
	{
		DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(RequestApplicationSecurityToken));
		using MemoryStream memoryStream = new MemoryStream();
		dataContractSerializer.WriteObject(memoryStream, this);
		return Encoding.UTF8.GetString(memoryStream.ToArray());
	}
}
