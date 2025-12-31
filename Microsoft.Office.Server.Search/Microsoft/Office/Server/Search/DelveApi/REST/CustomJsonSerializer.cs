using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Reflection;
using System.Text;
using System.Web.Http.Filters;
using Newtonsoft.Json;
using Newtonsoft.Json.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.REST;

public sealed class CustomJsonSerializer : ActionFilterAttribute
{
	internal sealed class InternalPropertiesResolver : DefaultContractResolver
	{
		protected override IList<JsonProperty> CreateProperties(Type type, MemberSerialization memberSerialization)
		{
			List<JsonProperty> list = (from p in type.GetProperties(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)
				select base.CreateProperty(p, memberSerialization)).ToList();
			list.ForEach(delegate(JsonProperty p)
			{
				p.Writable = true;
				p.Readable = true;
			});
			return list;
		}
	}

	internal sealed class ResponseWrapper
	{
		public object d { get; set; }

		public ResponseWrapper(object response)
		{
			d = response;
		}
	}

	public bool WrapObjectToPreventJsonHijacking { get; set; }

	public bool SerializeInternalProperties { get; set; }

	public override void OnActionExecuted(HttpActionExecutedContext actionExecutedContext)
	{
		if (actionExecutedContext.Response != null && actionExecutedContext.Response.Content is ObjectContent objectContent)
		{
			object value = (WrapObjectToPreventJsonHijacking ? new ResponseWrapper(objectContent.Value) : objectContent.Value);
			JsonSerializerSettings jsonSerializerSettings = new JsonSerializerSettings();
			if (SerializeInternalProperties)
			{
				jsonSerializerSettings.ContractResolver = new InternalPropertiesResolver();
			}
			string content = JsonConvert.SerializeObject(value, jsonSerializerSettings);
			actionExecutedContext.Response.Content = new StringContent(content, Encoding.UTF8, "application/json");
		}
		base.OnActionExecuted(actionExecutedContext);
	}
}
