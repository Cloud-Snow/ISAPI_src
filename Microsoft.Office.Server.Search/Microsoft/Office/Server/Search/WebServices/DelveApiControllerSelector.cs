using System.Collections.Generic;
using System.Net.Http;
using System.Web.Http;
using System.Web.Http.Controllers;
using System.Web.Http.Dispatcher;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.WebServices;

public sealed class DelveApiControllerSelector : IHttpControllerSelector
{
	private HttpConfiguration config;

	private HttpControllerDescriptor descriptor;

	public DelveApiControllerSelector(HttpConfiguration configuration)
	{
		config = configuration;
		descriptor = new HttpControllerDescriptor(config, "DelveApi", typeof(DelveApiController));
	}

	public IDictionary<string, HttpControllerDescriptor> GetControllerMapping()
	{
		Dictionary<string, HttpControllerDescriptor> dictionary = new Dictionary<string, HttpControllerDescriptor>();
		dictionary.Add("DelveApi", descriptor);
		return dictionary;
	}

	public HttpControllerDescriptor SelectController(HttpRequestMessage request)
	{
		return descriptor;
	}
}
