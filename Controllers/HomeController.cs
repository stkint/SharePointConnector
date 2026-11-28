using Microsoft.AspNetCore.Mvc;

namespace ScaFlex.SharePointConnector.Controllers;

public class HomeController : Controller
{
    public IActionResult Index()
    {
        return Ok(new
        {
            Application = "Sca-Flex SharePoint Connector",
            Version = "1.0.0",
            Status = "Running"
        });
    }
}