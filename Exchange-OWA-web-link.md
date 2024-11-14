I want to open specific e-mail from Public folder in a browser using Microsoft.Exchange.WebServices.Data.

Link format is
https://servername/owa/{queryString}

https://xyz.domain.com/owa/?ItemID=AAIARgAAAAAAGkRzkKpmEc2byACqAC%2FEWgkAx8%2Fw3GqVbESZmlTVKpVv6wAAAAPS3gAATFxbgCnAfU2Mimtj9YT3fwAAAecF9wAALgAAAAAAGkRzkKpmEc2byACqAC%2FEWgMAx8%2Fw3GqVbESZmlTVKpVv6wAAAAPS3gAA&exvsurl=1&viewmodel=ReadMessageItem


`

            var service = new ExchangeService(ExchangeVersion.Exchange2013); // Use Exchange2013 for compatibility
            service.Credentials = new WebCredentials("domain\\username", "password");
            service.Url = new Uri("https://servername/ews/exchange.asmx");

            var servisFolder = Folder.Bind(service, WellKnownFolderName.PublicFoldersRoot);
            servisFolder.Load();

            string findFld = "<PublicFolderName>";  // like eg. "MyCompany/Servis"
            while (findFld.Contains("/"))
            {
                foreach (Folder folder in servisFolder.FindFolders(new FolderView(100)).Where(w => w.DisplayName.Equals(findFld.Substring(0, findFld.IndexOf('/')))))
                {
                    servisFolder = folder;
                    break;
                }
                findFld = findFld.Substring(findFld.IndexOf('/') + 1);
            }

            var view = new ItemView(10); // Limit to 10 items
            if (servisFolder != null)
            {
                FindItemsResults<Item> findResults = service.FindItems(servisFolder.Id, view);
                foreach (var item in findResults.Items)
                {
                    Console.WriteLine("QueryString: " + item.WebClientReadFormQueryString);
                }
            }
`


