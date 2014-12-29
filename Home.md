**1.Finding SharePoint version using JavaScript:**

`_spPageContextInfo.webUIVersion`

**2. Two most useful JavaScript objects provided by SharePoint:**

` ctx, _spPageContextInfo`

**3. How to get a SharePoint list item using CAML Query and JavaScript client object model**

     SP.SOD.executeFunc('sp.js', 'SP.ClientContext', function() {

    //preparing url dynamically

    var documentURL = window.location.protocol + '//' + window.location.host + '/';

    var clientContext = new SP.ClientContext(documentURL);

    var oList = clientContext.get_web().get_lists().getByTitle('ListTitle');

    var camlQuery = new SP.CamlQuery();

    camlQuery.set_viewXml('<View><Query><Where><Eq><FieldRef Name=\'Title\'/>' +
        '<Value Type=\'Text\'>Test</Value></Eq></Where></Query></View>');
    this.collListItem = oList.getItems(camlQuery);

    clientContext.load(collListItem);

    clientContext.executeQueryAsync(function() {

            var listItemTitle = '';

            var listItemEnumerator = collListItem.getEnumerator();

            while (listItemEnumerator.moveNext()) {

                var oListItem = listItemEnumerator.get_current();

                listItemTitle = 'ID: ' + oListItem.get_id() + 'Title: ' + oListItem.get_item('Title');
            }

        },
        function(err) {

        });
    });

**4. How to make JQuery AJAX Method synchronous?**

Adding property `async:false `makes AJAX method synchronous

Example:

 `$.ajax({`
        `url: "",`
        `method: "GET",`
        `async: false,`
        `contentType: "application/json;odata=verbose",`
        `headers: {`
            `"accept": "application/json; odata=verbose"`
        `},`
        `success: function(data) {            `
        `},`
        `error: function() {}`
     `});`

**5. How to make JSOM method `executeQueryAsync `synchronous using JQuery?**

Since there is no alternative available, We can use jQuery to make it synchronous.

Example:

        $.when(getTitle()).done(function(title) {

         console.log(title);

        }).fail(function(err) {

        return;

        });

        function getTitle(){

        var titleString = $.Deferred();

        SP.SOD.executeFunc('sp.js', 'SP.ClientContext', function() {

        //preparing url dynamically

        var documentURL = window.location.protocol + '//' + window.location.host + '/';

        var clientContext = new SP.ClientContext(documentURL);

        var oList = clientContext.get_web().get_lists().getByTitle('ListTitle');

        var camlQuery = new SP.CamlQuery();

        camlQuery.set_viewXml('<View><Query><Where><Eq><FieldRef Name=\'Title\'/>' +
        '<Value Type=\'Text\'>Test</Value></Eq></Where></Query></View>');
        this.collListItem = oList.getItems(camlQuery);

        clientContext.load(collListItem);

        clientContext.executeQueryAsync(function() {

            var listItemTitle = '';

            var listItemEnumerator = collListItem.getEnumerator();

            while (listItemEnumerator.moveNext()) {

                var oListItem = listItemEnumerator.get_current();

                listItemTitle =  oListItem.get_item('Title');

                titleString.resolve(listItemTitle);

            }

        },
        function(err) {
             titleString.reject(err);
        });
        });
        return titleString ;
        }


**CAML Query for getting data from managed metada columns of a list in SharePoint**

`SP.SOD.executeFunc('sp.js', 'SP.ClientContext', function() {`
         `var documentURL = window.location.protocol + '//' + window.location.host + '/';`

         `var clientContext = new SP.ClientContext(documentURL);`
         `var oList = clientContext.get_web().get_lists().getByTitle('ListName');`


         `var camlQuery = new SP.CamlQuery();`
         `camlQuery.set_viewXml('<View><Query><Where>' +`
             `'<Eq><FieldRef Name="Audience" /><Value Type="TaxonomyFieldType">Business User</Value></Eq>' +   `
             `'</Where></Query></View>');`

         `this.collListItem = oList.getItems(camlQuery);`
         `clientContext.load(collListItem, 'Include(Title, Audience)');`
         `clientContext.executeQueryAsync(function() {`
                 `var listItemEnumerator = collListItem.getEnumerator();`
                 `while (listItemEnumerator.moveNext()) {`
                     `var oListItem = listItemEnumerator.get_current();`
                     `var title = oListItem.get_item('Title');`
                     `var audience = oListItem.get_item('Audience')["Label"];//managed metadata column`

                     `console.log(title + audience);`

                     
             `},`
             `function(err) {`
                 `console.log(err);`

             `});`
     `});`