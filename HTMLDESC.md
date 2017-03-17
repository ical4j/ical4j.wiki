

    ParameterList htmlParameters = new ParameterList();
    XParameter fmtTypeParameter = new XParameter("FMTTYPE", "text/html");
    htmlParameters.add(fmtTypeParameter);

    ...

    String html = "<font color=#ff0000>This is some text that will be displayed in red, in newer versions of Outlook</font>";
    XProperty htmlProp = new XProperty( "X-ALT-DESC", htmlParameters, html );
    vevent.getProperties().add(htmlProp);

