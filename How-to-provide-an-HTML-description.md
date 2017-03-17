Starting with Outlook 2010, Outlook can now recognize HTML formatted content in an iCalendar. 

Here are the steps to add an alternate description in HTML with ical4j:

+ Create a ParameterList containing a XParameter("FMTTYPE", "text/html").
+ Create a XProperty with name "X-ALT-DESC", FMTTYPE parameterList and html.
+ Add the XProperty to your VEvent.

Example code:

        ICalendar iCalendar = new ICalendar();

        HostInfo hostInfo = new SimpleHostInfo("myHostName");
        UidGenerator ug = new UidGenerator(hostInfo, "1");
        TimeZoneRegistry registry = TimeZoneRegistryFactory.getInstance().createRegistry();
        VTimeZone tz = registry.getTimeZone("US/Eastern").getVTimeZone();
        TzId tzParam = new TzId(tz.getProperties().getProperty(Property.TZID).getValue());
        iCalendar.getProperties().add(new ProdId("-//MyCalendarApp v1.0//EN"));
        iCalendar.getProperties().add(Version.VERSION_2_0);
        iCalendar.getProperties().add(CalScale.GREGORIAN);
        iCalendar.getComponents().add(tz);

        //Outlook uses a custom property to display HTML called the X-ALT-DESC property

        ParameterList htmlParameters = new ParameterList();
        XParameter fmtTypeParameter = new XParameter("FMTTYPE", "text/html");
        htmlParameters.add(fmtTypeParameter);
        
        DateTime startTime, endTime;
        try {
            startTime = new DateTime("20171127T150000");
            endTime = new DateTime("20171127T160000");
        } catch (ParseException pe) {
            // yyyymmddTHHmmss is the correct format, but to make the compiler happy...
            startTime = new DateTime();
            endTime = startTime;
        }

        VEvent vevent = new VEvent(startTime, endTime, "Scott's Birthday Party");
        vevent.getProperties().add(ug.generateUid());
        vevent.getProperties().getProperty(Property.DTSTAMP).getParameters().add(tzParam);
        vevent.getProperties().getProperty(Property.DTSTART).getParameters().add(tzParam);
        vevent.getProperties().getProperty(Property.DTEND).getParameters().add(tzParam);
        vevent.getProperties().add(new Location("Overmountain Shelter on the AT"));
        vevent.getProperties().add(new Description("See ya there!"));

        String html = "<font color=#ff0000>You will this description instead of the text version if you have Outlook!</font>";
        XProperty htmlProp = new XProperty("X-ALT-DESC", htmlParameters, html);
        vevent.getProperties().add(htmlProp);
        iCalendar.getComponents().add(vevent);