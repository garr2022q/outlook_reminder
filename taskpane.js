Office.onReady(() => {
  document.getElementById("addReminder").onclick = async () => {
    const who = document.getElementById("who").value || Office.context.mailbox.item.subject;
    const date = document.getElementById("date").value;
    const time = document.getElementById("time").value;
    const when = new Date(`${date}T${time}`);

    const event = {
      subject: `Call Reminder: ${who}`,
      start: { dateTime: when.toISOString(), timeZone: "UTC" },
      end: { dateTime: new Date(when.getTime() + 15 * 60000).toISOString(), timeZone: "UTC" },
      body: { contentType: "HTML", content: "Created from Outlook Add-in" }
    };

    try {
      await Office.context.mailbox.makeEwsRequestAsync(`
        <CreateItem xmlns="http://schemas.microsoft.com/exchange/services/2006/messages" 
                    xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
          <Items>
            <t:CalendarItem>
              <t:Subject>${event.subject}</t:Subject>
              <t:Start>${event.start.dateTime}</t:Start>
              <t:End>${event.end.dateTime}</t:End>
              <t:Body BodyType="HTML">${event.body.content}</t:Body>
            </t:CalendarItem>
          </Items>
        </CreateItem>
      `, (result) => {
        document.getElementById("status").textContent = "✅ Reminder added to your calendar.";
      });
    } catch (err) {
      document.getElementById("status").textContent = `❌ Error: ${err.message}`;
    }
  };
});
