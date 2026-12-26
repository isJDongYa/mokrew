# Models and system prompts

The model answers questions and calls tools. A system prompt gives the agent standing instructions for a session. On a first visit, connect a model and keep the default assistant selected.

## Ask an agent to save a template

If you can already chat, choose a model with tool support and set permissions to **Approval**. Adapt this request to your usual writing style.

```text
Create a custom system prompt called “Team briefing” in English.
Lead with the conclusion, then give the evidence. Keep the units and reporting period for every figure. Mark missing facts as “To confirm”.
Keep my other templates. Once you save this one, show me where to select it.
```

Check the name and text in the creation request. After approving it, open a **new chat**. Before sending the first message, click the system prompt name beside the workspace and select **Team briefing**.

Try “Write a briefing. We ran 12 training sessions this month. Attendance figures are still coming in.” Check that the answer keeps “this month” and “12” and marks attendance as “To confirm”.

Later you can ask the agent to group all open questions at the end of the template. Built-in prompts are read-only, so ask for a custom copy to adapt one. Use a [skill](settings.md) for a procedure you need only on certain turns.

## Get provider credentials

Open **Settings → Model providers**. If your organization supplies a model service, ask the administrator for the service name, permitted models and credentials. For an individual account, get an API key from your provider’s dashboard.

The provider sets usage limits and available features. Check that you can share your material with that service before sending it.

## Add and test a connection

1. Search for your provider and choose its preset. For a custom service, follow its instructions for the protocol, service URL and model ID.
2. Paste the key into **API Key** and remove any extra spaces. Keep credentials out of chat messages and referenced files.
3. Select **Test connection**. Once connected, check the list of models. Use **Add model** if a model available to your account is missing.
4. Return to the chat. Choose the connection and model below the message box and send “Reply with the word connected” without attaching any files.

If the test fails, check the URL, key, protocol and network. If only one model fails, check the exact model ID and whether your account can use it.

![Search for a provider or add a custom connection in Settings](../../assets/screenshots/en/guide-models.png)

## Choose a model and reasoning level

A general chat model can help with wording. For reading and changing files, choose one that can call tools. Check [media support](media.md) before sending images or recordings.

Some models offer several reasoning levels. Start with **Provider default** and adjust it for tasks that need more reasoning. The available choices depend on the model.

## Add or switch templates manually

Open **System prompts**, choose **Add template**, enter the name, language and instructions, optionally set a category and save. Put one-off requests such as “Show amounts in thousands” in the message itself.

The first successful send binds the prompt to the session. To switch prompts, start a new chat and choose before sending. You can still inspect the original prompt in an existing session.

## Work from a terminal

In the [CLI](cli.md), list services with `mk prov ls --all` and test the active connection with `mk prov test`. In the [TUI](tui.md), use `:provider` and `:model` to choose a provider and model. Use `:sysprompt` to inspect or select a prompt.
