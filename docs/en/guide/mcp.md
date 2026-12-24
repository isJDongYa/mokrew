# Connect an MCP server

If your team’s knowledge base, file library or business system offers an MCP server, an agent can follow its setup instructions and test the connection. You can then query the material your account is allowed to access.

## Give the agent the setup instructions

Get the instructions from the service provider. Make a copy without keys, passwords, links containing credentials or personal details. Type `@` and select that copy. You can also paste a public service address and tool descriptions directly.

Choose a model with tool support, set the session to **Approval** and send this request.

```text
Set up the MCP server using the instructions I supplied. Check for an existing connection first to avoid duplicates.
I only need to search and read. List the tools you plan to enable, the connection address and any program that would run on this machine. Ask me about missing details.
After I confirm, save and test the connection. Stop and show me where to act if I need to sign in, enter a key or approve a launch.
```

MCP settings affect other sessions on the same runtime. Before confirming, check the host, service name and tools. For a lookup, keep write, delete and send actions disabled.

## Complete the steps that need you

Open **Management center → MCP server** and find the service you just added.

| What you see | What to do |
| --- | --- |
| Sign-in required | Choose **Sign in**. Check the address, account and requested access, then follow the page prompts. |
| Access token required | Edit the remote service, enter the token in **Connection key** and save it. Keep the token out of chat. |
| Launch approval required | Edit the service. Verify the program, arguments, working directory and environment variables. If you trust the source, select **Allow this command and arguments to run on this computer** and save. |
| Disabled | If you still need the service, choose **Enable** from its menu. |

Over SSH, the connected runtime launches the program. Check the hostname at the lower left to make sure you configure the right machine.

## Verify the tools you can use

After signing in or approving launch, return to the original conversation. Test with a public item you know and have permission to read.

```text
Check the MCP server again and list the tools available to me. Use only the search tools to find a public user guide. Give its title and source. If the search fails, explain why. Leave all records unchanged.
```

Compare the title and source with the original system. If the connection works but the search returns nothing, check your signed-in account’s access and whether the search tool is enabled. For services with resource browsing, choose **Add to conversation** from the resource list.

## Change or disable a connection

Ask the agent “Check which tools are enabled for this server. Keep search and read enabled and disable the others.” To stop using the service temporarily, name it and ask the agent to disable it. You can enable it again later.

## Add a server manually

1. Open **Management center → MCP server → Add MCP server**. Enter an ID and name and select the transport. Enter the URL for a remote service or the executable path and arguments for a local program. Use a JSON array for arguments, or `[]` for none.
2. Expand **Advanced**. Under **Include tools**, enter one tool name per line. **Leaving this blank enables all tools.** Supply an explicit list for limited access.
3. Save, sign in or approve launch if prompted, then choose **Check service** and inspect the available tools.
