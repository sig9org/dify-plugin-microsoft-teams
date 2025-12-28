from collections.abc import Generator
from typing import Any

from dify_plugin import Tool
from dify_plugin.entities.tool import ToolInvokeMessage
from pymsteams import connectorcard

VERSION = "1.4"


class MicrosoftTeamsTool(Tool):
    def _invoke(self, tool_parameters: dict[str, Any]) -> Generator[ToolInvokeMessage]:
        url = tool_parameters.get("url")
        subject = tool_parameters.get("subject", None)
        body = tool_parameters.get("body", None)
        mentioned_user = tool_parameters.get("mentioned_user", None)
        mentioned_address = tool_parameters.get("mentioned_address", None)
        exit_on_error = tool_parameters.get("exit_on_error", None)

        # Measures to take when data that has been entered is deleted
        if subject == "":
            subject = None
        if body == "":
            body = None
        if mentioned_user == "":
            mentioned_user = None
        if mentioned_address == "":
            mentioned_address = None

        entity_body = []
        # Subjet
        if subject is not None:
            entity_body.append(
                {
                    "type": "TextBlock",
                    "wrap": True,
                    "size": "ExtraLarge",
                    "weight": "Bolder",
                    "style": "heading",
                    "text": subject,
                }
            )
        # Mention
        if (mentioned_user is not None) and (mentioned_address is not None):
            body = f"<at>{mentioned_user}</at> {body}"
            mstemas = {
                "width": "Full",
                "entities": [
                    {
                        "type": "mention",
                        "text": f"<at>{mentioned_user}</at>",
                        "mentioned": {"id": mentioned_address, "name": mentioned_user},
                    },
                ],
            }
        else:
            mstemas = {"width": "Full"}
        # Body
        if body is not None:
            entity_body.append(
                {
                    "type": "TextBlock",
                    "wrap": True,
                    "text": body,
                }
            )

        # Body of the message to be sent
        adaptive_card_content = {
            "type": "AdaptiveCard",
            "body": entity_body,
            "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
            "version": VERSION,
            "msteams": mstemas,
        }
        # Send the message to Microsoft Teams
        card = connectorcard(url)
        card.payload = {
            "type": "message",
            "attachments": [
                {
                    "contentType": "application/vnd.microsoft.card.adaptive",
                    "content": adaptive_card_content,
                }
            ],
        }
        try:
            result = "success"
            card.send()
        except Exception as e:
            result = "fail"
            if exit_on_error:
                raise e

        # Return the result
        yield self.create_text_message(f"# {subject}\n\n{body}")
        yield self.create_json_message(
            {
                "result": result,
                "url": url,
                "subject": subject,
                "body": body,
                "mentioned_user": mentioned_user,
                "mentioned_address": mentioned_address,
                "exit_on_error": exit_on_error,
            }
        )
