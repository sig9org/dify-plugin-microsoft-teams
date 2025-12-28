## Plugin for Notifying Microsoft Teams from Dify

**Author:** sig9org
**Version:** 0.0.1
**Type:** tool

### Description

[Microsoft Teams](https://teams.microsoft.com/) is a team collaboration platform developed by Microsoft as part of the Microsoft 365 suite. It offers features such as workspace chat, video conferencing, file storage, and integration with both Microsoft and third-party applications and services. Using this plugin allows you to send messages from Dify to Microsoft Teams.

### Configuration

| Item              | Required | Optional | Default | Description                                                                                                    |
|-------------------|----------|----------|---------|----------------------------------------------------------------------------------------------------------------|
| URL               | [x]      |          | -       | Please specify the notification URL.                                                                           |
| Subject           |          | [x]      | -       | Please specify the subject of the message.                                                                     |
| Body              |          | [x]      | -       | Please specify the message body.                                                                               |
| Mentioned user    |          | [x]      | -       | Specify the username to mention when sending the message. Omitting this   will not mention the user.           |
| Mentioned Address |          | [x]      | -       | Specify the address to mention when sending a message. Omitting this will   not mention the address.           |
| Exit on error     | [x]      |          | True    | Terminates when a message sending error occurs. When disabled, processing   continues even if an error occurs. |

### Privacy Policy

Please refer to the [Privacy Policy](PRIVACY.md) for information on how your data is handled when using this plugin.
