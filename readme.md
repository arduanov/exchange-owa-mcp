toml
[mcp_servers.exchange]
command = "uv"
args = [
"run",
"--with", "mcp",
"--with", "httpx",
"--with", "httpx-ntlm",
"/path/to/server.py"
]

[mcp_servers.exchange.env]
EXCHANGE_OWA_URL = "https://company.ru"
EXCHANGE_USERNAME = "DOMAIN\\username"
EXCHANGE_PASSWORD = "your_password"
EXCHANGE_TIMEZONE = "Asia/Yekaterinburg" # или "Ekaterinburg Standard Time" для старых сборок Exchange
