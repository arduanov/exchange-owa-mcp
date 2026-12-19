toml

[mcp_servers.exchange-owa-v2]
command = "uvx"
args = [
"--from",
"git+https://github.com/arduanov/exchange-owa-mcp.git",
"exchange-owa-v2"
]

[mcp_servers.exchange.env]
EXCHANGE_OWA_URL = "https://company.ru"
EXCHANGE_USERNAME = "DOMAIN\\username"
EXCHANGE_PASSWORD = "your_password"
EXCHANGE_TIMEZONE = "Asia/Yekaterinburg" # или "Ekaterinburg Standard Time" для старых сборок Exchange
