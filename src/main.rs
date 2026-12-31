use anyhow::{Context, Result};
use async_trait::async_trait;
use calamine::{open_workbook, Data, Reader, Xlsx};
use chrono::Local;
use regex::Regex;
use russh::client::{self, Msg};
use russh::{Channel, ChannelMsg, Preferred};
use russh_keys::key;
use std::borrow::Cow;
use std::ffi::OsString;
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::time::Duration;
use tokio::sync::Semaphore;
use tokio::time::timeout;

// ================= 1. 设备信息与厂商定义 =================

#[derive(Debug, Clone, Copy)]
pub enum Vendor {
    Huawei,
    H3C,
    Cisco,
    Icx,
    Fortinet,
    PaloAlto,
}

impl Vendor {
    pub fn from_str(s: &str) -> Result<Self> {
        match s.trim().to_lowercase().as_str() {
            "huawei" | "华为" | "huawei_ac" | "华为ac" => Ok(Vendor::Huawei),
            "h3c" | "华三" | "h3c_ac" | "华三ac" => Ok(Vendor::H3C),
            "cisco" | "思科" => Ok(Vendor::Cisco),
            "icx" | "ruckus" | "brocade" => Ok(Vendor::Icx),
            "forti" | "fortinet" | "fortigate" | "飞塔" => Ok(Vendor::Fortinet),
            "pa" | "paloalto" | "palo alto" | "派拓" => Ok(Vendor::PaloAlto),
            _ => anyhow::bail!("不支持的厂商类型: {}", s),
        }
    }

    pub fn disable_paging_cmds(&self) -> Vec<&'static str> {
        match self {
            Vendor::Huawei => vec!["screen-length 0 temporary"],
            Vendor::H3C => vec!["screen-length disable"],
            Vendor::Cisco => vec!["terminal length 0"],
            Vendor::Icx => vec!["skip-page-display"],
            Vendor::Fortinet => vec![
                "config system console",
                "set output standard",
                "end",
            ],
            Vendor::PaloAlto => vec!["set cli pager off"],
        }
    }

    pub fn show_config_cmd(&self) -> &'static str {
        match self {
            Vendor::Cisco | Vendor::Icx => "show running-config",
            Vendor::Huawei | Vendor::H3C => "display current-configuration",
            Vendor::Fortinet => "show full-configuration",
            Vendor::PaloAlto => "show config running",
        }
    }

    pub fn needs_enable(&self) -> bool {
        matches!(self, Vendor::Cisco | Vendor::Icx)
    }
}


#[derive(Debug, Clone)]
pub struct DeviceConfig {
    pub name: String,
    pub host: String,
    pub port: u16,
    pub vendor: Vendor,
    pub username: String,
    pub password: String,
    pub enable_pwd: Option<String>,
    pub extra_cmds: Vec<String>,
}

// ================= 2. 读取 Excel 设备清单 =================

#[derive(Debug)]
struct DeviceColumns {
    name: Option<usize>,
    host: usize,
    port: Option<usize>,
    vendor: usize,
    username: usize,
    password: usize,
    enable_pwd: Option<usize>,
    extra_cmds: Option<usize>,
}

impl DeviceColumns {
    fn from_headers(headers: &[String]) -> Result<Self> {
        let normalized: Vec<String> = headers
            .iter()
            .map(|header| normalize_header(header))
            .collect();
        let find = |aliases: &[&str]| {
            normalized
                .iter()
                .position(|header| aliases.iter().any(|alias| header == alias))
        };
        let required = |aliases: &[&str], label: &str| {
            find(aliases).with_context(|| format!("Excel 表头缺少必需列: {}", label))
        };

        Ok(Self {
            name: find(&["name", "devicename", "设备名称", "名称"]),
            host: required(
                &[
                    "host",
                    "ip",
                    "ip地址",
                    "ipaddress",
                    "address",
                    "设备ip",
                    "设备ip地址",
                    "deviceip",
                    "deviceipaddress",
                    "管理ip",
                    "管理ip地址",
                    "管理地址",
                    "地址",
                ],
                "设备地址/IP",
            )?,
            port: find(&["port", "sshport", "端口", "ssh端口"]),
            vendor: required(&["vendor", "brand", "厂商", "品牌"], "厂商")?,
            username: required(&["username", "user", "用户名", "登录用户名"], "用户名")?,
            password: required(&["password", "passwd", "密码", "登录密码"], "密码")?,
            enable_pwd: find(&["enablepwd", "enablepassword", "特权密码", "enable密码"]),
            extra_cmds: find(&[
                "extracmd",
                "extracmds",
                "command",
                "commands",
                "额外命令",
                "巡检命令",
            ]),
        })
    }
}

fn normalize_header(header: &str) -> String {
    header
        .trim()
        .to_lowercase()
        .chars()
        .filter(|ch| ch.is_alphanumeric())
        .collect()
}

fn load_devices_from_excel<P: AsRef<Path>>(path: P) -> Result<Vec<DeviceConfig>> {
    let path = path.as_ref();
    let mut workbook: Xlsx<_> = open_workbook(path)
        .with_context(|| format!("无法打开 Excel 文件: {}", path.display()))?;
    let sheet_name = workbook
        .sheet_names()
        .first()
        .context("Excel 文件中没有工作表")?
        .clone();

    let range = workbook
        .worksheet_range(&sheet_name)
        .context("读取工作表内容失败")?;

    let mut devices = Vec::new();
    let headers: Vec<String> = range
        .rows()
        .next()
        .context("Excel 工作表为空，缺少表头")?
        .iter()
        .map(|cell| match cell {
            Data::String(value) => value.trim().to_string(),
            _ => String::new(),
        })
        .collect();
    let columns = DeviceColumns::from_headers(&headers)?;

    let get_str = |row: &[Data], col: Option<usize>| -> String {
        col.and_then(|index| row.get(index))
            .map(|cell| match cell {
                Data::String(s) => s.trim().to_string(),
                Data::Int(i) => i.to_string(),
                Data::Float(f) => (*f as i64).to_string(),
                _ => String::new(),
            })
            .unwrap_or_default()
    };

    // 读取表头之后的数据行，并根据表头名称定位各字段。
    for (row_idx, row) in range.rows().enumerate().skip(1) {
        let host = get_str(row, Some(columns.host));
        if host.is_empty() {
            continue; // 跳过空行
        }

        let name = {
            let n = get_str(row, columns.name);
            if n.is_empty() { host.clone() } else { n }
        };
        let port: u16 = get_str(row, columns.port).parse().unwrap_or(22);
        let vendor_str = get_str(row, Some(columns.vendor));
        let vendor = Vendor::from_str(&vendor_str)
            .with_context(|| format!("第 {} 行 ({}) 厂商配置错误", row_idx + 1, host))?;
        let username = get_str(row, Some(columns.username));
        let password = get_str(row, Some(columns.password));
        let enable_raw = get_str(row, columns.enable_pwd);
        let enable_pwd = if enable_raw.is_empty() { None } else { Some(enable_raw) };

        let extra_cmds: Vec<String> = get_str(row, columns.extra_cmds)
            .split(';')
            .map(|s| s.trim().to_string())
            .filter(|s| !s.is_empty())
            .collect();

        devices.push(DeviceConfig {
            name,
            host,
            port,
            vendor,
            username,
            password,
            enable_pwd,
            extra_cmds,
        });
    }

    Ok(devices)
}

fn input_path_from_args<I>(args: I) -> Result<PathBuf>
where
    I: IntoIterator<Item = OsString>,
{
    let mut args = args.into_iter();
    let mut input = None;

    while let Some(arg) = args.next() {
        match arg.to_str() {
            Some("-i") | Some("--input") => {
                if input.is_some() {
                    anyhow::bail!("输入文件参数只能指定一次");
                }
                input = Some(PathBuf::from(
                    args.next().context("缺少 -i 参数对应的 Excel 文件路径")?,
                ));
            }
            _ => anyhow::bail!("未知命令行参数: {:?}。用法: switch_collector [-i <Excel 文件>]", arg),
        }
    }

    Ok(input.unwrap_or_else(|| PathBuf::from("devices.xlsx")))
}

// ================= 3. SSH 交互会话实现 =================

struct ClientHandler;

#[async_trait]
impl client::Handler for ClientHandler {
    type Error = russh::Error;
    async fn check_server_key(&mut self, _: &key::PublicKey) -> Result<bool, Self::Error> {
        Ok(true)
    }
}

pub struct SwitchSession {
    channel: Channel<Msg>,
    prompt_regex: Regex,
}

impl SwitchSession {
    pub async fn connect(dev: &DeviceConfig) -> Result<Self> {
        let preferred = Preferred {
            kex: Cow::Borrowed(&[
                russh::kex::CURVE25519,
                russh::kex::DH_G14_SHA256,
                russh::kex::DH_G14_SHA1,
                russh::kex::DH_G1_SHA1,
            ]),
            key: Cow::Borrowed(&[
                key::ED25519,
                key::RSA_SHA2_256,
                key::RSA_SHA2_512,
                key::SSH_RSA,
            ]),
            ..Preferred::default()
        };

        let config = Arc::new(client::Config {
            inactivity_timeout: Some(Duration::from_secs(30)),
            preferred,
            ..Default::default()
        });

        let mut session = client::connect(config, (dev.host.as_str(), dev.port), ClientHandler)
            .await
            .context("TCP/SSH 连接失败")?;

        if !session
            .authenticate_password(&dev.username, &dev.password)
            .await?
        {
            anyhow::bail!("用户名或密码错误");
        }

        let channel = session.channel_open_session().await?;
        channel.request_pty(false, "vt100", 200, 100, 0, 0, &[]).await?;
        channel.request_shell(false).await?;

        // 匹配设备提示符，或 User Name: / Username: / Password:
        // 1. 修正正则：补充 @ 和 \s，兼容 Palo Alto 和 FortiGate
        let prompt_regex = Regex::new(
            r"(^(?:<[a-zA-Z0-9._-]+>|\[[a-zA-Z0-9._/-]+\]|[a-zA-Z0-9._@()/\s-]+[#>])$|(?i)(user\s*name|username|password):\s*$)",
        )
        .unwrap();

        let mut sw = Self {
            channel,
            prompt_regex,
        };

        // 读取登录初始提示符
        let initial = sw.read_until_prompt(Duration::from_secs(10)).await?;
        let mut last_line = initial.lines().last().unwrap_or("").trim().to_string();

        // 2. 修正提权判断：加上 dev.vendor.needs_enable()，防止 Palo Alto 误触发 enable
        if dev.vendor.needs_enable() && last_line.ends_with('>') && !last_line.starts_with('<') {
            let target_en_pwd = dev
                .enable_pwd
                .as_deref()
                .unwrap_or(dev.password.as_str());

            let mut raw_res = sw.send_and_read("enable", Duration::from_secs(5)).await?;

            for _ in 0..4 {
                last_line = raw_res.lines().last().unwrap_or("").trim().to_string();
                let lower = last_line.to_lowercase();

                if lower.ends_with("user name:") || lower.ends_with("username:") {
                    raw_res = sw.send_and_read(&dev.username, Duration::from_secs(5)).await?;
                } else if lower.ends_with("password:") {
                    raw_res = sw.send_and_read(target_en_pwd, Duration::from_secs(5)).await?;
                } else if last_line.ends_with('#') {
                    break;
                } else {
                    anyhow::bail!("Enable 提权失败或遇到未知提示: {}", last_line);
                }
            }

            if !last_line.ends_with('#') {
                anyhow::bail!("Enable 提权超时未进入特权模式，当前提示符: {}", last_line);
            }
        }

        // 3. 修正关闭分页：遍历执行 disable_paging_cmds()
        for cmd in dev.vendor.disable_paging_cmds() {
            sw.execute(cmd, Duration::from_secs(5)).await?;
        }

        Ok(sw)
    }

    async fn read_until_prompt(&mut self, wait_timeout: Duration) -> Result<String> {
        let mut buffer = String::new();
        let read_fut = async {
            while let Some(msg) = self.channel.wait().await {
                match msg {
                    ChannelMsg::Data { ref data } => {
                        buffer.push_str(&String::from_utf8_lossy(data));
                        // 只有当缓冲区不以换行符结尾（说明输出流已停下等待输入）时，才匹配最后一行提示符
                        if !buffer.ends_with('\n') {
                            if let Some(last_line) = buffer.lines().last() {
                                let trimmed = last_line.trim();
                                // 👇 就是加在这里：排除 HTML 开标签和闭合标签
                                let is_html_tag = trimmed.starts_with('<')
                                    && trimmed.ends_with('>')
                                    && (trimmed.starts_with("</")
                                        || matches!(
                                            trimmed,
                                            "<html>" | "<body>" | "<div>" | "<table>"
                                            | "<tbody>" | "<tr>" | "<td>" | "<head>" | "<style>"
                                        ));

                                if !is_html_tag && self.prompt_regex.is_match(trimmed) {
                                    return Ok(buffer);
                                }
                            }
                        }
                    }
                    ChannelMsg::Eof | ChannelMsg::Close => break,
                    _ => {}
                }
            }
            anyhow::bail!("连接提前断开")
        };

        timeout(wait_timeout, read_fut)
            .await
            .context("等待交换机回显超时")?
    }



    /// 发送指令并返回包含提示符在内的原始输出（专用于登录/提权交互）
    async fn send_and_read(&mut self, input: &str, cmd_timeout: Duration) -> Result<String> {
        self.channel.data(format!("{}\n", input).as_bytes()).await?;
        self.read_until_prompt(cmd_timeout).await
    }

    /// 执行普通巡检/配置命令，并剥离首行回显与尾行提示符
    pub async fn execute(&mut self, cmd: &str, cmd_timeout: Duration) -> Result<String> {
        let raw = self.send_and_read(cmd, cmd_timeout).await?;

        let lines: Vec<&str> = raw.lines().collect();
        if lines.len() > 2 {
            Ok(lines[1..lines.len() - 1].join("\n"))
        } else {
            Ok(raw)
        }
    }
}


// ================= 4. 单台设备采集任务 =================

async fn collect_single_device(dev: DeviceConfig, output_dir: String) -> Result<()> {
    let mut sw = SwitchSession::connect(&dev).await?;

    // 1. 收集全量配置并单独保存为 .cfg
    let cfg_cmd = dev.vendor.show_config_cmd();
    let full_cfg = sw.execute(cfg_cmd, Duration::from_secs(120)).await?;
    let cfg_path = format!("{}/{}_{}.cfg", output_dir, dev.name, dev.host);
    tokio::fs::write(&cfg_path, full_cfg).await?;

    // 2. 执行 Excel 中指定的额外巡检命令并汇总保存为 .txt
    if !dev.extra_cmds.is_empty() {
        let mut report = String::new();
        for cmd in &dev.extra_cmds {
            let out = sw
                .execute(cmd, Duration::from_secs(15))
                .await
                .unwrap_or_else(|e| format!("执行失败: {}", e));
            report.push_str(&format!("================ [{}] ================\n{}\n\n", cmd, out));
        }
        let txt_path = format!("{}/{}_{}_巡检.txt", output_dir, dev.name, dev.host);
        tokio::fs::write(&txt_path, report).await?;
    }

    Ok(())
}

// ================= 5. 主程序入口（并发调度） =================

#[tokio::main]
async fn main() -> Result<()> {
    let excel_path = input_path_from_args(std::env::args_os().skip(1))?;
    println!("正在读取设备清单: {} ...", excel_path.display());

    let devices = load_devices_from_excel(&excel_path)?;
    if devices.is_empty() {
        println!("未在 Excel 中找到有效设备记录！");
        return Ok(());
    }

    // 创建按当前时间命名的输出目录，例如：backup_20261229_213000
    let timestamp = Local::now().format("%Y%m%d_%H%M%S");
    let output_dir = format!("backup_{}", timestamp);
    tokio::fs::create_dir_all(&output_dir).await?;

    println!(
        "共加载 {} 台设备，开始并发采集（最大并发数: 30），输出目录: {}\n",
        devices.len(),
        output_dir
    );

    // 限制最大并发数为 30，避免同时建立过多连接
    let semaphore = Arc::new(Semaphore::new(30));
    let mut handles = Vec::new();

    for dev in devices {
        let permit = semaphore.clone().acquire_owned().await?;
        let out_dir = output_dir.clone();

        handles.push(tokio::spawn(async move {
            let _permit = permit; // 任务结束时自动释放并发名额
            let label = format!("{} ({})", dev.name, dev.host);
            match collect_single_device(dev, out_dir).await {
                Ok(_) => println!("[成功] {}", label),
                Err(e) => eprintln!("[失败] {} -> {:#}", label, e),
            }
        }));
    }

    for h in handles {
        let _ = h.await;
    }

    println!("\n全部采集任务执行完毕！按回车键退出...");
    let mut pause = String::new();
    let _ = std::io::stdin().read_line(&mut pause);

    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn maps_reordered_headers_to_device_fields() {
        let headers = vec![
            "用户名".to_string(),
            "巡检命令".to_string(),
            "IP 地址".to_string(),
            "设备名称".to_string(),
            "密码".to_string(),
            "厂商".to_string(),
            "端口".to_string(),
        ];

        let columns = DeviceColumns::from_headers(&headers).unwrap();

        assert_eq!(columns.username, 0);
        assert_eq!(columns.extra_cmds, Some(1));
        assert_eq!(columns.host, 2);
        assert_eq!(columns.name, Some(3));
        assert_eq!(columns.password, 4);
        assert_eq!(columns.vendor, 5);
        assert_eq!(columns.port, Some(6));
    }

    #[test]
    fn reports_missing_required_headers() {
        let error = DeviceColumns::from_headers(&["设备名称".to_string()]).unwrap_err();
        assert!(error.to_string().contains("设备地址/IP"));
    }

    #[test]
    fn parses_input_argument_and_keeps_default() {
        let provided = input_path_from_args(vec![
            OsString::from("-i"),
            OsString::from("inventory.xlsx"),
        ])
        .unwrap();
        assert_eq!(provided, PathBuf::from("inventory.xlsx"));

        let default = input_path_from_args(Vec::<OsString>::new()).unwrap();
        assert_eq!(default, PathBuf::from("devices.xlsx"));
    }
}
