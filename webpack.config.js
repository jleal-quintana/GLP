const path = require("path");
const http = require("http");
const https = require("https");
const { pipeline } = require("stream");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const webpack = require("webpack");
const { getHttpsServerOptions } = require("office-addin-dev-certs");

function proxyCapivRequest(req, res) {
  const requestUrl = new URL(req.url, "https://localhost");
  const targetRaw = requestUrl.searchParams.get("url");
  if (!targetRaw) {
    res.writeHead(400);
    res.end("Missing url");
    return;
  }

  const allowedHosts = new Set(["datos.gob.ar", "datos.energia.gob.ar"]);
  let activeUpstream;
  req.on("close", () => {
    if (activeUpstream && !activeUpstream.destroyed) activeUpstream.destroy();
  });

  const fail = (status, message, source = "capiv-official") => {
    if (res.writableEnded) return;
    if (!res.headersSent) {
      res.writeHead(status, {
        "access-control-allow-origin": "*",
        "access-control-expose-headers": "x-capiv-error-source",
        "x-capiv-error-source": source
      });
      res.end(message);
    } else {
      res.destroy();
    }
  };

  const fetchWithRedirects = (urlString, remaining) => {
    let target;
    try {
      target = new URL(urlString);
    } catch {
      fail(400, "Invalid url", "capiv-validation");
      return;
    }

    if (
      !["http:", "https:"].includes(target.protocol) ||
      !allowedHosts.has(target.hostname) ||
      (target.port && target.port !== "80" && target.port !== "443")
    ) {
      fail(403, "Host not allowed", "capiv-validation");
      return;
    }
    target.username = "";
    target.password = "";

    const client = target.protocol === "https:" ? https : http;
    const upstream = client.get(
      target,
      {
        timeout: 60000,
        headers: {
          "User-Agent":
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
        }
      },
      (upstreamRes) => {
        const status = upstreamRes.statusCode || 502;
        if ([301, 302, 303, 307, 308].includes(status) && upstreamRes.headers.location) {
          upstreamRes.resume();
          if (remaining <= 0) {
            fail(502, "Demasiadas redirecciones desde Capítulo IV");
            return;
          }
          let nextUrl;
          try {
            nextUrl = new URL(upstreamRes.headers.location, target).toString();
          } catch {
            fail(502, "Redirección inválida desde Capítulo IV");
            return;
          }
          fetchWithRedirects(nextUrl, remaining - 1);
          return;
        }
        const headers = {
          ...upstreamRes.headers,
          "access-control-allow-origin": "*",
          "access-control-expose-headers": "x-capiv-error-source, x-capiv-data-source, x-capiv-mirror-updated",
          "x-capiv-data-source": "official"
        };
        res.writeHead(status, headers);
        pipeline(upstreamRes, res, (err) => {
          if (err && !res.destroyed) res.destroy();
        });
      }
    );
    activeUpstream = upstream;

    upstream.on("timeout", () => {
      upstream.destroy(new Error("Tiempo de espera agotado al consultar Capítulo IV"));
    });

    upstream.on("error", (error) => {
      fail(502, error.message);
    });
  };

  fetchWithRedirects(targetRaw, 5);
}

module.exports = async (_env, argv) => {
  const mode = argv.mode || "development";
  const isDev = mode === "development";
  const httpsOptions = isDev ? await getHttpsServerOptions() : undefined;

  return {
    mode,
    devtool: isDev ? "inline-source-map" : "source-map",
    entry: {
      taskpane: "./src/taskpane/index.tsx",
      commands: "./src/commands/commands.ts"
    },
    output: {
      clean: true,
      path: path.resolve(__dirname, "dist"),
      filename: "[name].bundle.[contenthash:8].js"
    },
    resolve: {
      extensions: [".ts", ".tsx", ".js"]
    },
    module: {
      rules: [
        {
          test: /\.tsx?$/,
          use: "ts-loader",
          exclude: /node_modules/
        },
        {
          test: /\.css$/,
          use: ["style-loader", "css-loader"]
        }
      ]
    },
    plugins: [
      new webpack.DefinePlugin({
        CAPIV_PROXY_BASE_URL: JSON.stringify(process.env.CAPIV_PROXY_BASE_URL || "")
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/index.html",
        chunks: ["taskpane"]
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["commands"]
      }),
      new CopyWebpackPlugin({
        patterns: [
          { from: "manifest.xml", to: "manifest.xml" },
          { from: "assets", to: "assets", noErrorOnMissing: false },
          { from: "tutorial/instalacion.html", to: "instalacion.html" },
          { from: "tutorial/capiv-installer.zip", to: "capiv-installer.zip" },
          { from: "output/pdf/CapIV_Tutorial_Lanzamiento.pdf", to: "CapIV_Tutorial_Lanzamiento.pdf" }
        ]
      })
    ],
    devServer: {
      hot: false,
      server: {
        type: "https",
        options: httpsOptions
      },
      port: Number(process.env.PORT || 3002),
      headers: {
        "Access-Control-Allow-Origin": "*"
      },
      allowedHosts: "all",
      setupMiddlewares: (middlewares, devServer) => {
        devServer.app.get("/capiv-proxy", proxyCapivRequest);
        return middlewares;
      }
    }
  };
};
