/* eslint-disable no-undef */

const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const webpack = require("webpack");

const urlDev = "https://localhost:3000/";
// Where the built add-in (dist/) is hosted in production. Must end with "/".
// Set at build time: ADDIN_PUBLIC_URL=https://addin.example.com/ npm run build
const urlProd = (process.env.ADDIN_PUBLIC_URL || "https://addin.example.com/").replace(/\/?$/, "/");
// Default backend (Cloudflare Worker) baked into the add-in; users can override it in Settings.
const trackerApiUrl = process.env.TRACKER_API_URL || "http://localhost:8787";

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const config = {
    devtool: "source-map",
    entry: {
      polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
      react: ["react", "react-dom"],
      taskpane: {
        import: ["./src/taskpane/index.tsx", "./src/taskpane/taskpane.html"],
        dependOn: "react",
      },
      // Standalone bundle (no shared chunks): classic Outlook on Windows loads this
      // file directly in its JavaScript-only runtime for OnMessageSend.
      launchevent: "./src/launchevent/launchevent.ts",
      // The page Microsoft's sign-in pop-up returns to (dashboard only).
      authRedirect: "./src/auth/redirect.ts",
      // Fallback sign-in window for Outlook when its built-in sign-in fails.
      authDialog: "./src/auth/dialog.ts",
      // Approval page for the Claude connector.
      connect: "./src/connect/connect.ts",
    },
    output: {
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".tsx", ".html", ".js"],
    },
    module: {
      rules: [
        {
          test: /\.ts$/,
          exclude: /node_modules/,
          use: {
            loader: "babel-loader",
          },
        },
        {
          test: /\.tsx?$/,
          exclude: /node_modules/,
          use: ["ts-loader"],
        },
        {
          test: /\.html$/,
          exclude: /node_modules/,
          // sources: false = leave href/src attributes alone (the manifest and icons are copied as files).
          use: { loader: "html-loader", options: { sources: false } },
        },
        {
          test: /\.(png|jpg|jpeg|ttf|woff|woff2|gif|ico)$/,
          type: "asset/resource",
          generator: {
            filename: "assets/[name][ext][query]",
          },
        },
      ],
    },
    plugins: [
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill", "taskpane", "react"],
      }),
      // Same app as a standalone page (no email needed): bookmark it or add it to a phone's home screen.
      new HtmlWebpackPlugin({
        filename: "dashboard.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill", "taskpane", "react"],
      }),
      new HtmlWebpackPlugin({
        filename: "auth-redirect.html",
        template: "./src/auth/redirect.html",
        chunks: ["authRedirect"],
      }),
      new HtmlWebpackPlugin({
        filename: "auth-dialog.html",
        template: "./src/auth/dialog.html",
        chunks: ["polyfill", "authDialog"],
      }),
      new HtmlWebpackPlugin({
        filename: "connect.html",
        template: "./src/connect/connect.html",
        chunks: ["polyfill", "connect"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          { from: "src/auth/_headers", to: "_headers", toType: "file" },
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          // Dashboard as an installable web app with push notifications.
          { from: "src/dashboard/sw.js", to: "sw.js" },
          { from: "src/dashboard/manifest.webmanifest", to: "manifest.webmanifest" },
          {
            from: "manifest*.xml",
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) {
                return content;
              } else {
                return content.toString().replace(new RegExp(urlDev, "g"), urlProd);
              }
            },
          },
        ],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["polyfill", "launchevent"],
      }),
      new webpack.DefinePlugin({
        __TRACKER_API_URL__: JSON.stringify(trackerApiUrl),
        __ADDIN_PUBLIC_URL__: JSON.stringify(dev ? urlDev : urlProd),
      }),
      new webpack.ProvidePlugin({
        Promise: ["es6-promise", "Promise"],
      }),
    ],
    devServer: {
      hot: true,
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };

  return config;
};
