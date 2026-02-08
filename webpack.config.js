const path = require("path");
const fs = require("fs");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const CopyWebpackPlugin = require("copy-webpack-plugin");

module.exports = (env, argv) => {
  const isProduction = argv.mode === "production";

  // Use Office Add-in dev certs if available
  const certDir = path.join(require("os").homedir(), ".office-addin-dev-certs");
  const certFile = path.join(certDir, "localhost.crt");
  const keyFile = path.join(certDir, "localhost.key");
  const hasCerts = fs.existsSync(certFile) && fs.existsSync(keyFile);

  return {
    entry: "./src/taskpane/taskpane.ts",
    output: {
      path: path.resolve(__dirname, "dist"),
      filename: "taskpane.js",
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".js"],
    },
    module: {
      rules: [
        {
          test: /\.ts$/,
          use: "ts-loader",
          exclude: /node_modules/,
        },
        {
          test: /\.css$/,
          use: ["style-loader", "css-loader"],
        },
      ],
    },
    plugins: [
      new HtmlWebpackPlugin({
        template: "./src/taskpane/taskpane.html",
        filename: "taskpane.html",
      }),
      new CopyWebpackPlugin({
        patterns: [
          { from: "manifest.xml", to: "manifest.xml" },
          { from: "assets", to: "assets", noErrorOnMissing: true },
        ],
      }),
    ],
    devServer: {
      static: path.join(__dirname, "dist"),
      server: hasCerts
        ? { type: "https", options: { cert: fs.readFileSync(certFile), key: fs.readFileSync(keyFile) } }
        : "https",
      port: 3000,
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
    },
    devtool: isProduction ? false : "source-map",
  };
};
