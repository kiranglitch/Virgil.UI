/* eslint-disable @typescript-eslint/no-var-requires */

const path = require("path");
const webpack = require("webpack");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const devCerts = require("office-addin-dev-certs");

// ------------------------------------------------------------
// HTTPS certs for Office Add-in dev server
// ------------------------------------------------------------
async function getHttpsOptions() {
  const opts = await devCerts.getHttpsServerOptions();
  return {
    ca: opts.ca,
    key: opts.key,
    cert: opts.cert,
  };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";

  return {
    // ------------------------------------------------------------
    // ENTRY
    // ------------------------------------------------------------
    entry: {
      taskpane: ["./src/taskpane/taskpane.js"],
    },

    // ------------------------------------------------------------
    // OUTPUT
    // ------------------------------------------------------------
    output: {
      path: path.resolve(__dirname, "dist"),
      filename: "[name].[contenthash].js",
      clean: true,
    },

    // ------------------------------------------------------------
    // RESOLVE
    // ------------------------------------------------------------
    resolve: {
      extensions: [".js", ".jsx"],
    },

    // ------------------------------------------------------------
    // LOADERS
    // ------------------------------------------------------------
    module: {
      rules: [
        {
          test: /\.(js|jsx)$/,
          exclude: /node_modules/,
          use: {
            loader: "babel-loader",
            options: {
              presets: [
                "@babel/preset-env",
                ["@babel/preset-react", { runtime: "automatic" }],
              ],
            },
          },
        },
        {
          test: /\.css$/,
          use: ["style-loader", "css-loader"],
        },
        {
          test: /\.(png|jpg|gif|svg)$/,
          type: "asset/resource",
        },
      ],
    },

    // ------------------------------------------------------------
    // ✅ PLUGINS
    // ------------------------------------------------------------
    plugins: [
      /**
       * ✅ FIX: inject environment variables
       * Replaces process.env.REACT_APP_API_URL at BUILD TIME
       */
      new webpack.DefinePlugin({
        "process.env.REACT_APP_API_URL": JSON.stringify(
          process.env.REACT_APP_API_URL ||
            (dev
              ? "https://localhost:5001"
              : "https://your-production-api.com")
        ),
      }),

      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["taskpane"],
      }),

      new CopyWebpackPlugin({
        patterns: [
          { from: "assets", to: "assets", noErrorOnMissing: true },
        ],
      }),
    ],

    // ------------------------------------------------------------
    // SOURCE MAPS
    // ------------------------------------------------------------
    devtool: dev ? "source-map" : false,

    // ------------------------------------------------------------
    // DEV SERVER (Office Add-in HTTPS)
    // ------------------------------------------------------------
    devServer: {
      port: 3000,
      hot: true,

      server: {
        type: "https",
        options: await getHttpsOptions(),
      },

      headers: {
        "Access-Control-Allow-Origin": "*",
      },

      historyApiFallback: true,
    },
  };
};