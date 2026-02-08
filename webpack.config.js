const path = require("path");
const HtmlWebpackPlugin = require("html-webpack-plugin");

module.exports = {
    entry: {
        taskpane: "./src/taskpane/taskpane.ts",
        commands: "./src/commands/commands.ts"
    },
    resolve: {
        extensions: [".ts", ".tsx", ".js"]
    },
    module: {
        rules: [
            {
                test: /\.ts$/,
                exclude: /node_modules/,
                use: "ts-loader"
            },
            {
                test: /\.html$/,
                use: "html-loader"
            },
            {
                test: /\.(png|jpg|jpeg|gif)$/,
                use: "file-loader"
            }
        ]
    },
    plugins: [
        new HtmlWebpackPlugin({
            template: "./src/taskpane/taskpane.html",
            filename: "taskpane.html",
            chunks: ["taskpane"]
        })
    ],
    output: {
        filename: "[name].js",
        path: path.resolve(__dirname, "dist")
    }
};
