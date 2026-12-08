import * as React from "react";
// import styles from "./CspLoan.module.scss";
import type { ICspLoanProps } from "./ICspLoanProps";
import "primereact/resources/themes/bootstrap4-light-blue/theme.css";
import MainComponent from "./MainComponent";
import { Provider } from "react-redux";
import store from "../assets/Redux/Store/store";
import { PrimeReactProvider } from "primereact/api";

export default class CspLoan extends React.Component<ICspLoanProps, {}> {
  public render(): React.ReactElement<ICspLoanProps> {
    return (
      <Provider store={store}>
        <PrimeReactProvider
          value={{
            hideOverlaysOnDocumentScrolling: false,
            autoZIndex: true,
            // Keep dropdown/menu panels above custom portal overlays (z-index 1000000).
            zIndex: {
              modal: 1100000,
              overlay: 1100000,
              menu: 1100000,
              tooltip: 1100100,
              toast: 1200000,
            },
          }}
        >
          <MainComponent context={this.props.context} />
        </PrimeReactProvider>
      </Provider>
    );
  }
}
